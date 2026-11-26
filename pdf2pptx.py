#!/usr/bin/env python3
"""
pdf2pptx: turn a slide-deck PDF back into an editable PowerPoint file.

What you get for each page:
  * a background picture of everything that isn't text or a photo
    (logos, footers, shapes, table shading, decorative art)
  * every block of text as a real, editable text box, in the original
    position, font, size, colour, bold/italic, with working hyperlinks
  * every photo/picture as its own movable image

Usage:
  python pdf2pptx.py                      -> opens a file picker
  python pdf2pptx.py deck.pdf             -> writes deck.pptx next to it
  python pdf2pptx.py a.pdf b.pdf folder/  -> converts several (folders = every PDF inside)
  python pdf2pptx.py deck.pdf -o out.pptx
  Options: --dpi 200 (background quality)   --flat (pictures only, no editable text)

Needs:  pip install pymupdf python-pptx
"""
import argparse
import io
import re
import sys
from pathlib import Path

try:
    import pymupdf as fitz
except ImportError:
    try:
        import fitz  # older PyMuPDF
    except ImportError:
        sys.exit("Missing PyMuPDF. Run:  pip install pymupdf python-pptx")
try:
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.text import MSO_AUTO_SIZE
    from pptx.util import Emu, Pt
except ImportError:
    sys.exit("Missing python-pptx. Run:  pip install pymupdf python-pptx")

EMU_PER_PT = 12700
BULLET_RE = re.compile(r"^\s*([•▪◦‣●○■□–\-\*]|\d{1,3}[.)]|[a-zA-Z][.)])\s")

# PDF font name -> font PowerPoint knows
FONT_ALIASES = {
    "arialmt": "Arial", "arial": "Arial", "helvetica": "Arial", "arialnarrow": "Arial Narrow",
    "timesnewromanpsmt": "Times New Roman", "timesnewroman": "Times New Roman", "times": "Times New Roman",
    "couriernewpsmt": "Courier New", "couriernew": "Courier New", "courier": "Courier New",
    "calibri": "Calibri", "calibrilight": "Calibri Light", "cambria": "Cambria", "aptos": "Aptos",
    "segoeui": "Segoe UI", "verdana": "Verdana", "tahoma": "Tahoma", "georgia": "Georgia",
    "trebuchetms": "Trebuchet MS", "symbolmt": "Symbol", "wingdings": "Wingdings",
}
STYLE_WORDS = ("bolditalic", "boldoblique", "bold", "italic", "oblique", "regular",
               "semibold", "light", "medium", "black", "roman", "book", "psmt", "mt")


def font_family(pdf_font):
    """'ABCDEF+Calibri-Bold' -> ('Calibri', bold?, italic?)"""
    name = pdf_font.split("+", 1)[-1]
    low = name.lower()
    bold = any(w in low for w in ("bold", "black", "heavy", "semibold"))
    italic = any(w in low for w in ("italic", "oblique"))
    base = re.split(r"[-,]", name)[0]
    key = base.lower().replace(" ", "")
    if key in FONT_ALIASES:
        return FONT_ALIASES[key], bold, italic
    for w in STYLE_WORDS:  # e.g. 'ArialBold' -> 'Arial'
        if key.endswith(w) and key[: -len(w)] in FONT_ALIASES:
            return FONT_ALIASES[key[: -len(w)]], bold, italic
    # split CamelCase: 'SourceSansPro' -> 'Source Sans Pro'
    return re.sub(r"(?<=[a-z])(?=[A-Z])", " ", base), bold, italic


def rgb(c):
    return RGBColor((c >> 16) & 255, (c >> 8) & 255, c & 255)


def emu(v):
    return Emu(int(round(v * EMU_PER_PT)))


def page_images(page, page_area):
    """Content pictures on the page (not full-page backgrounds)."""
    out = []
    for info in page.get_image_info(xrefs=True):
        xref = info.get("xref", 0)
        r = fitz.Rect(info["bbox"]) & page.rect
        if not xref or r.is_empty or r.width < 4 or r.height < 4:
            continue
        if r.get_area() > 0.9 * page_area:  # background art: leave in background
            continue
        out.append((xref, r))
    return out


def image_bytes(doc, xref):
    """Image as PNG/JPEG bytes, keeping transparency."""
    info = doc.extract_image(xref)
    if not info:
        return None
    if info.get("smask"):
        pix = fitz.Pixmap(doc, xref)
        mask = fitz.Pixmap(doc, info["smask"])
        try:
            pix = fitz.Pixmap(pix, mask)
        except Exception:
            pass
        if pix.colorspace and pix.colorspace.n > 3:
            pix = fitz.Pixmap(fitz.csRGB, pix)
        return pix.tobytes("png")
    if info["ext"] in ("png", "jpeg", "jpg", "gif", "bmp", "tiff"):
        return info["image"]
    pix = fitz.Pixmap(doc, xref)
    if pix.colorspace and pix.colorspace.n > 3:
        pix = fitz.Pixmap(fitz.csRGB, pix)
    return pix.tobytes("png")


def trim_to_visible(bg_page, rect, zoom, pix):
    """Crop a picture to the pixels that differ from the background behind it,
    so a clipped logo becomes a tight picture rather than a box of empty space."""
    try:
        from PIL import Image, ImageChops
        bg = bg_page.get_pixmap(clip=rect, matrix=fitz.Matrix(zoom, zoom), alpha=False)
        a = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        b = Image.frombytes("RGB", (bg.width, bg.height), bg.samples)
        if a.size != b.size:
            raise ValueError
        diff = ImageChops.difference(a, b).convert("L").point(lambda v: 255 if v > 12 else 0)
        box = diff.getbbox()
        if not box:
            return None, rect  # nothing visible (fully clipped or hidden)
        pad = 2
        x0, y0 = max(0, box[0] - pad), max(0, box[1] - pad)
        x1, y1 = min(a.width, box[2] + pad), min(a.height, box[3] + pad)
        if (x1 - x0) * (y1 - y0) > 0.97 * a.width * a.height:
            x0, y0, x1, y1 = 0, 0, a.width, a.height
        sx, sy = rect.width / a.width, rect.height / a.height
        new = fitz.Rect(rect.x0 + x0 * sx, rect.y0 + y0 * sy, rect.x0 + x1 * sx, rect.y0 + y1 * sy)
        buf = io.BytesIO()
        a.crop((x0, y0, x1, y1)).save(buf, "PNG")
        return buf.getvalue(), new
    except Exception:
        return pix.tobytes("png"), rect


def image_scale(doc, xref, rect):
    """Zoom that renders a picture at roughly its own pixel size (2x to 4x)."""
    try:
        w = doc.extract_image(xref).get("width") or 0
    except Exception:
        w = 0
    z = w / rect.width if rect.width else 2
    return min(4.0, max(2.0, z))


def text_blocks(page):
    flags = fitz.TEXT_PRESERVE_WHITESPACE | fitz.TEXT_PRESERVE_LIGATURES
    blocks = []
    for b in page.get_text("dict", flags=flags)["blocks"]:
        if b.get("type") != 0:
            continue
        lines = []
        for l in b["lines"]:
            if l.get("dir", (1, 0))[1] != 0:  # rotated text: skip from editable layer
                continue
            spans = [s for s in l["spans"] if s["text"].strip() or s["text"] == " "]
            if spans and "".join(s["text"] for s in spans).strip():
                lines.append({"bbox": fitz.Rect(l["bbox"]), "spans": spans,
                              "base": spans[0]["origin"][1]})
        blocks += split_columns(lines)
    return blocks


def split_columns(lines):
    """PDF blocks can span table columns; split lines that sit side by side
    (no horizontal overlap) into separate groups so each cell is its own box."""
    if len(lines) < 2:
        return [lines] if lines else []
    parent = list(range(len(lines)))

    def find(i):
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    for i, a in enumerate(lines):
        for j in range(i + 1, len(lines)):
            b = lines[j]["bbox"]
            ra = a["bbox"]
            overlap = min(ra.x1, b.x1) - max(ra.x0, b.x0)
            if overlap > 0.3 * min(ra.width, b.width):
                parent[find(j)] = find(i)
    groups = {}
    for i, l in enumerate(lines):
        groups.setdefault(find(i), []).append(l)
    return [sorted(g, key=lambda l: (l["base"], l["bbox"].x0)) for g in groups.values()]


def add_textbox(slide, lines, links):
    x0 = min(l["bbox"].x0 for l in lines)
    y0 = min(l["bbox"].y0 for l in lines)
    x1 = max(l["bbox"].x1 for l in lines)
    y1 = max(l["bbox"].y1 for l in lines)
    tb = slide.shapes.add_textbox(emu(x0), emu(y0), emu((x1 - x0) * 1.04 + 2), emu(y1 - y0))
    tf = tb.text_frame
    tf.word_wrap = False
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0

    # typical line pitch in this block (for line spacing)
    pitches = [b["base"] - a["base"] for a, b in zip(lines, lines[1:]) if b["base"] > a["base"]]
    pitch = min(pitches) if pitches else None

    para = None
    prev = None
    for i, line in enumerate(lines):
        first_text = "".join(s["text"] for s in line["spans"])
        new_para = (para is None or BULLET_RE.match(first_text)
                    or (prev and line["base"] - prev["base"] > (pitch or 0) * 1.25)
                    or (prev and line["bbox"].x0 < prev["bbox"].x0 - 6 and not BULLET_RE.match(
                        "".join(s["text"] for s in prev["spans"]))))
        if new_para:
            para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            if pitch:
                para.line_spacing = Pt(pitch)
                if prev:
                    gap = line["base"] - prev["base"] - pitch
                    if gap > 1:
                        para.space_before = Pt(gap)
            # hanging indent so wrapped lines (if text is retyped) line up
            indent = 0
            if BULLET_RE.match(first_text) and i + 1 < len(lines) and not BULLET_RE.match(
                    "".join(s["text"] for s in lines[i + 1]["spans"])):
                indent = lines[i + 1]["bbox"].x0 - line["bbox"].x0
            left = line["bbox"].x0 - x0
            pPr = para._p.get_or_add_pPr()
            if left > 0.5 or indent > 0.5:
                pPr.set("marL", str(int((left + indent) * EMU_PER_PT)))
                pPr.set("indent", str(int(-indent * EMU_PER_PT)))
        else:
            para.add_line_break()
        for s in line["spans"]:
            run = para.add_run()
            run.text = s["text"]
            fam, bold, italic = font_family(s["font"])
            f = run.font
            f.name = fam
            f.size = Pt(round(s["size"] * 2) / 2)
            f.bold = bold or bool(s["flags"] & 16)
            f.italic = italic or bool(s["flags"] & 2)
            f.color.rgb = rgb(s["color"])
            if s["flags"] & 1:  # superscript
                run.font._rPr.set("baseline", "30000")
            sb = fitz.Rect(s["bbox"])
            for lr, uri in links:
                if sb.intersects(lr) and (sb & lr).get_area() > 0.4 * sb.get_area():
                    run.hyperlink.address = uri
                    run.font.color.rgb = rgb(s["color"])
                    break
        prev = line
    return tb


def convert(pdf_path, out_path=None, dpi=200, flat=False):
    pdf_path = Path(pdf_path)
    out_path = Path(out_path) if out_path else pdf_path.with_suffix(".pptx")
    src = fitz.open(pdf_path)
    work = fitz.open(pdf_path)  # copy we strip text/pictures from for the background
    if src.needs_pass:
        raise ValueError(f"{pdf_path.name} is password-protected; unlock it first.")

    first = src[0].rect
    prs = Presentation()
    prs.slide_width, prs.slide_height = emu(first.width), emu(first.height)
    blank = prs.slide_layouts[6]
    # Pass 1: find text and pictures, strip the text from the working copy
    pages = []
    for pno in range(len(src)):
        page, wpage = src[pno], work[pno]
        blocks = [] if flat else text_blocks(page)
        imgs = [] if flat else page_images(page, page.rect.get_area())
        if blocks:
            for lines in blocks:
                for l in lines:
                    for s in l["spans"]:
                        r = fitz.Rect(s["bbox"])
                        wpage.add_redact_annot(r + (0.5, 0.5, -0.5, -0.5), fill=False)
            wpage.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE,
                                   graphics=getattr(fitz, "PDF_REDACT_LINE_ART_NONE", 0),
                                   text=getattr(fitz, "PDF_REDACT_TEXT_REMOVE", 0))
        pages.append((blocks, imgs))

    # Pass 2: each picture exactly as the page shows it (crops, masks, recolouring),
    # rendered from the text-free copy. Pictures drawn on top of it are hidden first.
    textless = work.tobytes() if any(imgs for _, imgs in pages) else None
    crops = []
    for pno, (blocks, imgs) in enumerate(pages):
        out = []
        for i, (xref, r) in enumerate(imgs):
            above = {x for x, rr in imgs[i + 1:] if x != xref and rr.intersects(r)}
            if above:
                tmp = fitz.open("pdf", textless)
                for x in above:
                    try:
                        tmp[pno].delete_image(x)
                    except Exception:
                        pass
                tp = tmp[pno]
            else:
                tp = work[pno]
            native = max(1.0, image_scale(src, xref, r))
            pix = tp.get_pixmap(clip=r, matrix=fitz.Matrix(native, native), alpha=False)
            out.append((xref, r, native, pix))
        crops.append(out)

    # Pass 3: backgrounds without the pictures, then build the slides
    removed = set()
    for pno, (blocks, imgs) in enumerate(pages):
        for xref, _ in imgs:
            if xref not in removed:
                try:
                    work[pno].delete_image(xref)
                except Exception:
                    pass
                removed.add(xref)

    for pno in range(len(src)):
        page, wpage = src[pno], work[pno]
        blocks, imgs = pages[pno]
        slide = prs.slides.add_slide(blank)
        sx = first.width / page.rect.width  # scale odd-sized pages to the deck size
        sy = first.height / page.rect.height

        pix = wpage.get_pixmap(dpi=dpi, alpha=False)
        slide.shapes.add_picture(io.BytesIO(pix.tobytes("png")), 0, 0,
                                 prs.slide_width, prs.slide_height).name = "Background"

        # pictures, in original stacking order, trimmed to what is actually visible
        for xref, r, z, ppix in crops[pno]:
            data, r = trim_to_visible(wpage, r, z, ppix)
            if data is None:
                continue
            pic = slide.shapes.add_picture(io.BytesIO(data), emu(r.x0 * sx), emu(r.y0 * sy),
                                           emu(r.width * sx), emu(r.height * sy))
            pic.name = f"Picture {xref}"

        # 3. editable text
        links = [(fitz.Rect(l["from"]), l["uri"]) for l in page.get_links() if l.get("uri")]
        for lines in blocks:
            if sx != 1 or sy != 1:
                for l in lines:
                    l["bbox"] = fitz.Rect(l["bbox"].x0 * sx, l["bbox"].y0 * sy,
                                          l["bbox"].x1 * sx, l["bbox"].y1 * sy)
            add_textbox(slide, lines, links)

    prs.save(out_path)
    return out_path, len(src)


def pick_files():
    try:
        import tkinter as tk
        from tkinter import filedialog, messagebox
    except ImportError:
        sys.exit("No file given. Usage: python pdf2pptx.py deck.pdf")
    root = tk.Tk()
    root.withdraw()
    files = filedialog.askopenfilenames(title="Choose PDF(s) to convert to PowerPoint",
                                        filetypes=[("PDF files", "*.pdf")])
    return list(files), (root, messagebox)


def main():
    ap = argparse.ArgumentParser(description="Convert slide PDFs into editable PowerPoint files.")
    ap.add_argument("inputs", nargs="*", help="PDF files or folders")
    ap.add_argument("-o", "--output", help="output .pptx (single input only)")
    ap.add_argument("--dpi", type=int, default=200, help="background image quality (default 200)")
    ap.add_argument("--flat", action="store_true", help="pictures only, no editable text")
    a = ap.parse_args()

    gui = None
    inputs = a.inputs
    if not inputs:
        inputs, gui = pick_files()
        if not inputs:
            return
    pdfs = []
    for i in inputs:
        p = Path(i)
        pdfs += sorted(p.glob("*.pdf")) if p.is_dir() else [p]
    if a.output and len(pdfs) != 1:
        sys.exit("-o only works with a single PDF.")

    done, failed = [], []
    for p in pdfs:
        try:
            out, n = convert(p, a.output, a.dpi, a.flat)
            done.append(out)
            print(f"OK  {p.name} -> {out.name} ({n} slides)")
        except Exception as e:  # keep going with the rest
            failed.append(p)
            print(f"ERR {p.name}: {e}")
    if gui:
        root, mb = gui
        msg = "\n".join(f"✓ {o.name}" for o in done) + "".join(f"\n✗ {f.name}" for f in failed)
        mb.showinfo("PDF to PowerPoint", msg or "Nothing converted.")
        root.destroy()
    sys.exit(1 if failed else 0)


if __name__ == "__main__":
    main()
