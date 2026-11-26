#!/usr/bin/env python3
"""PDF to PowerPoint: a desktop window around pdf2pptx.py (keep both files together)."""
import os
import queue
import subprocess
import sys
import threading
import warnings
from pathlib import Path
import tkinter as tk
import tkinter.font as tkfont
from tkinter import filedialog, messagebox

warnings.filterwarnings("ignore")
sys.path.insert(0, str(Path(__file__).resolve().parent))


def _fail(msg):
    r = tk.Tk(); r.withdraw()
    messagebox.showerror("PDF to PowerPoint", msg)
    sys.exit(1)


try:
    import customtkinter as ctk
except ImportError:
    _fail("Missing a library. Run:\n\npip install customtkinter pymupdf python-pptx tkinterdnd2")
try:
    import pdf2pptx as engine
    from pdf2pptx import convert
except SystemExit as e:
    _fail(f"{e}")
except ImportError:
    _fail("pdf2pptx.py must be in the same folder as this file.")

try:  # optional drag and drop
    from tkinterdnd2 import DND_FILES, TkinterDnD
    DnDMixin = TkinterDnD.DnDWrapper
    HAS_DND = True
except Exception:
    DnDMixin = object
    HAS_DND = False

# Public-service form palette
INK = "#0B0C0C"
HINT = "#505A5F"
RULE = "#B1B4B6"
PAPER = "#FFFFFF"
LINK = "#1D70B8"
LINK_HOVER = "#003078"
GREEN = "#00703C"
GREEN_HOVER = "#005A30"
GREEN_EDGE = "#002D18"
GREEN_OFF = "#7FB79D"
GREY_BTN = "#F3F2F1"
GREY_HOVER = "#DBDAD9"
GREY_EDGE = "#929191"
RED = "#D4351C"
FOCUS = "#FFDD00"
ROW_H = 54
DROP_ON = "#F3F2F1"
TAGS = {  # (background, text)
    "Waiting": ("#E5E6E7", "#282D30"),
    "Converting": ("#BBD4EA", "#0C2D4A"),
    "Done": ("#CCE2D8", "#005A30"),
    "Failed": ("#F4CDC6", "#2A0B06"),
}
QUALITY = {"Standard": 150, "High": 200, "Very high": 300}


def open_path(p):
    p = str(p)
    if sys.platform.startswith("win"):
        os.startfile(p)
    elif sys.platform == "darwin":
        subprocess.Popen(["open", p])
    else:
        subprocess.Popen(["xdg-open", p])


def short(path, n=46):
    s = str(path)
    return s if len(s) <= n else "…" + s[-(n - 1):]


class App(ctk.CTk, DnDMixin):
    def __init__(self):
        super().__init__(fg_color=PAPER)
        if HAS_DND:
            try:
                self.TkdndVersion = TkinterDnD._require(self)
            except Exception:
                globals()["HAS_DND"] = False
        fam = tkfont.nametofont("TkDefaultFont").actual("family")
        self.f_title = ctk.CTkFont(family=fam, size=22, weight="bold")
        self.f_bold = ctk.CTkFont(family=fam, size=14, weight="bold")
        self.f_body = ctk.CTkFont(family=fam, size=14)
        self.f_link = ctk.CTkFont(family=fam, size=14, underline=True)

        self.title("PDF to PowerPoint")
        self.geometry("640x740")
        self.minsize(560, 680)
        self.rows = []
        self.outputs = []
        self.failures = []
        self.out_dir = None
        self.busy = False
        self.finished = False
        self.q = queue.Queue()
        self.inputs = []      # controls locked while a batch runs
        self.lock_links = []
        self._build()
        self.after(100, self._poll)

    # ---------------- small parts ----------------
    def _text(self, master, text, font=None, color=INK, **kw):
        return ctk.CTkLabel(master, text=text, font=font or self.f_body, text_color=color,
                            anchor="w", justify="left", **kw)

    def _link(self, master, text, cmd, color=LINK, bg=PAPER):
        """Underlined text action: clickable, Tab-reachable, Enter/Space to use, yellow focus."""
        lab = tk.Label(master, text=text, font=self.f_link, fg=color, bg=bg, cursor="hand2",
                       takefocus=1, bd=0, padx=2, pady=1, highlightthickness=0)
        lab.cmd, lab.color, lab.bg, lab.enabled = cmd, color, bg, True

        def fire(e=None):
            if lab.enabled and lab.cget("text"):
                lab.cmd()
            return "break"
        lab.bind("<Button-1>", fire)
        lab.bind("<Return>", fire)
        lab.bind("<space>", fire)
        lab.bind("<Enter>", lambda e: lab.enabled and lab.color == LINK and lab.configure(fg=LINK_HOVER))
        lab.bind("<Leave>", lambda e: lab.enabled and lab.configure(fg=lab.color if self.focus_get() is not lab else INK))
        lab.bind("<FocusIn>", lambda e: lab.configure(bg=FOCUS, fg=INK))
        lab.bind("<FocusOut>", lambda e: lab.configure(bg=lab.bg, fg=lab.color if lab.enabled else HINT))
        return lab

    def _link_state(self, lab, on):
        lab.enabled = on
        lab.configure(fg=lab.color if on else HINT, cursor="hand2" if on else "arrow",
                      takefocus=1 if on else 0)

    @staticmethod
    def _tab(w, on):
        """Keep disabled controls out of the Tab order."""
        try:
            w._canvas.configure(takefocus=1 if on else 0)
        except Exception:
            pass

    def _focusable(self, w, on, off, activate):
        """Give a CTk control keyboard focus with the yellow focus state."""
        c = w._canvas
        c.configure(takefocus=1)
        c.bind("<FocusIn>", lambda e: on(), add="+")
        c.bind("<FocusOut>", lambda e: off(), add="+")
        for k in ("<Return>", "<space>"):
            c.bind(k, lambda e: (activate(), "break")[1], add="+")

    def _button(self, master, text, cmd, primary=False, width=None):
        """Square button sitting on a darker bottom edge, like a form button."""
        edge = ctk.CTkFrame(master, fg_color=GREEN_EDGE if primary else GREY_EDGE, corner_radius=0)
        b = ctk.CTkButton(edge, text=text, command=cmd, corner_radius=0, border_width=0,
                          fg_color=GREEN if primary else GREY_BTN,
                          hover_color=GREEN_HOVER if primary else GREY_HOVER,
                          text_color=PAPER if primary else INK, text_color_disabled=PAPER if primary else HINT,
                          font=self.f_bold if primary else self.f_body,
                          height=40 if primary else 34, width=width or (170 if primary else 120))
        b.pack(pady=(0, 2))
        edge.button = b
        base_fg = GREEN if primary else GREY_BTN
        base_tx = PAPER if primary else INK

        def on():
            if b.cget("state") != "disabled":
                b.configure(fg_color=FOCUS, text_color=INK)

        def off():
            if b.cget("state") != "disabled":
                b.configure(fg_color=base_fg, text_color=base_tx)
        self._focusable(b, on, off, lambda: b.cget("state") != "disabled" and b.invoke())
        return edge

    def _rule(self, master):
        return ctk.CTkFrame(master, height=1, fg_color=RULE, corner_radius=0)

    # ---------------- layout ----------------
    def _build(self):
        page = ctk.CTkFrame(self, fg_color=PAPER, corner_radius=0)
        page.pack(fill="both", expand=True, padx=32, pady=(26, 22))
        page.grid_columnconfigure(0, weight=1)
        page.grid_rowconfigure(5, weight=1)
        self.page = page

        self._text(page, "Convert PDFs to PowerPoint", self.f_title).grid(row=0, column=0, sticky="w")
        self._text(page, "Text comes out as editable text boxes and photos as pictures you can move.",
                   color=HINT).grid(row=1, column=0, sticky="w", pady=(4, 18))

        # error summary and confirmation sit here when needed
        self.notice = ctk.CTkFrame(page, fg_color=PAPER, corner_radius=0)
        self.notice.grid_columnconfigure(0, weight=1)

        self._text(page, "PDFs", self.f_bold).grid(row=3, column=0, sticky="w")
        self.list_hint = self._text(page, "Add one or more PDFs, or a whole folder of them.", color=HINT)
        self.list_hint.grid(row=4, column=0, sticky="w", pady=(2, 8))

        # drop area: dashed box when empty, summary list when filled
        holder = ctk.CTkFrame(page, fg_color=PAPER, corner_radius=0)
        holder.grid(row=5, column=0, sticky="nsew")
        holder.grid_columnconfigure(0, weight=1)
        holder.grid_rowconfigure(0, weight=1)
        holder.grid_rowconfigure(2, weight=0)

        self.drop = tk.Canvas(holder, bg=PAPER, highlightthickness=0, height=150)
        self.drop_inner = ctk.CTkFrame(self.drop, fg_color=PAPER, corner_radius=0)
        self._text(self.drop_inner, "Drag and drop PDFs or a folder here" if HAS_DND else
                   "Choose the PDFs you want to convert", self.f_bold).pack()
        btns = ctk.CTkFrame(self.drop_inner, fg_color="transparent"); btns.pack(pady=(12, 0))
        self._button(btns, "Choose files", self.add_files).pack(side="left", padx=(0, 10))
        self._button(btns, "Choose a folder", self.add_folder, width=140).pack(side="left")
        self.drop_win = self.drop.create_window(0, 0, window=self.drop_inner)
        self.drop.bind("<Configure>", self._draw_drop)

        self.listf = ctk.CTkScrollableFrame(holder, fg_color=PAPER, corner_radius=0,
                                            scrollbar_button_color=RULE, scrollbar_button_hover_color=HINT)
        self.listf.grid_columnconfigure(0, weight=1)
        try:
            self.listf._scrollbar.configure(corner_radius=0, width=10, minimum_pixel_length=24)
        except Exception:
            pass
        holder.bind("<Configure>", self._snap_list)
        self.holder = holder
        self.list_actions = ctk.CTkFrame(holder, fg_color=PAPER, corner_radius=0)
        for text, cmd in (("Add files", self.add_files), ("Add a folder", self.add_folder)):
            b = self._button(self.list_actions, text, cmd)
            b.pack(side="left", padx=(0, 10))
            self.inputs.append(b.button)
        clear = self._link(self.list_actions, "Clear list", self.clear)
        clear.pack(side="right")
        self.lock_links.append(clear)

        if HAS_DND:
            for w in (self.drop, self.drop_inner, self.listf, self.listf._parent_canvas, holder):
                try:
                    w.drop_target_register(DND_FILES)
                    w.dnd_bind("<<Drop>>", self._on_drop)
                    w.dnd_bind("<<DropEnter>>", lambda e: self._drop_hl(True) or e.action)
                    w.dnd_bind("<<DropLeave>>", lambda e: self._drop_hl(False) or e.action)
                except Exception:
                    pass

        # options
        opts = ctk.CTkFrame(page, fg_color=PAPER, corner_radius=0)
        opts.grid(row=6, column=0, sticky="ew", pady=(22, 0))
        self.opts = opts
        opts.grid_columnconfigure(0, weight=1)

        self._text(opts, "Where should the PowerPoint files go?", self.f_bold).grid(row=0, column=0, sticky="w")
        where = ctk.CTkFrame(opts, fg_color=PAPER); where.grid(row=1, column=0, sticky="w", pady=(6, 0))
        self.save = tk.StringVar(value="same")
        self._radio(where, "Next to each PDF", self.save, "same", self._save_changed).pack(side="left", padx=(0, 22))
        self._radio(where, "In a folder I choose", self.save, "custom", self._save_changed).pack(side="left")
        self.where_row = ctk.CTkFrame(opts, fg_color=PAPER)
        self.where_label = self._text(self.where_row, "", color=HINT)
        self.where_label.pack(side="left")
        change = self._link(self.where_row, "Change", self._pick_out_dir)
        change.pack(side="left", padx=(10, 0))
        self.lock_links.append(change)

        self._text(opts, "Image quality", self.f_bold).grid(row=3, column=0, sticky="w", pady=(18, 0))
        self._text(opts, "Used for logos, shapes and backgrounds. Higher means bigger files.",
                   color=HINT).grid(row=4, column=0, sticky="w", pady=(2, 0))
        q = ctk.CTkFrame(opts, fg_color=PAPER); q.grid(row=5, column=0, sticky="w", pady=(6, 0))
        self.quality = tk.StringVar(value="High")
        for name in QUALITY:
            self._radio(q, name, self.quality, name).pack(side="left", padx=(0, 22))

        chk = ctk.CTkFrame(opts, fg_color=PAPER); chk.grid(row=6, column=0, sticky="w", pady=(18, 0))
        self.editable = tk.BooleanVar(value=True)
        self.open_after = tk.BooleanVar(value=False)
        self._check(chk, "Keep text and pictures editable", self.editable).pack(anchor="w")
        self._check(chk, "Open each file when it’s done", self.open_after).pack(anchor="w", pady=(8, 0))

        # action
        act = ctk.CTkFrame(page, fg_color=PAPER, corner_radius=0)
        act.grid(row=7, column=0, sticky="ew", pady=(24, 0))
        self.go = self._button(act, "Convert PDFs", self.start, primary=True)
        self.go.pack(side="left")
        self.status = self._text(act, "", color=HINT)
        self.status.pack(side="left", padx=(16, 0))
        self.bind("<Return>", lambda e: self.start())
        self._refresh()

    def _radio(self, master, text, var, value, cmd=None):
        w = self._radio_raw(master, text, var, value, cmd)
        self._focusable(w, lambda: w.configure(bg_color=FOCUS), lambda: w.configure(bg_color=PAPER),
                        lambda: w.cget("state") != "disabled" and w.invoke())
        self.inputs.append(w)
        return w

    def _radio_raw(self, master, text, var, value, cmd=None):
        return ctk.CTkRadioButton(master, text=text, variable=var, value=value, command=cmd,
                                  font=self.f_body, text_color=INK, fg_color=INK, border_color=INK,
                                  hover_color=GREY_HOVER, radiobutton_width=22, radiobutton_height=22,
                                  border_width_unchecked=2, border_width_checked=7, width=1)

    def _check(self, master, text, var):
        w = self._check_raw(master, text, var)
        self._focusable(w, lambda: w.configure(bg_color=FOCUS), lambda: w.configure(bg_color=PAPER),
                        lambda: w.cget("state") != "disabled" and w.toggle())
        self.inputs.append(w)
        return w

    def _check_raw(self, master, text, var):
        return ctk.CTkCheckBox(master, text=text, variable=var, onvalue=True, offvalue=False,
                               font=self.f_body, text_color=INK, fg_color=INK, border_color=INK,
                               hover_color=GREY_HOVER, checkmark_color=PAPER, corner_radius=0,
                               border_width=2, checkbox_width=22, checkbox_height=22, width=1)

    def _draw_drop(self, e=None):
        c = self.drop
        c.delete("box")
        w, h = c.winfo_width(), c.winfo_height()
        fill = DROP_ON if getattr(self, "_drop_on", False) else PAPER
        c.create_rectangle(1, 1, w - 2, h - 2, outline=HINT, width=2, dash=(6, 4), fill=fill, tags="box")
        c.tag_lower("box")
        self.drop_inner.configure(fg_color=fill)
        c.coords(self.drop_win, w / 2, h / 2)

    def _snap_list(self, e=None):
        """Size the list to end on a row boundary so no row is cut in half."""
        if not self.rows:
            return
        try:
            k = ctk.ScalingTracker.get_widget_scaling(self.listf)
        except Exception:
            k = 1.0
        row_px = int(round(ROW_H * k))
        avail = self.holder.winfo_height() - self.list_actions.winfo_reqheight() - int(14 * k)
        n = max(1, min(len(self.rows), avail // row_px))
        canvas = self.listf._parent_canvas
        canvas.configure(height=n * row_px, yscrollincrement=row_px)
        try:
            sb = self.listf._scrollbar
            sb.configure(height=n * ROW_H)
            fits = len(self.rows) <= n
            sb.configure(button_color=PAPER if fits else RULE, button_hover_color=PAPER if fits else HINT)
            if fits:
                canvas.yview_moveto(0)
        except Exception:
            pass

    def _drop_hl(self, on):
        if self.busy or self.finished:
            on = False
        self._drop_on = on
        if self.rows:
            self.listf.configure(fg_color=DROP_ON if on else PAPER)
        else:
            self._draw_drop()

    # ---------------- notices ----------------
    def _clear_notice(self):
        for w in self.notice.winfo_children():
            w.destroy()
        self.notice.grid_forget()

    def _show_notices(self):
        self._clear_notice()
        if self.failures or self.outputs:
            self.notice.grid(row=2, column=0, sticky="ew")
        r = 0
        if self.failures:
            box = ctk.CTkFrame(self.notice, fg_color=RED, corner_radius=0)
            box.grid(row=r, column=0, sticky="ew", pady=(0, 16)); r += 1
            inner = ctk.CTkFrame(box, fg_color=PAPER, corner_radius=0)
            inner.pack(fill="both", padx=4, pady=4)
            self._text(inner, "There is a problem", self.f_bold).pack(anchor="w", padx=14, pady=(12, 4))
            for f, err in self.failures:
                self._text(inner, f"{f.name}: {err}", color=RED, wraplength=520).pack(anchor="w", padx=14)
            ctk.CTkFrame(inner, height=10, fg_color=PAPER).pack()
        if self.outputs:
            n = len(self.outputs)
            box = ctk.CTkFrame(self.notice, fg_color=GREEN, corner_radius=0)
            box.grid(row=r, column=0, sticky="ew", pady=(0, 16))
            self._text(box, f"{n} PowerPoint file{'s' if n != 1 else ''} created", self.f_title,
                       color=PAPER).pack(anchor="w", padx=18, pady=(14, 2))
            one_folder = len({o.parent for o in self.outputs}) == 1
            where = ("in " + short(self.outputs[0].parent, 40)) if one_folder else \
                "next to each PDF. Use Open on a row to view one"
            line = ctk.CTkFrame(box, fg_color=GREEN); line.pack(anchor="w", padx=18, pady=(0, 14))
            self._text(line, f"Saved {where}.", color=PAPER, fg_color=GREEN).pack(side="left")
            if one_folder:
                self._link(line, "Open folder", self.open_folder, color=PAPER, bg=GREEN).pack(side="left", padx=(10, 0))

    # ---------------- file list ----------------
    def _row(self, path):
        row = ctk.CTkFrame(self.listf, fg_color=PAPER, corner_radius=0, height=ROW_H)
        row.grid_propagate(False)
        row.grid_columnconfigure(0, weight=1)
        row.grid_rowconfigure(0, weight=1)
        row.grid_rowconfigure(1, weight=1)
        row.path = path
        row.out = None
        row.name = self._text(row, path.name, self.f_bold, height=20)
        row.name.grid(row=0, column=0, sticky="sw")
        row.detail = self._text(row, short(path.parent), color=HINT, height=20)
        row.detail.grid(row=1, column=0, sticky="nw")
        bg, fg = TAGS["Waiting"]
        row.tag = ctk.CTkLabel(row, text="Waiting", font=self.f_bold, fg_color=bg, text_color=fg,
                               corner_radius=0, width=112, height=26)
        row.tag.grid(row=0, column=1, rowspan=2, padx=(12, 12))
        row.action = self._link(row, "Remove", lambda r=row: self._row_action(r))
        row.action.configure(width=7, anchor="w")
        row.action.grid(row=0, column=2, rowspan=2, padx=(0, 4))
        row.line = self._rule(row)
        row.line.grid(row=2, column=0, columnspan=3, sticky="ew")
        return row

    def _row_action(self, row):
        if row.out:
            open_path(row.out)
        else:
            self._remove_row(row)

    def _set_tag(self, row, state, detail=None, color=HINT):
        bg, fg = TAGS[state]
        row.tag.configure(text=state, fg_color=bg, text_color=fg)
        if detail is not None:
            row.detail.configure(text=detail, text_color=color)
        if state == "Done":
            row.action.configure(text="Open")
            self._link_state(row.action, True)
        elif state != "Waiting":
            row.action.configure(text="")
            self._link_state(row.action, False)

    def _add(self, paths):
        if self.busy:
            return
        if self.finished:  # a finished batch makes way for the next one
            self.clear()
        known = {r.path for r in self.rows}
        for p in paths:
            p = Path(p)
            items = sorted(x for x in p.iterdir() if x.suffix.lower() == ".pdf") if p.is_dir() else [p]
            for f in items:
                if f.suffix.lower() == ".pdf" and f.exists() and f not in known:
                    row = self._row(f)
                    row.grid(row=len(self.rows), column=0, sticky="ew")
                    self.rows.append(row)
                    known.add(f)
        self._refresh()

    def _remove_row(self, row):
        if self.busy:
            return
        row.destroy()
        self.rows.remove(row)
        for i, r in enumerate(self.rows):
            r.grid(row=i, column=0, sticky="ew")
        self._refresh()

    def clear(self):
        if self.busy:
            return
        for r in self.rows:
            r.destroy()
        self.rows, self.outputs, self.failures = [], [], []
        self.finished = False
        self._clear_notice()
        self.opts.grid()
        self._refresh()

    def _refresh(self):
        n = len(self.rows)
        if n:
            self.drop.grid_forget()
            self.listf.grid(row=0, column=0, sticky="new")
            self.holder.grid_rowconfigure(0, weight=0)
            self.holder.grid_rowconfigure(2, weight=1)
            self.after_idle(self._snap_list)
            self.list_actions.grid(row=1, column=0, sticky="ew", pady=(12, 0))
            self.list_hint.configure(text=f"{n} PDF{'s' if n != 1 else ''} added. Drop more onto the list "
                                     "to add them." if HAS_DND else f"{n} PDF{'s' if n != 1 else ''} added.")
        else:
            self.listf.grid_forget()
            self.list_actions.grid_forget()
            self.holder.grid_rowconfigure(2, weight=0)
            self.holder.grid_rowconfigure(0, weight=1)
            self.drop.grid(row=0, column=0, sticky="nsew")
            self.list_hint.configure(text="Add one or more PDFs, or a whole folder of them.")
        if not self.busy and not self.finished:
            self.status.configure(text="Add PDFs to start." if not n else
                                  f"Ready to convert {n} PDF{'s' if n != 1 else ''}.")
            self.go.button.configure(state="normal" if n else "disabled",
                                     fg_color=GREEN if n else GREEN_OFF)
            self._tab(self.go.button, bool(n))
            self.go.configure(fg_color=GREEN_EDGE if n else GREEN_OFF)

    def _on_drop(self, e):
        self._drop_hl(False)
        self._add(self.tk.splitlist(e.data))
        return e.action

    def add_files(self):
        self._add(filedialog.askopenfilenames(title="Choose PDFs", filetypes=[("PDF files", "*.pdf")]))

    def add_folder(self):
        d = filedialog.askdirectory(title="Choose a folder of PDFs")
        if d:
            self._add([d])

    def _save_changed(self):
        if self.save.get() == "custom" and not self.out_dir:
            self._pick_out_dir()
        self._show_where()

    def _pick_out_dir(self):
        d = filedialog.askdirectory(title="Save PowerPoint files to")
        if d:
            self.out_dir = Path(d)
        if not self.out_dir:
            self.save.set("same")
        self._show_where()

    def _show_where(self):
        if self.save.get() == "custom" and self.out_dir:
            self.where_label.configure(text=short(self.out_dir))
            self.where_row.grid(row=2, column=0, sticky="w", pady=(6, 0))
        else:
            self.where_row.grid_forget()

    def _lock(self, busy):
        for w in self.inputs:
            try:
                w.configure(state="disabled" if busy else "normal")
            except Exception:
                pass
            self._tab(w, not busy)
        for lab in self.lock_links:
            self._link_state(lab, not busy)
        if busy:
            for r in self.rows:
                if not r.out:
                    r.action.configure(text="")
                    self._link_state(r.action, False)

    # ---------------- conversion ----------------
    def start(self):
        if self.busy or not self.rows:
            return
        if self.finished:
            self.status.configure(text="Add more PDFs to start again.")
            return
        self.busy = True
        self._lock(True)
        self.outputs, self.failures = [], []
        self._clear_notice()
        self.go.button.configure(state="disabled", text="Converting", fg_color=GREEN_OFF)
        self._tab(self.go.button, False)
        self.go.configure(fg_color=GREEN_OFF)
        out_dir = self.out_dir if self.save.get() == "custom" else None
        args = ([r.path for r in self.rows], out_dir, QUALITY[self.quality.get()], not self.editable.get())
        threading.Thread(target=self._work, args=args, daemon=True).start()

    def _work(self, files, out_dir, dpi, flat):
        for i, f in enumerate(files):
            self.q.put(("start", i, len(files)))
            try:
                target = (out_dir / f.with_suffix(".pptx").name) if out_dir else None
                out, n = convert(f, target, dpi, flat)
                self.q.put(("ok", i, out, n))
            except PermissionError:
                self.q.put(("err", i, "the PowerPoint file is open. Close it in PowerPoint and convert again."))
            except Exception as e:
                open_errs = tuple(t for t in (getattr(engine.fitz, "FileDataError", None),
                                              getattr(engine.fitz, "EmptyFileError", None)) if t)
                if open_errs and isinstance(e, open_errs):
                    msg = "this file can’t be opened as a PDF. It may be damaged or not really a PDF."
                elif "password-protected" in str(e):
                    msg = "this PDF is password-protected. Remove the password and try again."
                else:
                    msg = str(e) or type(e).__name__
                self.q.put(("err", i, msg[:160]))
        self.q.put(("done", len(files)))

    def _poll(self):
        try:
            while True:
                m = self.q.get_nowait()
                if m[0] == "start":
                    _, i, total = m
                    self._set_tag(self.rows[i], "Converting")
                    self.status.configure(text=f"Converting {i + 1} of {total}")
                elif m[0] == "ok":
                    _, i, out, n = m
                    self.outputs.append(out)
                    self.rows[i].out = out
                    self._set_tag(self.rows[i], "Done", f"{out.name}, {n} slide{'s' if n != 1 else ''}")
                    if self.open_after.get():
                        open_path(out)
                elif m[0] == "err":
                    _, i, err = m
                    self.failures.append((self.rows[i].path, err))
                    self._set_tag(self.rows[i], "Failed", "Could not convert. See the problem above.", RED)
                elif m[0] == "done":
                    self.busy = False
                    self._lock(False)
                    failed = [r for r in self.rows if not r.out]
                    for i, r in enumerate(failed + [r for r in self.rows if r.out]):
                        r.grid(row=i, column=0, sticky="ew")
                    self.listf._parent_canvas.yview_moveto(0)
                    self.finished = True
                    self.go.button.configure(text="Convert PDFs")
                    self.go.button.configure(state="disabled", fg_color=GREEN_OFF)
                    self._tab(self.go.button, False)
                    self.go.configure(fg_color=GREEN_OFF)
                    self.status.configure(text="Add more PDFs to convert another batch.")
                    self.opts.grid_remove()
                    self._show_notices()
        except queue.Empty:
            pass
        self.after(100, self._poll)

    def open_folder(self):
        if self.outputs:
            open_path(self.outputs[-1].parent)


if __name__ == "__main__":
    ctk.set_appearance_mode("light")
    app = App()
    if len(sys.argv) > 1:  # PDFs dropped onto the launcher icon
        app._add(sys.argv[1:])
    app.mainloop()
