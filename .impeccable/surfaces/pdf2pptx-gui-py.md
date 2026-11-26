---
version: 1
slug: "pdf2pptx-gui-py"
primary_target: "pdf2pptx_gui.py"
related_targets: []
---

# Surface: converter window (pdf2pptx_gui.py)

Scope: the single desktop window. Mode: Operate. Platform: desktop (Windows and macOS). Code-led.
Audience/job: Harry, occasional use; drop slide PDFs, get editable .pptx files, open them.
Constraints: standard controls for each OS; not flashy; must not feel foreign to the OS; single Python file beside pdf2pptx.py.

## Direction contract
THESIS: The converter is a short public-service form: plain questions, plain answers, one green button. It refuses the app-dashboard default (dark mode toggle, coloured cards, logo tile, rounded everything).
OWN-WORLD: White ground, near-black #0B0C0C text, grey #505A5F hints, #B1B4B6 rules. Black 2px input borders, link blue #1D70B8 underlined actions, green #00703C primary button on a darker bottom edge, grey secondary buttons on the same edge. Status tags in tinted pairs (grey waiting, blue converting, green done, red failed). Square corners. System UI face.
STORY: Visitor sees a "PDFs" heading and two option questions, adds PDFs, reads each file's tag change, lands on a green confirmation panel with "Open folder"; failures collect in a red-ruled error summary.
FIRST VIEWPORT: Title and one-line hint top-left; under a plain "PDFs" heading a dashed drop area with "Choose files" and "Choose a folder"; then options as question-labelled radios and checkboxes; green "Convert PDFs" bottom-left. Drop area becomes a summary list once files are added.
FORM: Public-service form (pick, position 1 of 7). seed:dfd829f3adda4387
Raises: one body size, rank by weight only (from timetable rack); no easing, states switch instantly (from acetate manual); fixed row furniture: name, folder, tag, action (from goods catalog); status line names only the next action (from airport wayfinding).
FINISH: unreviewed and undocumented is unfinished; this build ends with the finish review, the verdict, DESIGN.md, and every shipping raster carrying its provenance
