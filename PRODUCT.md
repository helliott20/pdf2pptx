# Product

<!-- impeccable:product-schema 1 -->

## Platform

desktop

## Stack
Python 3 with CustomTkinter (window) on top of tkinter; tkinterdnd2 for drag and drop; PyMuPDF and python-pptx for conversion. Runs on Windows and macOS equally, launched by `PDF to PowerPoint.bat` / `.command`.

## Users
Harry, an IT operations manager, for his own occasional use: someone sends a slide deck as a PDF and he needs an editable PowerPoint back.

## Product Purpose
Turn slide-deck PDFs back into editable .pptx files: text becomes real text boxes, photos become movable pictures, everything else becomes a background image. Success is drop, convert, open, with no thinking.

## Operating Context
Used ad hoc on a work or home desktop, alongside File Explorer / Finder and PowerPoint. Input is one PDF or a handful; output lands next to the PDF or in a chosen folder.

## Capabilities and Constraints
- Add PDFs by drag and drop, file picker or folder; remove or clear.
- Options: background image quality (150 / 200 / 300 dpi), save next to each PDF or to a chosen folder, editable vs picture-only, open each file when done.
- Per-file progress and result (slide count, or the error, e.g. the .pptx is open in PowerPoint); open the output folder at the end.
- Must stay a single Python file beside `pdf2pptx.py`; no build step.

## Brand Commitments
None. Name in use: "PDF to PowerPoint".

## Product Principles
- One job: get the PDF out as an editable deck. Options never compete with it.
- Belong on the desktop: look like a utility that shipped with the OS, not a branded app.
- Quiet: no marketing colour, no flash.
- Tell the truth about each file: what happened, where it went.
