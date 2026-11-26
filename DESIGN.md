---
name: PDF to PowerPoint
description: A short public-service form that turns slide PDFs back into editable decks.
colors:
  ink: "#0B0C0C"
  hint-grey: "#505A5F"
  rule-grey: "#B1B4B6"
  paper: "#FFFFFF"
  link-blue: "#1D70B8"
  link-blue-hover: "#003078"
  go-green: "#00703C"
  go-green-hover: "#005A30"
  go-green-edge: "#002D18"
  go-green-off: "#7FB79D"
  button-grey: "#F3F2F1"
  button-grey-hover: "#DBDAD9"
  button-grey-edge: "#929191"
  error-red: "#D4351C"
  focus-yellow: "#FFDD00"
  tag-waiting-bg: "#E5E6E7"
  tag-waiting-text: "#282D30"
  tag-converting-bg: "#BBD4EA"
  tag-converting-text: "#0C2D4A"
  tag-done-bg: "#CCE2D8"
  tag-done-text: "#005A30"
  tag-failed-bg: "#F4CDC6"
  tag-failed-text: "#2A0B06"
typography:
  headline:
    fontFamily: "system-ui, Segoe UI, -apple-system, sans-serif"
    fontSize: "22px"
    fontWeight: 700
  label:
    fontFamily: "system-ui, Segoe UI, -apple-system, sans-serif"
    fontSize: "14px"
    fontWeight: 700
  body:
    fontFamily: "system-ui, Segoe UI, -apple-system, sans-serif"
    fontSize: "14px"
    fontWeight: 400
rounded:
  none: "0px"
spacing:
  hairline: "2px"
  tight: "6px"
  row-gap: "12px"
  group: "18px"
  section: "22px"
  gutter: "32px"
components:
  button-primary:
    backgroundColor: "{colors.go-green}"
    textColor: "{colors.paper}"
    typography: "{typography.label}"
    rounded: "{rounded.none}"
    height: "40px"
    width: "170px"
  button-primary-hover:
    backgroundColor: "{colors.go-green-hover}"
  button-primary-disabled:
    backgroundColor: "{colors.go-green-off}"
    textColor: "{colors.paper}"
  button-primary-focus:
    backgroundColor: "{colors.focus-yellow}"
    textColor: "{colors.ink}"
  button-secondary:
    backgroundColor: "{colors.button-grey}"
    textColor: "{colors.ink}"
    typography: "{typography.body}"
    rounded: "{rounded.none}"
    height: "34px"
    width: "120px"
  button-secondary-hover:
    backgroundColor: "{colors.button-grey-hover}"
  button-secondary-focus:
    backgroundColor: "{colors.focus-yellow}"
    textColor: "{colors.ink}"
  link-action:
    textColor: "{colors.link-blue}"
    typography: "{typography.body}"
  link-action-hover:
    textColor: "{colors.link-blue-hover}"
  link-action-focus:
    backgroundColor: "{colors.focus-yellow}"
    textColor: "{colors.ink}"
  status-tag-waiting:
    backgroundColor: "{colors.tag-waiting-bg}"
    textColor: "{colors.tag-waiting-text}"
    typography: "{typography.label}"
    rounded: "{rounded.none}"
    width: "112px"
    height: "26px"
  status-tag-converting:
    backgroundColor: "{colors.tag-converting-bg}"
    textColor: "{colors.tag-converting-text}"
  status-tag-done:
    backgroundColor: "{colors.tag-done-bg}"
    textColor: "{colors.tag-done-text}"
  status-tag-failed:
    backgroundColor: "{colors.tag-failed-bg}"
    textColor: "{colors.tag-failed-text}"
  file-row:
    backgroundColor: "{colors.paper}"
    height: "54px"
  confirmation-panel:
    backgroundColor: "{colors.go-green}"
    textColor: "{colors.paper}"
    rounded: "{rounded.none}"
    padding: "14px 18px"
  error-summary:
    backgroundColor: "{colors.paper}"
    textColor: "{colors.ink}"
    rounded: "{rounded.none}"
    padding: "12px 14px"
---

# Design System: PDF to PowerPoint

## Overview

**Creative North Star: "The Short Public-Service Form"**

The window reads as a plain form: a title, a one-line hint, a "PDFs" heading, two option questions, and one green button. Every control is a question with a plain answer. There is no app chrome, no cards, no logo tile, no dark mode, and nothing decorative; the only colour that carries weight is the green of the one action and the green of the result.

Density is calm and vertical. Content sits in a single left-aligned column on white, separated by space and thin grey rules rather than boxes. State is told in words and in tinted tags, and every state change is instant. The only framed things in the window are the dashed drop area, the red-ruled error summary and the solid green confirmation panel, and each of those appears only when it has something to say.

**Key Characteristics:**
- White ground, near-black text, one grey for hints.
- Square corners on every rectangle.
- Buttons sit on a 2px darker bottom edge; one green primary, grey secondaries.
- Text actions are underlined blue links, not buttons.
- One yellow focus state shared by every focusable control.
- One body size; rank comes from weight.
- No motion: hover, focus and status changes switch instantly.

## Colors

A public-service form palette: ink on white, one grey for hints, one grey for rules, one green for go, one red for problems, one yellow for focus.

### Primary
- **Go Green** (go-green): the "Convert PDFs" button and the confirmation panel background. Nothing else is filled green.
- **Go Green Hover** (go-green-hover): primary button hover.
- **Go Green Edge** (go-green-edge): the 2px bottom edge under the primary button.
- **Go Green Off** (go-green-off): the primary button and its edge when there is nothing to convert, while converting, and after a batch finishes. White on it is 2.3:1, so it carries only the disabled button label and never active text.

### Secondary
- **Link Blue** (link-blue): underlined text actions ("Clear list", "Change", "Remove", "Open"). Hover darkens to **Link Blue Hover** (link-blue-hover).

### Tertiary
- **Problem Red** (error-red): the 4px frame of the error summary, each error line inside it, and the "Could not convert" detail line of a failed row.
- **Focus Yellow** (focus-yellow): the background of whichever control has keyboard focus, with ink text on it.

### Neutral
- **Ink** (ink): all headings, labels and body text; radio and checkbox borders and fills.
- **Hint Grey** (hint-grey): hint lines under headings, folder paths in rows, the status line, the dashed drop border, disabled links.
- **Rule Grey** (rule-grey): 1px row dividers and the scrollbar thumb.
- **Paper** (paper): the ground, and text on green.
- **Button Grey** (button-grey): secondary button fill; also the drop-area highlight while files are dragged over. Hover goes to **Button Grey Hover** (button-grey-hover), edge is **Button Grey Edge** (button-grey-edge).

### Status tag pairs
Each status is a tinted background with a dark text of the same hue: grey Waiting (tag-waiting-bg / tag-waiting-text), blue Converting (tag-converting-bg / tag-converting-text), green Done (tag-done-bg / tag-done-text), red Failed (tag-failed-bg / tag-failed-text). All pairs measure above 6:1.

### Named Rules
**The One Green Rule.** Solid green means the one action or its result: the primary button and the confirmation panel. Never fill anything else green.

**The Yellow Means Focus Rule.** Focus Yellow is used for keyboard focus and nothing else; every focusable control (buttons, links, radios, checkboxes) shows it the same way, as a yellow fill behind ink text. Disabled controls leave the Tab order, so focus is always yellow.

## Typography

**Body Font:** the operating system's UI face, read at runtime from TkDefaultFont (Segoe UI on Windows, the system face on macOS).

**Character:** no chosen typeface; the window borrows the desktop's own voice so it looks like a utility that shipped with the OS.

### Hierarchy
- **Headline** (bold, 22px): the window title "Convert PDFs to PowerPoint" and the confirmation panel heading ("3 PowerPoint files created"). Nothing else.
- **Label** (bold, 14px): section headings and questions ("PDFs", "Where should the PowerPoint files go?", "Image quality"), file names in rows, status tags, the primary button, the error-summary heading.
- **Body** (regular, 14px): hints, answers beside radios and checkboxes, folder paths, status line, secondary button labels. Links are body with an underline.

### Named Rules
**The One Size Rule.** Everything below the headline is 14px; rank comes from weight (bold vs regular) and colour (ink vs hint grey), never from a third size.

## Layout

A single column inside a 640 x 740 window (minimum 560 x 680), with a 32px left and right gutter, 26px above and 22px below. Content is left-aligned; the only right-aligned item is the "Clear list" link and each row's action link.

Vertical rhythm: 4px from title to its hint, 18px below it; 2px from a heading to its hint and 6-8px to the controls; 18px between option groups; 22-24px between major blocks (list, options, action). Radios in a row are spaced 22px apart; secondary buttons 10px apart.

The PDFs block is the one part that grows. Empty, it shows a 150px dashed drop area with the two choose buttons centred inside. Filled, it becomes a scrolling list of fixed 54px rows, sized so the visible list always ends on a whole row, with "Add files", "Add a folder" and "Clear list" beneath. After a batch, the options block is removed and notices appear above the PDFs heading, error summary first, confirmation second.

### Named Rules
**The Fixed Furniture Rule.** Every file row has the same four parts in the same places: bold name over a grey detail line on the left, a 112px status tag, then one text action. Detail and action change with state; the positions never do.

**The Next Step Rule.** The status line beside the primary button names only what to do next ("Add PDFs to start.", "Ready to convert 4 PDFs.", "Converting 2 of 4").

## Elevation & Depth

Flat. There are no shadows anywhere. Depth is said with two devices only: the 2px darker bottom edge beneath every button, and frames (dashed 2px hint-grey for the drop area, solid 4px red for the error summary, solid green fill for the confirmation panel).

### Named Rules
**The Edge Not Shadow Rule.** A button's lift is a solid 2px band of a darker shade directly beneath it, with no blur and no offset sideways.

## Shapes

Square corners on every rectangle: buttons, tags, panels, the drop area, checkboxes and the scrollbar thumb (0px). The only curves are the radio buttons, which stay circles (22px, 2px ink ring unchecked, 7px ink ring checked) because that is what a radio is. Borders are 1px for rules, 2px for inputs and the dashed drop area, 4px for the error summary.

## Components

### Buttons
Square blocks standing on a darker 2px edge.
- **Primary:** Go Green, white bold label, 170 x 40px, on a Go Green Edge band. One per window: "Convert PDFs", bottom-left.
- **Secondary:** Button Grey, ink regular label, 120 x 34px (140px for "Choose a folder"), on a Button Grey Edge band.
- **Hover:** fill darkens one step, instantly.
- **Focus:** fill turns Focus Yellow with ink text; Enter or Space activates.
- **Disabled:** primary turns Go Green Off, fill and edge together; label "Converting" while a batch runs. Disabled buttons drop out of the Tab order, so focus only ever lands on a live control.

### Text actions (links)
- Underlined Link Blue at body size, 2px horizontal padding. Hover to Link Blue Hover; focus gives a yellow background with ink text. Disabled links turn Hint Grey and drop out of the Tab order.
- On the green confirmation panel the link is white ("Open folder").

### Radios and checkboxes
- 22px, ink border 2px; checked radio fills to a 7px ring, checked checkbox fills ink with a white tick. Checkbox corners are square.
- Focus puts the yellow fill behind the whole control and its label. Hover tints Button Grey Hover. Disabled radios and checkboxes leave the Tab order.
- Always grouped under a bold question; answers sit side by side (radios) or stacked (checkboxes).

### Status tags
- 112 x 26px square tinted block, bold label centred. Four states, see Colors.

### File rows
- 54px tall, paper ground, 1px Rule Grey line underneath. Bold file name over a hint-grey folder path; after conversion the path becomes "name.pptx, N slides", or a red "Could not convert. See the problem above." Action reads "Remove" before, "Open" after, blank while busy. Failed rows sort to the top when a batch finishes.
- The list's scrollbar is a 10px square Rule Grey thumb (Hint Grey on hover). It is hidden whenever every row fits and appears only when there is something to scroll.

### Drop area (signature)
- Dashed 2px Hint Grey rectangle (6 on, 4 off), 150px tall, bold prompt centred with two secondary buttons beneath. Fills Button Grey while files are dragged over it. Replaced by the file list once anything is added.

### Error summary (signature)
- 4px Problem Red frame around a white box. Bold ink "There is a problem", then one red line per failed file: "file.pdf: what went wrong. What to do."

### Confirmation panel (signature)
- Solid Go Green block, 18px side padding. Headline-size white count ("3 PowerPoint files created"), then a white line saying where they were saved, with a white "Open folder" link when all went to one folder.

## Do's and Don'ts

### Do:
- **Do** phrase every option group as a bold question with plain answers beneath it.
- **Do** keep exactly one green primary button per window, bottom-left, with the status line to its right.
- **Do** put every button on its 2px darker bottom edge.
- **Do** use underlined Link Blue text for minor actions (remove, open, change, clear).
- **Do** show keyboard focus as a Focus Yellow fill with ink text on every focusable control.
- **Do** report results in words: tag state, slide count, the saved location, the exact problem and its fix.

### Don't:
- **Don't** round any rectangle; only radio buttons are circles.
- **Don't** add shadows, gradients or blur.
- **Don't** add a third type size or a display face; the system UI face at 22 and 14 is the whole ramp.
- **Don't** animate: no easing, fades or slides. States switch instantly.
- **Don't** fill anything green except the primary button and the confirmation panel.
- **Don't** use Go Green Off behind any text other than a disabled button label.
