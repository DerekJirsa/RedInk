# RedInk: pending things

Last updated 2027-01-01. Tick or delete an item when it is done, and add new ones as they come up.
Background and measurements are in [word-analysis.md](word-analysis.md) (section numbers in brackets).

## Next module: fields and table of contents

1. [x] Table of Contents (References tab), Update Table and F9 for it (48).
2. [x] Update other fields with F9; shade fields as Word does; insert Date and Time (50).

- [ ] Fields (50): `REF`, other languages for dates, page fields typed in headers

- [ ] Table of contents (48): choose the levels, update page numbers only, headings by outline level,
  list numbers in entries, drop the bookmarks an update leaves unused; try Ctrl+click by hand
- [ ] The "(not saved)" mark can linger for a few seconds after saving a long document
- [ ] The screen once showed 5 of 20 typed characters three seconds later (window driven off-screen;
  all 20 were in the document and showed later): check by hand on a long file
- [ ] **Typed characters sometimes go missing from the saved file** (test script posting keystrokes,
  window mostly in the background). Side by side, 8 runs of 384 characters each: the version before
  live resizing and the blinking caret lost text in 1, the current one in 4, one saving nothing. A
  counter in the window procedure showed one character lost after it and two that never reached it.
  Also seen with the blink, the spell checker or the recovery save turned off. Cause unknown; not
  checked with real typing
- [ ] Speed (49): keep the layout of unchanged paragraphs, so that longer files type as fast as Word

## Code audit (2027-01-01)

Done: the code is in folders (app/AGENTS.md), the largest files and functions are split, screen,
PDF and table of contents share one layout pipeline, repeated helpers are in one place, and
`blood bench` times the work. Undo keeps only what changed.

Left over:

- [ ] Keep unchanged paragraphs' layout between keystrokes (left out on purpose; the biggest cost
  of typing in a long file)
- [ ] A revision number, so that asking "is there anything to save?" need not copy the document
- [ ] Recovery copy off the UI thread: 18 ms every 5 s at about 300 pages, not worth a thread yet
- [ ] Enter and paste still rebuild the list of paragraphs
- [ ] Group a run of Backspaces into one undo step, once checked against Word
- [ ] Comment cards and the page thumbnails are still made afresh at each relayout or frame
- [ ] `draw_page`, `on_page`, `paint` and `draw_words` are long functions
- [ ] A link's notes and comments are read now; saving them back is not tested

## Queue

In this order:

1. [x] Speed with long documents (49)
2. [x] Finish fields: F9 for other fields, field shading, Insert Date and Time (50)
3. [x] Columns (51)
4. [x] Hand testing of what is listed under "To try by hand"

## To revisit

- [ ] **Replace controls** (23): they stay in the navigation pane for now. Decide later whether to move to a
  separate dialog like Word's.

## Modules to build

- [x] Headers, footers and page numbers (24)
- [x] Text colour, highlight and hyperlinks (25)
- [x] Clipboard: formatting to and from other programs, paste options (53)
- [x] Page layout: margins, paper size, orientation (26)
- [x] Spell check (27)
- [x] Footnotes and endnotes: insert, edit, delete (39)
- [x] Comments: insert, edit, reply, resolve, delete (38)
- [x] Track changes: record insertions and deletions, accept and reject (40)
- [x] Review tab: Spelling, Word Count, comment and change navigation (40)
- [ ] Track changes, the rest: formatting, paragraph settings, table rows and columns, headers and
  footers; a deletion inside another person's insertion keeps only the deletion (40)
- [ ] Review tab, the rest: Display for Review, Reviewing pane, Compare, Restrict Editing, Thesaurus,
  Translate, Language, Read Aloud, Accessibility (40)

- [x] Tab stops: shown, set on the ruler and in the Tabs bar, with leaders (41)
- [ ] Tabs, the rest: `w:ptab`, a selection that covers a leader hides it, Decimal with a comma as
  the separator, dialog for the default stop distance (41)

## Real Word documents (28), worst first

- [x] Typing in paragraphs with bookmarks, comments or note references
- [x] Show strikethrough, superscript, subscript, small caps, spacing, shading and underline styles (29)
- [x] Show paragraph borders and shading (29)
- [x] Buttons for strikethrough, superscript and subscript, borders and shading (37)
- [ ] Other line styles, widths and colours for borders; check Word's Shading button by hand (37)
- [ ] Border styles other than a single line; hidden text
- [x] Edit around fields (a table of contents, a date) (30)
- [x] Insert and update fields; shade them as Word does (50)
- [x] Next-page section breaks: show them and edit the paragraph that holds one (31)
- [x] Insert section breaks (44)
- [x] Each section's own paper, orientation and margins (45)
- [x] Each section's own headers and footers, first page and numbering (47)
- [ ] Section headers (47): Previous and Next buttons, the "Section 2" and "Same as Previous" tags on the
  page, setting the page number format and start
- [x] Fit tables to the page when it changes (46)
- [ ] Fitting tables (46): keep the longest word of a column unbroken; check indented tables against Word
- [ ] Per-section pages (45): footnotes, page-relative
  floating objects and paragraph shading in sections unlike the last; top and bottom margins of a
  continuous section
- [x] Edit the paragraph a floating picture or text box hangs from; show them (32)
- [x] Resize, move and delete pictures, inline and floating (42)
- [ ] Insert floating objects and change wrapping; edit a text box's text
- [ ] Floating objects: wrap earlier paragraphs and table cells, tight wrap by outline, widow control,
  other shapes, text box fill and line, objects in headers and footers
- [x] Show footnote numbers and notes, and comments (33)
- [x] Insert, edit and delete comments; replies and resolved comments (38)
- [x] Insert, edit and delete footnotes and endnotes (39)
- [ ] Notes: type in place at the foot of the page, keep formatting when editing, Note options,
  Previous Footnote and endnote navigation (39)
- [ ] Comments: dates, formatted text and paragraphs when editing, one card for a thread, comments in
  headers and footers (38)
- [ ] Notes: number formats and restarts, splitting a long footnote over pages, footnotes in table cells
  or beside floating objects, spelling of a word with a note number inside it
- [x] Show tracked changes and equations and edit around them; Enter in content controls; the check box in PDF (34)
- [ ] Changes: a colour for each author; show moved text and formatting changes (34, 40)
- [ ] Typeset, insert and edit equations
- [ ] Content controls inside a line; tick a check box; tables inside a control
- [x] Try sample documents, one of 36 pages (35)
- [x] Apply table styles: borders, shading, bold first row and column, banding (36)
- [ ] Table styles: choose and change a table's style; region paragraph settings, `w:cnfStyle`,
  `w:tblPrEx`; the top line of a row that starts a page (36)
- [ ] Word count differs from Word's by two on the mixed sample (35)
- [ ] Try long documents written by people

## To try by hand

These have automated tests or were built, but were not confirmed in a real window.

A round on 2027-01-01 confirmed: find and replace (Next, Previous, Match case, Whole words, Replace,
Replace All, Undo, Ctrl+F and Ctrl+H); the right, first-line and hanging ruler markers; zoom buttons and
slider; Page Up and Down; landscape and Undo; typing in a footer and leaving it with Escape; a date in a
header; typing in a table of contents; Shift+Tab, table row and column removal; Ctrl+A, B, E, M, Z. It
found and fixed: Escape did not close menus; dragging below the view did not scroll; field shading hid
the dots in a table of contents. Not driven, because they open a system dialog, a browser or change the
Windows dictionary: Save As, PDF export, Picture, web links, Add to Dictionary.

- [ ] Track changes (40): paste and replace while tracking, deleting across table cells, a document
  with another person's changes
- [ ] Notes and comments (33): footnotes at the foot of a page by eye in the window, typing beside a note
  number and inside commented text, Cut and Paste, clicking a card at other zoom levels
- [ ] Floating objects (32): Enter, Backspace and deleting beside one by eye, a picture on page 2, the
  exported PDF, a text box while a header is edited
- [ ] Section breaks (31): Delete before a break, Enter beside one, even, odd and continuous breaks by eye,
  the exported PDF
- [ ] Fields (30): Backspace beside one
- [ ] Spell check (27): Add to Dictionary, View > Spelling, a long document while typing, in a header
- [ ] Page layout (26): the header and footer boxes, saving with Save As, a landscape PDF
- [ ] Links (25): the address in the status bar while the pointer is over a link, Ctrl+click opening a web
  address in the browser, Remove Link, the Insert tab's Link button
- [ ] Highlighting (25): in the exported PDF, and in a header or footer
- [ ] Headers and footers (24): a footer by double-click, odd and even pages, a header taller than the margin,
  the nav pane while editing, saving with Save As, the exported PDF by eye
- [ ] Rulers (22): hiding the rulers
- [ ] Zoom (22): Ctrl+wheel, sideways scroll bar, View tab buttons
- [ ] Ribbon (21): size list, File tab buttons
- [ ] Mouse (21): touchpad scrolling
- [ ] Editing (15 to 19): the other keyboard shortcuts, the Picture button
- [ ] Files (13, 15 to 18): saving over a formatted Word file, opening a Word file with lists or tables
- [ ] Pages (14): A5 pages
- [ ] PDF (20): open in other readers, copy text out of it
- [ ] Check whether clicking an empty part of the toolbar still takes the keyboard from the page (17)

## Gaps compared with Word

### Top of the window (58)

- [ ] Save, Undo and Redo have a row of their own. Word has them in its title bar, which would need
  RedInk to draw its own title bar

### Tables: selecting and moving (57)

- [ ] Try by hand: the grid's preview, the handle appearing under the pointer, dragging with the mouse,
  Alt+Shift+Up and Down, the click places beside cells, rows and columns
- [ ] Floating tables (text wrapping around, `w:tblpPr`), dragging rows or cell text, resizing the whole
  table from its lower right corner
- [ ] Delete Cells dialog, Distribute Rows and Columns, AutoFit to contents
- [ ] Copying a block of cells and pasting it as cells

### Spacing (55)

- [x] Font and Paragraph dialogs, also from the right-click menu, with "Exactly" and "At least" (56)
- [ ] Dialogs (56): preview, Font's Advanced tab, hidden text, underline colour, outline level
- [ ] Check in Word what "Add Space After Paragraph" adds (RedInk: 8 pt)

### Window and right-click menu (54)

- [ ] Try by hand: drag each edge and corner, and drag on a second screen with other scaling
- [ ] Dragging an edge to the top of the screen no longer stretches the window to full height
  (double-clicking the edge still does)
- [ ] Right-click menu: list numbering (restart, set value), table
  properties; arrow keys in the menu; no menu in a header's boxes or the search box

### Find and replace (23)

- [ ] Enter in the search box does nothing (Word goes to the next match); Blood's text field has no
  submit event
- [ ] Wildcards, sounds-like, word forms, prefix and suffix, ignore punctuation and spaces
- [ ] Search by formatting, Find in selection, Go To
- [ ] Find a match that runs from one table cell into another

### Headers, footers and page numbers (24)

- [ ] Setting the page number format and starting number (they are read and shown, 47)
- [ ] A different body start for first, even and other pages
- [ ] Pictures and tables in headers; content controls, frames and other fields (date, file name)
- [ ] Undo that reaches back into a header

### Colour, highlight and hyperlinks (25)

- [ ] Theme colours and "More colors"
- [ ] Screen tips, picking a bookmark in the Link bar, making bookmarks
- [ ] Adding links in headers and footers; recognising `HYPERLINK` fields
- [ ] Clickable links in the PDF

### Page layout (26)

- [ ] Columns (51): unequal widths, balancing at continuous breaks, Left and Right presets, spacing
  settings, tables and floating objects in columns, footnotes under their column
- [ ] Mirrored margins and setting the gutter; margins in centimetres
- [ ] Dragging margins on the rulers

### Spell check (27)

- [ ] The document's own language (`w:lang`) and `w:noProof`
- [ ] F7 to walk through the errors; AutoCorrect; grammar

### Window and view (21, 22)

- [ ] Toolbar (52): More Colors and gradient, theme colours saved as theme colours, Stop Highlighting,
  the rest of the border list, one Breaks list with its own icons
- [ ] Views other than Print Layout; pages side by side at small zooms
- [x] Ribbon that shrinks in a narrow window (56)
- [ ] Ribbon (56): with one folded group open, another takes two clicks; "Header & Footer" is cut
  short; try it while dragging the window's edge
- [ ] Tooltips beside the pointer
- [ ] Ruler: tab stops, dragging margins, a side ruler that can be used
- [ ] Navigation pane: collapsing headings, dragging headings, thumbnails with pictures and tables
- [ ] Faster editing of very long documents (all of it is laid out again on each keystroke)

### Text and paragraphs (15 to 17)

- [ ] Character-based indents, right-to-left text, distributed alignment
- [ ] Lists: more bullet and number schemes, restart and continue, picture bullets, list styles

### Fonts and PDF (20)

- [ ] Smaller PDFs: embed only the letters used
- [ ] Borrow missing characters from another font, ligatures, every installed font

### Tables and pictures (18, 19)

- [ ] Resize columns to their contents; row height, shading, cell margins and alignment
- [x] Merge and split cells; add and remove columns in merged tables (43)
- [ ] Tables (43): split into rows, drag the left edge, resize pointer over borders, clip exact-height rows,
  tables inside tables
- [ ] Crop, rotate and change the wrapping of pictures; nudge with the arrow keys; GIF, BMP and EMF (42)

### Clipboard and safety (11, 19)

- [x] Keep formatting when copying to or from another program (53)
- [ ] Clipboard (53): pictures in pasted or copied HTML; Rich Text for programs that give no HTML;
  the paste options button beside a paste; a table copied and pasted within RedInk becomes lines;
  borders, column widths and paragraph spacing of pasted text are not kept
- [ ] Try by hand (53): copies from a browser, Outlook and Excel, Cut, Ctrl+Shift+V
- [ ] Recovery copy that keeps the undo history (up to 5 seconds of typing can be lost in a crash)
