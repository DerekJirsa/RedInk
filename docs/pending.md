# RedInk: pending things

Last updated 2027-01-01. Tick or delete an item when it is done, and add new ones as they come up.
Background and measurements are in [word-analysis.md](word-analysis.md) (section numbers in brackets).

## To revisit

- [ ] **Replace controls** (23): they stay in the navigation pane for now. Decide later whether to move to a
  separate dialog like Word's.

## Modules to build

- [x] Headers, footers and page numbers (24)
- [x] Text colour, highlight and hyperlinks (25)
- [x] Page layout: margins, paper size, orientation (26)
- [x] Spell check (27)
- [ ] Footnotes
- [ ] Comments
- [ ] Track changes (last, since it affects every kind of edit)

## Real Word documents (28), worst first

- [x] Typing in paragraphs with bookmarks, comments or note references
- [x] Show strikethrough, superscript, subscript, small caps, spacing, shading and underline styles (29)
- [x] Show paragraph borders and shading (29)
- [x] Buttons for strikethrough, superscript and subscript, borders and shading (37)
- [ ] Other line styles, widths and colours for borders; check Word's Shading button by hand (37)
- [ ] Border styles other than a single line; hidden text
- [x] Edit around fields (a table of contents, a date) (30)
- [ ] Insert and update fields; shade them as Word does
- [x] Next-page section breaks: show them and edit the paragraph that holds one (31)
- [ ] Insert section breaks; each section's own paper, margins and headers
- [x] Edit the paragraph a floating picture or text box hangs from; show them (32)
- [ ] Move, resize, insert and delete floating objects; edit a text box's text
- [ ] Floating objects: wrap earlier paragraphs and table cells, tight wrap by outline, widow control,
  other shapes, text box fill and line, objects in headers and footers
- [x] Show footnote numbers and notes, and comments (33)
- [ ] Insert, edit and delete notes and comments; replies and resolved comments
- [ ] Notes: number formats and restarts, splitting a long footnote over pages, footnotes in table cells
  or beside floating objects, spelling of a word with a note number inside it
- [x] Show tracked changes and equations and edit around them; Enter in content controls; the check box in PDF (34)
- [ ] Accept and reject changes; a colour for each author; moved text and formatting changes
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

- [ ] Notes and comments (33): footnotes at the foot of a page by eye in the window, typing beside a note
  number and inside commented text, Cut and Paste, comments at other zoom levels
- [ ] Floating objects (32): Enter, Backspace and deleting beside one by eye, a picture on page 2, the
  exported PDF, a text box while a header is edited
- [ ] Section breaks (31): Delete before a break, Enter beside one, even, odd and continuous breaks by eye,
  the exported PDF
- [ ] Fields (30): Backspace beside one, typing in a table of contents, a date in a header
- [ ] Spell check (27): Add to Dictionary, View > Spelling, a long document while typing, in a header
- [ ] Page layout (26): Undo, the header and footer boxes, saving with Save As, a landscape PDF
- [ ] Links (25): the address in the status bar while the pointer is over a link, Ctrl+click opening a web
  address in the browser, Remove Link, the Insert tab's Link button
- [ ] Highlighting (25): in the exported PDF, and in a header or footer
- [ ] Headers and footers (24): a footer by double-click, odd and even pages, a header taller than the margin,
  the nav pane while editing, saving with Save As, the exported PDF by eye
- [ ] Find and replace (23): replacing one match, Previous, Match case, Whole words, the shortcuts
- [ ] Rulers (22): right, first-line and hanging markers, hiding the rulers
- [ ] Zoom (22): slider and its buttons, Ctrl+wheel, sideways scroll bar, View tab buttons
- [ ] Ribbon (21): size list, File tab buttons, narrow windows
- [ ] Mouse (21): selecting by dragging past the edge, touchpad scrolling
- [ ] Editing (15 to 19): keyboard shortcuts, Shift+Tab, table row and column removal, the Picture button
- [ ] Files (13, 15 to 18): saving over a formatted Word file, opening a Word file with lists or tables
- [ ] Pages (14): Page Up and Down, A5 and landscape pages
- [ ] PDF (20): open in other readers, copy text out of it
- [ ] Check whether clicking an empty part of the toolbar still takes the keyboard from the page (17)

## Gaps compared with Word

### Find and replace (23)

- [ ] Wildcards, sounds-like, word forms, prefix and suffix, ignore punctuation and spaces
- [ ] Search by formatting, Find in selection, Go To
- [ ] Find a match that runs from one table cell into another

### Headers, footers and page numbers (24)

- [ ] Page number format and starting number
- [ ] A different body start for first, even and other pages
- [ ] Pictures and tables in headers; content controls, frames and other fields (date, file name)
- [ ] Headers of earlier sections; Undo that reaches back into a header

### Colour, highlight and hyperlinks (25)

- [ ] Theme colours and "More colors"
- [ ] Screen tips, picking a bookmark in the Link bar, making bookmarks
- [ ] Adding links in headers and footers; recognising `HYPERLINK` fields
- [ ] Clickable links in the PDF

### Page layout (26)

- [ ] Page settings per section, section breaks and columns
- [ ] Mirrored margins and setting the gutter; margins in centimetres
- [ ] Dragging margins on the rulers

### Spell check (27)

- [ ] The document's own language (`w:lang`) and `w:noProof`
- [ ] F7 to walk through the errors; AutoCorrect; grammar

### Window and view (21, 22)

- [ ] Views other than Print Layout; pages side by side at small zooms
- [ ] Ribbon that shrinks in a narrow window; tooltips beside the pointer
- [ ] Ruler: tab stops, dragging margins, a side ruler that can be used
- [ ] Navigation pane: collapsing headings, dragging headings, thumbnails with pictures and tables
- [ ] Faster editing of very long documents (all of it is laid out again on each keystroke)

### Text and paragraphs (15 to 17)

- [ ] Tab stops set in the file, character-based indents, right-to-left text, distributed alignment
- [ ] Columns, page settings of earlier sections
- [ ] Lists: more bullet and number schemes, restart and continue, picture bullets, list styles

### Fonts and PDF (20)

- [ ] Smaller PDFs: embed only the letters used
- [ ] Borrow missing characters from another font, ligatures, every installed font

### Tables and pictures (18, 19)

- [ ] Resize columns to their contents; row height, shading, cell margins and alignment
- [ ] Merge and split cells; add and remove columns in merged tables; tables inside tables
- [ ] Resize, crop and wrap text around pictures; GIF, BMP and EMF

### Clipboard and safety (11, 19)

- [ ] Keep formatting when copying to or from another program
- [ ] Recovery copy that keeps the undo history (up to 5 seconds of typing can be lost in a crash)
