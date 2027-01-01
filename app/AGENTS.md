This is a Blood package (`package.blood` + `.blood` files).
Run `blood guide` for syntax/laws, `blood guide std` for typed stdlib signatures, and `blood guide list` for all topics.
Run `blood check` and `blood test` after edits (both auto-sync disk).

All files are in one namespace, `redink`; the folders only group them (they enforce nothing).
A test file sits beside the code it tests.

- `model/` what a document is, and reading it from XML: formats, styles, lists, tables, sections.
- `docx/` the file: reading (`read_body`, `docx`), writing (`write`), its parts (`package_parts`).
- `edit/` changes to a document: the editor, undo, find, tables, tracked changes, comments.
- `layout/` from text to lines and pages. `document.blood` is the one pipeline the screen, the
  PDF and the table of contents all use.
- `pdf/` export.
- `ui/` the ribbon, menus, bars, panes, and drawing and input of the pages.
- `program/` the window: its state, messages, commands and files.

Speed: `blood bench -k bench_ --save NAME`, then `--compare NAME` after a change (`bench.blood`).
