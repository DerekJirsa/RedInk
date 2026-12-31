# How Microsoft Word handles .docx, and a plan for RedInk

Learning project, not commercial. Analysed 2026-12-31 on the locally installed Word 16.0.20729.20116 (64-bit).

**Method:** REA (PE imports/exports, Ghidra 12.2 on `WINWORD.EXE`), string search of the DLLs, and a controlled
experiment driving Word through COM automation with test files only (`evidence/`).

**Ground rule for RedInk:** build from the public standard (ECMA-376), not from Word's code.
Microsoft's licence generally restricts reverse engineering, with exceptions that depend on local law.

## 1. Proven (seen in the files or in the experiment)

### Program structure
- `WINWORD.EXE` (1.4 MB) is a launcher. It loads `wwlib.dll` (or `wwlibt.dll`) and calls its export `FMain`
  (Ghidra pseudocode of the function at `0x140002e24`).
- `WWLIB.DLL` (66 MB) has five exports and imports from 69 DLLs, including the shared Office libraries
  (`MSO.dll`, `mso*win32client.dll`, `oart.dll`), `msls70.dll`, `mspts70.dll` and `DWrite.dll`.
- `WWLIB.DLL` contains WordprocessingML namespace strings and `[Content_Types].xml`.
  `MSO.DLL` contains `[Content_Types].xml`, `_rels/` and `/_rels/.rels`.

### Open
- Word opened a hand-made package of three parts (`[Content_Types].xml`, `_rels/.rels`, `word/document.xml`)
  plus one extra unreferenced part. It reported compatibility mode 12.
- Opening creates an owner file `~$<name>.docx` beside the document.
- `Wordcnv.dll` was not newly loaded when opening the .docx.

### Edit
- After appending text and saving, the text was a second `<w:r>` run in the same paragraph.
- Word added `w:rsid*`, `w14:paraId` and `w14:textId` attributes, and a `<w:sectPr>` (page size and margins).

### Save (existing file)
Observed file operations, identical in two runs:
1. create and write `~WRD0000.tmp`
2. rename `minimal.docx` to `~WRL0001.tmp`
3. rename `~WRD0000.tmp` to `minimal.docx`
4. delete `~WRL0001.tmp`

The three-part file came back with styles, settings, theme, font table and document properties added
(12,027 bytes). **The unreferenced part was gone.**

### Save As
A new one-line document had 11 parts: `[Content_Types].xml`, `_rels/.rels`, `word/document.xml`,
`word/_rels/document.xml.rels`, `word/theme/theme1.xml`, `word/settings.xml`, `word/styles.xml`,
`word/webSettings.xml`, `word/fontTable.xml`, `docProps/core.xml`, `docProps/app.xml`.

### Export to PDF
- Produced a `%PDF-1.7` file (79,207 bytes for one line).
- Export loaded `EXP_PDF.DLL` (single export: `HrGetDocExDocument2`), plus Windows print and XPS
  components (`opcservices.dll`, `xpsservices.dll`, `prntvpt.dll`, `FontSub.dll`, `WINSPOOL.DRV` and others).

## 2. Inferred (likely, not proven)
- The .docx reader and writer live in `WWLIB.DLL`, with package (ZIP, relationships) handling shared through `MSO.DLL`.
- The save sequence exists so that a crash never leaves a half-written document.
- Word loads a document into its own in-memory model and writes a fresh package on save
  (suggested by the dropped part and added parts), instead of patching the original XML.
- PDF export: `WWLIB` lays out the pages and `EXP_PDF.DLL` writes them.
- `Wordcnv.dll` and `PDFREFLOW.EXE` serve other formats (older files; opening PDFs).
- `msls70.dll` / `mspts70.dll` do line and page layout.

## 3. Still hidden
- The in-memory document model, undo, and the layout and pagination algorithms.
- The functions that actually parse and write XML. `WWLIB.DLL` was not decompiled.
- Which code reads the ZIP, and how errors and damaged files are repaired.
- AutoRecover, AutoSave and co-authoring internals (only setting and log names were seen).
- Whether saving with Ctrl+S in the window behaves exactly like the automated save.
- Unexplained: with Word hidden, the step after an in-place save (Save As in one run, PDF export in another)
  hung twice. Both worked on a new document with Word visible.

## 4. Background from official sources
- [Structure of a WordprocessingML document](https://learn.microsoft.com/en-us/office/open-xml/word/structure-of-a-wordprocessingml-document) (page read)
- [ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/): Part 1 markup, Part 2 packaging
- [MS-OI29500](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/1fd4a662-8623-49c0-82f0-18fa91b413b8): where Office differs from the standard
- [Save or convert to PDF or XPS](https://support.microsoft.com/en-us/office/collab-files/save-or-convert-to-pdf-or-xps-in-office-desktop-apps)
- [Save, back up, and recover a file](https://support.microsoft.com/en-us/office/collab-files/save-back-up-and-recover-a-file-in-microsoft-office)

Except for the first, these were seen as search results only; fetching support pages was blocked.

## 5. Proposed small version: RedInk v0.1

One offline Windows program. **No servers, accounts or cloud services.**

In scope: open .docx, edit plain paragraphs, save, export to PDF.
Out of scope: formatting toolbar, tables, images, headers, lists, page view, spell check, co-authoring.

| Need | Source | State |
|---|---|---|
| ZIP read/write | `pkg/zip` | exists |
| XML scan/write | `pkg/xml` | exists |
| Window and multi-line editor | `pkg/ui` (`v.editor`), plain text | exists, **experimental on Windows** |
| Open/Save dialogs | `pkg/ui/desktop` | exists |
| PDF writing from text | `pkg/pdf` only parses, splits and merges | **we write it** |

```
file.docx -> zip -> document.xml -> Document model -> editor
editor -> Document model -> document.xml + untouched parts -> zip -> temp file -> rename
Document model -> PDF writer -> file.pdf
```

### Modules (build and check one at a time)

| # | Module | Done when |
|---|---|---|
| 0 | **Spike:** window with a text editor and an Open dialog | it builds and runs on this PC |
| 1 | **Read:** .docx to paragraphs | tests pass on a minimal file and a real Word file |
| 2 | **Write:** paragraphs to .docx | Word opens our output; unchanged parts are byte-identical |
| 3 | **Edit:** connect the editor, Open, Save, Save As | type, save, reopen in RedInk and in Word |
| 4 | **Export:** simple PDF (A4/Letter, one font, wrapping, page breaks) | PDF opens and shows the text |

Design rules:
- **Keep what we don't understand.** Copy all other parts unchanged, and keep the XML of untouched paragraphs.
- **Never damage the original.** Write to a temporary file, then rename. If a document has content we cannot
  preserve (tables, images, fields), open it read-only or require Save As.
- **Own limits, stated.** An edited paragraph may lose mixed formatting in v0.1. PDF starts with a built-in font,
  so only Western European characters (WinAnsi) export correctly.

Not yet verified: that `pkg/ui` builds on this machine, and which `std` call replaces a file atomically on Windows.

## 6. Module 0 result (2026-12-31): done, with one limit

Verified on this PC: `app/redink.exe` opens a window, accepts typing, and its Open button shows the Windows
dialog; cancelling updates the status line. Choosing a file is covered only by a test with a fake dialog.

- **Multi-line editing is not available in Blood 0.0.28.** `v.editor` there does not take typed input; it was
  added after the release. The newer `ui` package needs a newer `std` and does not build with 0.0.28.
  Module 0 therefore uses a single-line field.
- **`ui.desktop` 0.0.28 does not compile on Windows** (`__asm__` with MSVC). `app/package.blood` pins that one
  package to the upstream fix (#13413).
- A console window also appears beside the app window.

Build and test (from `app/`): `blood test`, then `blood build redink.main -o redink.exe`.

## 7. Module 1 result (2026-12-31): done

`app/docx.blood` reads a .docx into paragraphs; `app/main.blood` shows them read-only. 7 tests pass, including
one on a file saved by Word (`app/testdata/word-sample.docx`). Checked in the running app: accented text,
tabs, long-paragraph wrapping.

- Read: paragraphs, run text, tabs, line breaks, non-breaking hyphens.
- Flagged as `has_other_content` (module 2 must not rewrite them away): tables, pictures, objects, fields,
  tracked changes, content controls, hyperlinks, text boxes, footnote and endnote references.
- Not read: formatting, list numbers, headers, footers, footnote text, text box text.
- The flag covers only that list; other elements (comments, bookmarks, formulas, symbols) are not flagged yet.

## 8. Module 2 result (2026-12-31): done (library only, not yet in the window)

`app/write.blood`: `new_docx` builds a three-part file; `save_docx` changes paragraphs in an existing one.
13 tests pass. Word 16.0 opened both kinds of output (and refused a deliberately broken control file).

- Unchanged paragraphs and all other parts keep their content byte for byte (the ZIP itself is rebuilt).
- A changed paragraph keeps its paragraph formatting and the **first run's** character formatting;
  mixed formatting inside it is lost.
- Refused (`DocxError.Unsupported`): changing or removing a paragraph with anything beyond runs, text, tabs and
  plain line breaks (links, comments, bookmarks, fields, page breaks, section breaks, non-breaking hyphens...);
  adding or removing paragraphs inside tables.
- When the paragraph count changes, everything between the first and last difference is treated as replaced.

## 9. Module 4 result (2026-12-31): done

`app/export.blood` writes the PDF itself; the window has an **Export PDF...** button. 18 tests pass, one of them
reading the output with Blood's `pdf` package. Rendered pages were checked for wrapping, margins and page breaks.

- US Letter, 1-inch margins, 11 pt Helvetica, half-inch tab stops.
- Only Windows-1252 characters; others appear as `?` and the status line counts them.
- Not exported: formatting, tables as tables, pictures, headers, footers, list numbers. Page breaks in the
  document become ordinary line breaks. The document's own page size is not read.
- The export name is forced to end in `.pdf`, so it cannot overwrite a `.docx`.

Module 3 was later built without waiting for that release; see section 10.

## 10. Module 3 result: the editor (2026-12-31)

### What Word's files show about its editor (static evidence only)

Observed in the import table and strings of `WWLIB.DLL`:

| Evidence | What it suggests (inference) |
|---|---|
| 109 imports from `msls70.dll` (`LsCreateLineByRunsLegacy`, `LsQueryLineCpPpoint`, `LsCreateDisplayLine`, ...) | Line Services breaks lines, and maps a point to a character position and back |
| 94 imports from `mspts70.dll` (`PTLS7::Fs*`) | A separate page and table layout service arranges lines into pages |
| 14 imports from `USP10.dll` (`ScriptItemizeOpenType`, `ScriptShapeOpenType`, `ScriptBreak`) | Text is split by script and shaped before it is measured |
| 12 imports from `RICHED20.dll`, 1 from `DWrite.dll` (`DWriteCreateFactory`) | Rich Edit and DirectWrite are used for some text; where is not known |
| Strings for undo records, the caret (`Word_MainCaretClass`), line-break options, AutoCorrect | Word keeps its own undo records and caret, not those of a standard text control |

Still hidden: the in-memory document structure, how undo records are grouped, when lines are
laid out again, and how these libraries are called in sequence. A planned experiment on Word's
editing behaviour through automation was not run, because a Word process that may not be ours
was already open.

### What RedInk does, following the same split

| Word (inferred role) | RedInk |
|---|---|
| Line Services | `app/layout.blood`: wrapping, point to position |
| Undo records | `app/editor.blood`: snapshots, a run of typing is one step |
| Own caret and selection | `app/editor_view.blood`: draws them, reads mouse and keys |
| Save through temporary file and rename | `std.sys.Fs.write`, which does the same, plus a one-time `.redink-backup` copy |

Works: typing, Enter, Shift+Enter, Tab, Backspace and Delete (with Ctrl for words), arrows,
Home, End, Page Up and Down, Shift to select, mouse click and drag, double and triple click,
wheel, undo and redo, New, Open, Save, Save As, Ctrl+N/O/S, PDF export.

Tested: 29 automated tests. In the real window, by posted messages and screenshots: typing with
é and €, Enter, Backspace, Up, Home, wrapping, drag selection, wheel, Save As, typing after
Save, and Ctrl+A/Z/Y/S (checked against the saved XML). Not tried in the real window: double
and triple click, Delete, Shift+arrows, Page Up/Down, Ctrl+N/O, input methods, long documents.

One unexplained result: once, the screen showed the last two characters of a line missing
("after savin"). That run's text was not saved, and four repeats saved and showed it correctly.

Not there yet: copy and paste (Blood 0.0.28 gives an app run with `ui.run` no handle for the
text clipboard), bold/italic/fonts, pages, warning when the window is closed with unsaved
changes. A paragraph with mixed formatting can be typed in, but cannot be saved over its own
file; Save As writes a text-only copy. Word was not used to check this build's saved files
(module 2 checked the same writing code).

## 11. Safety and clipboard result (2026-12-31)

This replaces the "not there yet" items in section 10 about copy and paste and closing the window.

Word evidence (strings in `WWLIB.DLL`, static only): names such as `AutorecoveryInterval`,
`fAutoRecoverySave` and `CritrCanRunAutoRecoverySaveIdle : Skip b/c ...`. Inferred: Word saves
recovery copies on an interval, when idle, and skips while some activities are running. The file
format and the exact rules were not examined.

| Feature | RedInk |
|---|---|
| Cut, Copy, Paste | Buttons, Ctrl+X/C/V, Ctrl+Insert, Shift+Insert, Shift+Delete. Plain text only |
| Unsaved changes | New, Open and closing the window ask: Save, Don't save, Cancel |
| Recovery | A copy of unsaved work, at most about 5 seconds old, in `%LOCALAPPDATA%\RedInk\recovery`; restored at the next start |
| Several windows | Each holds a lock on its own slot (8 slots) |

`app/window.blood` replaces `ui.run` with a copy of its loop, because `ui.run` offers no close
handler and no window handle for the clipboard. This ties RedInk to `ui.app.Runner` in 0.0.28.

Tested: 35 automated tests. In the real window: Ctrl+A/C/X/V, pasting outside text with é, € and
a tab, the Copy and Paste buttons, the close question with Cancel and Don't save, a forced stop
followed by recovery, and a second window. Not tried there: the Cut button, Save from the
question bar, New and Open from the question bar, the Insert and Delete shortcuts, and a Windows
shutdown.

Found by the real-window test and fixed: "Don't save" at closing removed the recovery copy and
then wrote it again, so discarded text would have returned.

Limits: up to 5 seconds of typing can be lost in a crash; a recovery copy holds the text and the
opened file, not the undo history; pasted formatting is dropped.

## 12. Name and icon (2026-12-31)

The app is named **RedInk**.
Program: `app/redink.exe`, built with `app/build.ps1`, which adds the icon after compiling.
Icon: a low-poly page with a red drop, drawn by `tools/make_icon.py` into `app/assets/`.
Recovery copies are in `%LOCALAPPDATA%\RedInk\recovery`; backups end in `.redink-backup`.

## 13. Formatting: bold, italic, underline (2026-12-31)

### What Word does

Static (`WWLIB.DLL` strings, `evidence/scan_format.js`): names such as `sprmCHighlight`, `sprmCSymbol`,
`sprmCRsidText` and `FKP`, which are terms of the binary .doc format ([MS-DOC]), and the run-property
names `rPr`, `bCs`, `iCs`, `rFonts`, `rStyle`, `vertAlign`. Inferred: Word keeps character formatting
as property changes over ranges of text. The in-memory structure was not examined.

Behaviour (`evidence/experiment_format.ps1`, Word driven on test text):

| Action | Result |
|---|---|
| Bold, italic, single underline | `<w:b/>`, `<w:i/>`, `<w:u w:val="single"/>`, text split into runs |
| Toggle bold on a partly bold range | first all bold, then none |
| Type just after a bold word | bold |
| Type just before a bold word | plain (follows the character to the left) |
| Toggle with nothing selected | applies to the next typing |
| Enter | formatting carries over, also stored on the paragraph mark (`w:pPr/w:rPr`) |

Not observed: typing at the start of a paragraph, replacing a selection that starts in bold, and toggling
with the caret inside a word. For the first two RedInk takes the format of the character to the right and
of the first selected one; for the third it applies to typing only.

`SaveAs2` hung again (cause unknown); the XML was read through `Range.WordOpenXML` instead.

### What RedInk does

- `app/format.blood`: one format number per byte plus one for the paragraph's end mark. A format keeps the
  original `w:rPr`, so fonts, sizes and colours that RedInk does not show survive saving. Only the `w:b`,
  `w:i` or `w:u` that changed is rewritten, in the order the standard requires.
- This replaces the limit in sections 8 and 10: mixed formatting in an edited paragraph is kept.
- Buttons B, I, U and Ctrl+B/I/U. Brackets on a button show what is on at the caret.
- Page and PDF use Arial and Helvetica, which have the same widths.

Tested: 46 automated tests. In the real window: typing with Ctrl+B/I/U, wrapping, the U button on a
selection, recovery after a forced stop; Word read the resulting file with the expected formatting.
Not tried there: the B and I buttons, saving over a formatted Word file.

Limits: bold or italic that comes from a style (for example a heading) is not shown. Copy and paste is
plain text. Fonts, sizes and colours are kept but not shown.
