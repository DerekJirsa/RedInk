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
Icon: a red fountain pen writing on a cream tile, cut from `app/assets/logo-source.png` by `tools/make_icon.py`.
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

## 14. Pages (2026-12-31)

### What Word does

Static (`WWLIB.DLL`, `evidence/scan_pages.js`): `PTLS7::Fs*` page-break-record functions, `Repaginate`,
`fDocWidowControl`, `sprmPFWidowControl`, `sprmPFPageBreakBefore`, `sprmPFKeep`, `sprmPFKeepFollow`, and the
XML names `pgSz`, `pgMar`, `widowControl`, `keepNext`, `keepLines`, `pageBreakBefore`,
`lastRenderedPageBreak`. Inferred: the page layout service of section 10 builds pages from records of where
each one broke.

Behaviour (`evidence/experiment_pages.ps1`):

| Case | Result |
|---|---|
| Ctrl+Enter inside a paragraph (`InsertBreak`) | three paragraphs; `<w:br w:type="page"/>` alone in the middle one |
| New document | widow control on, keep with next off, Letter with 1-inch margins |
| A4, 11 pt Arial, single spacing | 55 lines per page (about 1.15 times the size per line) |
| Widow control on | one line of a paragraph is never left at the bottom or top of a page |

### What RedInk does

- `app/layout.blood` breaks lines and pages for both the screen and the PDF: the document's page size and
  margins (from the last `w:sectPr`), Word's line height, widow control, half-inch tab stops.
- Manual page breaks are read, shown, added with Ctrl+Enter, saved and exported.
- The window shows separate sheets and "Page x of y" for the caret.
- New files now state Arial 11 pt, single spacing, widow control and the page, so Word lays them out alike.

Tested: 52 automated tests. A generated A4 file (91 paragraphs, 4 pages, bold, tabs, a manual break) had the
same number of lines and the same pages for every paragraph in Word and in RedInk's layout; the PDF showed
the same four pages. In the real window: two page boundaries, scrolling, Ctrl+Enter.

Not tried in the real window: clicking on a later page, Page Up and Down, A5 or landscape pages.

Limits:
- Only 11 pt, single spacing is laid out. A document with other sizes, spacing or heading styles will break
  differently from Word.
- Ignored: keep with next, keep lines together, page break before, headers, footers, columns, and the page
  settings of earlier sections.
- Scrolling moves a line at a time. A page wider than the window is cut off.

## 15. Font sizes and paragraph styles (2026-12-31)

### What Word does

Static (`WWLIB.DLL`, `evidence/scan_styles.js`): `sprmPIstd` (a paragraph's style), `sprmCIstd` (a run's),
`sprmCHps` (size), `sprmCHpsInc` and `sprmCHpsInc1`, `sprmPDyaLine`/`Before`/`After`, the commands
`GrowFont`, `ShrinkFont`, `GrowFontOnePoint`, `ShrinkFontOnePoint`, `NormalStyle`, `ApplyHeading1` to `3`,
and the XML names `pStyle`, `rStyle`, `styleId`, `basedOn`, `docDefaults`, `pPrDefault`, `rPrDefault`,
`outlineLvl`, `contextualSpacing`, `latentStyles`.

Behaviour (`evidence/experiment_styles.ps1`):

| Case | Result |
|---|---|
| Heading 1, 2, 3 | 20, 16, 14 pt, not bold, colour 2F5496, keep with next; next style Normal |
| Title | 28 pt, next style Normal |
| Enter at the end of a heading | the new paragraph is Normal |
| Enter inside a heading, or at its start | both paragraphs keep the heading |
| Backspace joining a Normal paragraph to a heading | the first paragraph's style wins |
| Size on a selection | `<w:sz w:val="40"/>`, in half-points |
| Grow from 8 pt | 9 10 11 12 14 16 18 20 22 24 26 28 36 48 72 80 |
| Arial line height | about 1.15 times the size |
| "After" 10 pt followed by "before" 20 pt | 20 pt between them, not 30 |

### What RedInk does

- `app/styles.blood` reads `styles.xml`: defaults, `basedOn` chains, size, bold, italic, underline, colour,
  spacing, keep with next, page break before, widow control. A file's own styles are used when it has them.
- Styles offered: Normal, Heading 1 to 3, Title (buttons; Ctrl+Alt+1 to 3, Ctrl+Shift+N). They are found by
  name, so a translated Word file works. A style the file lacks is added to its `styles.xml` on saving.
- Sizes: the A- and A+ buttons follow Word's list (above 80 pt the steps are RedInk's own); Ctrl+[ and
  Ctrl+] go by one point.
- Lines take the height of their largest text and share one baseline, on the screen and in the PDF.
- RedInk's Normal stays Arial 11 pt, single spacing, no space after. It is not Word's current Normal.

Tested: 61 automated tests. A generated A4 file (90 paragraphs, 6 pages, Title, three heading levels, mixed
sizes) had the same number of lines and the same pages for every paragraph in Word and in RedInk's layout,
and line positions within 0.61 pt. Word opened the file in compatibility mode 12; a mode 15 file was not
compared. Word also opened a file it had saved after RedInk gave a paragraph Heading 2. In the real window:
style buttons, size buttons while typing, mixed sizes on one line.

Not tried in the real window: the keyboard shortcuts, resizing a selection, saving or opening a file.

Limits:
- Everything is drawn in Arial, so a document in another font breaks differently from Word.
- Not laid out: indents, alignment, lists and numbering, contextual spacing, character spacing, style
  settings from tables, themes (theme colours use the value stored beside them), headers and footers.
- New documents made from an opened file (the fallback when saving in place is not possible) keep bold,
  italic, underline, size and RedInk's own styles only.
- Sections 13 and 14 list limits on sizes and styles that this section replaces.

## 16. Alignment and indents (2026-12-31)

### What Word does

Static (`WWLIB.DLL`, `evidence/scan_indents.js`): `sprmPJc`, `sprmPDxaLeft`, `sprmPDxaRight`, `sprmPDxaLeft1`,
the commands `LeftPara`, `CenterPara`, `RightPara`, `JustifyPara`, `Indent`, `UnIndent`, `HangingIndent`,
`UnHang`, `ResetPara`, and the XML names `jc`, `ind`, `firstLine`, `hanging`.

Behaviour (`evidence/experiment_indents.ps1`, positions read from a selected point in print layout):

| Case | Result |
|---|---|
| Center, right | trailing spaces take no part and hang past the margin |
| Justify | spaces stretch on every line but the last, including a line ending in a manual break |
| Indents | counted from the margin; may be negative; written as `w:ind` in twentieths of a point |
| Tab | stops counted from the margin; before a hanging indent, a tab goes straight to the indent |
| Indent, Outdent | to the next or previous multiple of half an inch, not below zero |
| Hanging indent, one step | left +0.5", first line -0.5" |
| Enter | alignment and indents carry to the new paragraph |

Not determined: what Backspace and Tab at the start of a paragraph do in Word's window (the automation
`TypeBackspace` did not change an indent). RedInk joins paragraphs and inserts a tab, as before.

### What RedInk does

- `app/layout.blood` gives each line its start, its alignment shift and the extra width of its spaces;
  the screen, clicking and the PDF all use these.
- `app/paragraph.blood`: Left, Center, Right, Justify and Indent -/+ buttons. Ctrl+L/E/R/J, Ctrl+M and
  Ctrl+Shift+M, Ctrl+T and Ctrl+Shift+T, Ctrl+Q. Choosing an alignment a paragraph already has gives left
  (chosen for RedInk, not measured in Word).

Tested: 69 automated tests. In a generated A4 file (80 paragraphs, 5 pages; all four alignments, indents,
hanging indents, tabs, headings, manual breaks) four characters per paragraph were compared: 317 of 320 were
within 1.5 pt of Word. The other three are one paragraph where a word fits RedInk's line with 0.06 pt to
spare and Word wraps it. In the real window: the buttons, clicking in a justified line, Enter.

Not tried in the real window: the keyboard shortcuts, saving.

Limits: distributed alignment is shown as justified; character-based indents, tab stops set in the file,
right-to-left text and first-line indent buttons are not handled.

## 17. Lists (2026-12-31)

### What Word does

Static (`WWLIB.DLL`, `evidence/scan_indents.js`): `sprmPIlvl` and `sprmPIlfo` (a paragraph's level and list),
the commands `FormatBulletDefault`, `FormatNumberDefault`, `ListIndent`, `ListOutdent`, and the XML names
`numPr`, `numId`, `ilvl`, `abstractNum`, `lvlText`, `numFmt`, `lvlJc`, `suff`, `isLgl`, `startOverride`.

Behaviour (`evidence/experiment_lists.ps1`, `evidence/experiment_list_templates.ps1`):

| Case | Result |
|---|---|
| A list item | `w:pStyle` ListParagraph and `w:numPr`; the number is not stored |
| Definitions | `numbering.xml`: `w:abstractNum` (levels), then `w:num` naming one |
| Level 1 | indent 0.5", marker hanging 0.25" |
| Numbering again after an ordinary paragraph | a new list, starting at 1 |
| Multilevel template | `%1.%2.` in `lvlText` gives 1.1. |
| First-level bullet (Symbol font) | the line is about 1.225 times the size, not 1.15 |

Not measured: Enter, Tab and Backspace pressed in Word's window. Posted key presses did not reach Word
reliably, and `TypeParagraph` and `TypeBackspace` do not apply the keyboard rules. RedInk follows Word's
familiar behaviour: Enter on an empty item goes up a level, then leaves the list; Tab and Shift+Tab at the
start of an item change the level; Backspace there removes the marker.

### What RedInk does

- `app/lists.blood` reads and writes the numbering part, counts items and places markers.
- Bullets and Numbering buttons (Ctrl+Shift+L for bullets). Indent -/+ change the level of list items.
- Opened files keep their own list definitions. Saving adds only the lists RedInk made, and the part itself
  if the file had none.
- Contextual spacing is applied, so list items from Word files sit together.

Tested: 77 automated tests. In a generated A4 file (90 paragraphs, 3 pages, five lists, three levels) all 90
markers matched Word's and all 270 measured character positions were within 1.5 pt. In the real window: both
buttons, levels with Tab, Enter on empty items, wrapping, Backspace.

Not tried in the real window: Shift+Tab, Ctrl+Shift+L, saving, opening a Word file with lists. Seen there:
clicking an empty part of the toolbar takes the keyboard away until the page is clicked.

Limits: one bullet set and one numbering scheme to choose from; no restart or continue command; picture
bullets and list styles (`numStyleLink`) are not shown; number formats other than 1, a, A, i, I show as 1.

## 18. Tables (2026-12-31)

### What Word does

Static (`WWLIB.DLL`, `evidence/scan_tables.js`): the table settings `sprmTDefTable`, `sprmTTableBorders`,
`sprmTTableWidth`, `sprmTCellPadding`, `sprmTFCantSplit`, `sprmTTableHeader` and the insert, delete, merge
and split ones; the commands `TableInsertTable`, `NextCell`, `PrevCell`, `TableInsertRowBelow`,
`TableInsertRowAbove`, `TableInsertColumnRight`.

Behaviour (`evidence/experiment_tables.ps1`):

| Case | Result |
|---|---|
| Insert a 3 x 3 table | style Table Grid, three equal columns across the text width |
| Cell padding | 5.4 pt left and right, none above and below |
| Borders | single, 0.5 pt; each row sits one border below the one above |
| Paragraphs in cells | no space after, single spacing (from the table style) |
| In the file | `w:tbl` holds `tblPr`, `tblGrid` of `gridCol` widths, then `tr` / `tc` / `tcPr` / `p` |
| Tab in the last cell | adds a row |
| A tall row at the page end | continues on the next page, line by line |
| Widow control | holds inside a cell too: four lines with room for three split 2 and 2 |
| A word wider than its cell | the columns are resized to fit it |

### What RedInk does

- `app/tables.blood` reads, writes and edits tables. A paragraph records which cell it is in.
- Table button (3 x 3), and Row +/- and Column +/- while the caret is in a table. Tab and Shift+Tab move
  between cells. Enter stays in the cell; Backspace and Delete stop at its edges.
- Borders are drawn in the window and in the exported PDF. Rows split over pages with widow control.
- Opened files keep their table, row and cell settings. A new file is written for compatibility mode 15, so
  that Word lays it out as measured.

Tested: 87 automated tests. In a generated A4 file (136 paragraphs, 4 pages, six tables) all 272 measured
character positions were within 1.5 pt of Word's. In the real window: inserting, typing, Tab between cells
and past the last one, wrapping with the row growing, Row +, Column +, borders.

Not tried in the real window: Row -, Column -, Shift+Tab, saving, opening a Word file with tables.

Limits:

- Columns are not resized to fit their contents.
- Row height, table indent and alignment, cell margins, vertical alignment in a cell and shading are not
  shown.
- A repeated header row and "do not split a row" are not applied.
- A table inside a table is not laid out as a table.
- Columns cannot be added to or removed from a table with merged cells.
- Cells cannot be merged or split.

## 19. Pictures (2026-12-31)

### What Word does

Static (`WWLIB.DLL`, `evidence/scan_tables.js`): the XML names `drawing`, `inline`, `anchor`, `extent`,
`docPr`, `graphicData`, `pic`, `blipFill`, `xfrm`, `imagedata`; the commands `InsertPicture`,
`FormatPicture`, `PictureReset`.

Behaviour (`evidence/experiment_images.ps1`):

| Case | Result |
|---|---|
| Size on insert | pixels divided by the file's resolution (200 x 100 px at 96 dpi is 150 x 75 pt) |
| Larger than the text area | scaled down to fit, proportions kept |
| Alone on a line | the line is as tall as the picture |
| Text beside it | the picture stands on the baseline; the text's descent is added below |
| Smaller than a line of text, alone | stands at the bottom of the line |
| 1.5 or double spacing | adds the extra part of the font's line height, not a multiple of the picture |
| Wider than a table cell | the table's columns are resized |
| In the file | `w:drawing` / `wp:inline` with `wp:extent`, an `a:blip` naming a relationship to `media/` |

### What RedInk does

- `app/pictures.blood` holds pictures. Each is one character of the text, so the caret, deletion and undo
  work on it like any other.
- A "Picture..." button inserts a PNG or JPEG. Pictures are drawn in the window and in the exported PDF.
- Inline pictures in opened files are shown, and their XML is kept as it was. Floating pictures, shapes and
  charts are still reported as content RedInk cannot show.

Tested: 96 automated tests. In a generated A4 file (35 paragraphs, 3 pages, pictures alone, beside text,
centred and in table cells) all 70 measured positions were within 1.5 pt of Word's. A file made by Word,
edited and saved by RedInk with a second picture, reopened in Word with both at the right size. In the real
window: pictures alone, beside text and in cells, and pictures cut off by the window's edge.

Not tried in the real window: the "Picture..." button and its dialog, clicking beside a picture.

Limits:

- Cut, Copy and Paste carried text only when this was built. Within one window they now keep formatting,
  paragraph settings and pictures; text copied to or from another program is still plain.
- No resizing, cropping or wrapping text around a picture.
- A picture wider than its cell is shrunk on screen instead of widening the table.
- Other image kinds (GIF, BMP, EMF) cannot be inserted.

## 20. Fonts (2026-12-31)

Static scan: `docs/evidence/scan_fonts.js`. Word experiments: `docs/evidence/experiment_fonts.ps1`.

### What Word does

| Behaviour | Observed |
|---|---|
| New document | Calibri 12 pt through the theme (`asciiTheme="minorHAnsi"`), headings Calibri Light, kerning from 1 pt, standard contextual ligatures, 8 pt after, line spacing 278/240 |
| Single line height | (Windows ascent + Windows descent + external leading) / units per em |
| A font that sets `USE_TYPO_METRICS` | its typographic ascender, descender and line gap instead (Aptos: 1.221 x size, not 1.285) |
| Two fonts on a line | tallest ascent plus deepest descent |
| Multiple spacing | the single line height times the factor |
| Width | the font's advances, plus pair kerning when the run asks for it |
| Kerning with ligatures on | Segoe UI Italic and Bold Italic are not kerned: their `GPOS` table lists no kerning, though they have a `kern` table. With ligatures off they are |
| Bold Calibri Light | the Light face emboldened, at the same widths |
| A font that is not installed | laid out like Cambria |
| Office fonts such as Aptos | downloaded per face, when first needed; until then another face stands in |
| In the file | `w:rFonts`, naming a font (`w:ascii`) or a theme font (`w:asciiTheme`), and `w:kern` |

### What RedInk does

- `app/fonts.blood` reads TrueType files: from the Windows font folder for a fixed list of families, and from
  Word's cloud font folder for the others.
- A run's font comes from its paragraph style, then its character style, then itself; theme names are read
  from the document's theme.
- The window draws with the same files. PDF export embeds them (`app/pdf_fonts.blood`), with the glyph to
  character map that copy and search need.
- A "Font:" button offers ten fonts, for the selection or for what is typed next. Saving to a new file keeps
  fonts that are named; theme fonts are not carried into it.

Tested: 104 automated tests. In a file made by Word (70 paragraphs, 6 pages, ten fonts, mixed sizes and
styles) all 140 measured positions were within 1.5 pt of Word's. Word opened a new file and an edited file
written by RedInk and reported the chosen fonts. The exported PDF was rendered by Windows and looked right.
In the real window: the document's fonts, the font list, typing in a chosen font, and changing the font of
the whole document.

Not tried: opening the exported PDF in other readers, and copying text out of it.

Limits:

- The PDF holds each whole font file, not only the glyphs used, so it can be large (12 MB for the ten-font test file).
- A family missing a bold or italic file is drawn with its regular one; bold Calibri Light does not look bold.
- A character the font lacks is not borrowed from another font.
- Ligatures are not formed. Segoe UI Italic is never kerned, although Word kerns it in a document with
  ligatures off.
- Only the listed Windows families and Word's downloaded fonts are found, not every installed font.

## 21. The window: ribbon and page view (2026-12-31)

Word inspection: `docs/evidence/inspect_ui.ps1` (accessibility tree and screenshots, 1300 x 900 window at
96 dpi, dark Office theme).

### What Word does

| Part | Observed |
|---|---|
| Tab row | 30 px; File, Home, Insert, Design, Layout, References, Mailings, Review, View, Help; Table tabs appear in tables |
| Ribbon (Home) | 93 px; named groups in order Clipboard, Font, Paragraph, Styles, Editing, separated by lines |
| Buttons | small ones 22 x 23 px in two rows; Paste is large; font box 111 px, size box 43 px |
| Styles | a gallery of tiles, each drawn in its style, with the name under it |
| Status bar | 22 px; page N of M, word count, language; view buttons and zoom at the right |
| Page number shown | the page being looked at, not the one holding the caret |
| Page | 816 x 1056 px for Letter at 100%, centred, 1 px border, about 14 px of canvas between pages |
| Dark theme | the page is dark with light text; View > Switch Modes makes it white |
| Scrolling | by pixels; pages and lines can be partly in view; a scroll bar at the right |

### What RedInk does

- `app/chrome.blood` draws the tabs (File, Home, Insert, View, and Table Layout in a table), the ribbon
  groups, the font and size lists and the status bar. The icons are RedInk's own drawings.
- `app/editor_view.blood` scrolls by pixels, glides to the new position, clips partly visible lines, and has
  a scroll bar that can be dragged.
- The pages are laid out again only when the text changes, not on every frame.
- "Switch Modes" turns the page dark. It starts white, matching the exported PDF.

Tested: 106 automated tests. In the real window: wheel scrolling both ways, the gap between pages, dragging
the scroll bar to the end, clicking and typing on page 2 while scrolled, the font list, both page colours,
the Insert tab and the Table Layout tab. Scrolling a six-page document cost about 5 ms of processor time a
frame and none when idle.

Not tried in the real window: the size list, the File tab's buttons, selecting by dragging past the edge,
touchpad scrolling, and narrow windows.

Limits:

- No views other than Print Layout. Zoom, rulers and the navigation pane came later (section 22).
- The ribbon does not shrink or fold in a narrow window.
- Tooltips are shown in the status bar, not beside the pointer.
- Editing a very long document lays all of it out again on each keystroke.

## 22. Zoom, rulers and the navigation pane (2026-12-31)

Word inspection: `docs/evidence/inspect_view.ps1` (Word automation and screenshots, dark theme, inches).

### What Word does

| Part | Observed |
|---|---|
| Zoom range | 10% to 500%; 9 and 501 are refused |
| Fits, in a 1300 x 900 window | whole page 63%, page width 104%, text width 134% |
| Zoom control | status bar: minus, slider with a mark in the middle for 100%, plus, percentage |
| Top ruler | above the pages, as wide as the page and scaled with it; margins shaded; inches counted from the left margin, with ticks between |
| Markers | first line (triangle at the top), hanging (triangle below) with the left indent box under it, right indent |
| Side ruler | left of the pages; inches from the top margin; margins shaded |
| Navigation pane | at the left, about 350 px; title and close, search box, tabs Headings, Pages, Results |
| Headings | a tree indented by level, the one holding the caret highlighted |

### What RedInk does

- Zoom: 10% to 500% from the status bar (buttons, slider, list), the View tab and Ctrl+wheel. Text is drawn at
  its zoomed size, not stretched, and lines break the same at every zoom. A page wider than the view scrolls
  sideways (bar, Shift+wheel).
- Rulers (`app/ruler.blood`): dragging a marker shows a guide line and applies on release, snapped to an
  eighth of an inch. The first-line marker moves the first line, the hanging marker the other lines, the box
  both, the right marker the right indent. They follow the caret into table cells.
- Navigation pane (`app/nav.blood`): headings 1 to 3, a small sheet per page, and search results (Ctrl+F).
  Search ignores the case of A to Z and lists at most 200 places.

Tested: 113 automated tests. In the real window: the rulers at 100%, opening the pane, jumping to a heading,
the Pages tab, searching and picking a result, the zoom list at 50%, 75%, 200% and Whole Page, dragging the
left indent box, and the window maximised.

Not confirmed in the real window: dragging the right marker (the one full attempt was disturbed by other
use of the window; the event handling has a test), the first-line and hanging markers, the zoom slider and
its buttons, Ctrl+wheel, the sideways scroll bar, the View tab's buttons, Ctrl+F and hiding the rulers.

Limits:

- The heading tree does not collapse, and headings cannot be moved by dragging.
- No tab stops on the ruler, no dragging of margins, and the side ruler only shows.
- At small zooms pages stay in one column; Word puts them side by side.
- The page thumbnails show the start of each page as small text, without pictures or tables.

## 23. Find and replace (2026-12-31)

Static (`docs/evidence/scan_find.js`, strings in `WWLIB.DLL`): the option names `MatchCase`, `MatchWholeWord`,
`MatchWildcards`, `MatchPrefix`, `MatchSuffix`, `IgnorePunct`, `IgnoreSpace`, `Wrap`, `Forward`. REA's import
list of `WWLIB.DLL` and the strings show `CompareStringEx` and `CompareStringOrdinal`; that Find uses either
is not established. The function that searches was not decompiled.

Experiments: `docs/evidence/experiment_find.ps1` (hidden Word 16.0, throwaway documents).

### What Word does

| Question | Observed |
|---|---|
| Case | ignored unless Match case, also for accented letters; accents are not ignored |
| Whole words | a word ends at anything but a letter or digit, so ink's, ink-well, ink_1 and (ink) count; ignored when the search has a space |
| Quotes | a typed straight quote also finds curly ones; a typed curly quote only itself |
| Space and hyphen | a space finds a no-break space; a hyphen finds a no-break hyphen, not a dash; optional hyphens are skipped |
| Codes | `^t ^p ^l ^m ^^ ^# ^$ ^w` in the search; `^& ^p ^t ^^` in the replacement |
| Overlap | left to right without overlap; replaced text is not searched again |
| Capitals of the replacement | without Match case: found all capitals (a single capital too) gives all capitals; found starting with a capital capitalises the first letter; otherwise as typed |
| Formatting | the replacement takes the formatting of the first character found |
| Paragraph mark replaced away | the joined paragraph takes the settings of the mark that is left, the second one |
| Replace All | one step to undo |
| Replacing with nothing | the spaces around stay |
| Straight quotes in the replacement | become curly when "smart quotes as you type" is on |
| Shortcuts | Ctrl+F navigation pane, Ctrl+H Replace, Ctrl+G and F5 Go To, Shift+F4 repeat, Ctrl+Page Down and Up next and previous |

### What RedInk does

`app/find.blood` follows the table above, except that replacements keep the quotes as typed. The controls are in
the navigation pane's Results tab (Word uses a separate dialog for Replace): Replace with, Match case, Whole
words, Previous, Find Next, Replace, Replace All. The Home tab has Find and Replace buttons; Ctrl+H and
Ctrl+Page Down and Up work. Matches are highlighted in yellow and the current one is the selection. Replace
acts on the selected match, or finds the next one when none is selected (inferred from Word's dialog, not
measured). Going past the end continues at the start without asking.

Tested: 119 automated tests. In the real window: searching, the highlights, Find Next, Replace All over 100
matches and undoing it, and the Replace button on the Home tab. Not tried there: replacing one match, Previous,
Match case, Whole words and the keyboard shortcuts.

Limits:

- No wildcards, sounds-like, word forms, prefix or suffix, or ignoring punctuation and spaces.
- No searching by formatting, and no Find in selection.
- A match that runs from one table cell into another is not found.
- No Go To.


## 24. Headers, footers and page numbers

Sources: `docs/evidence/scan_headers.js` (strings in `WWLIB.DLL`: `headerReference`, `titlePg`,
`evenAndOddHeaders`, `pgNumType`, `fldSimple`, `instrText`, and the section properties `sprmSDyaHdrTop`,
`sprmSFTitlePage`, `sprmSPgnStart`), `docs/evidence/experiment_headers.ps1` (hidden Word, throwaway documents)
and the XML of the files it saved.

### What Word does

| Question | Observed |
|---|---|
| Distances | header 36 pt from the top of the paper, footer 36 pt from the bottom, margins 72 pt |
| Header and Footer styles | based on Normal, single spacing, nothing after, a centre tab at 4680 and a right tab at 9360 twentieths of a point |
| Tall header | the body starts at the larger of the top margin and the header's bottom: 72 pt with one line, 80.25 with three, 123.75 with six |
| Tall footer | it grows upwards, and the body ends above it |
| Parts | one per header or footer (`word/header1.xml`, `footer1.xml`), linked from `w:headerReference` and `w:footerReference` in `w:sectPr`, types `default`, `first`, `even` |
| Different first page | `<w:titlePg/>` in `w:sectPr` |
| Different odd and even | `<w:evenAndOddHeaders/>` in `settings.xml` |
| Numbering | `<w:pgNumType w:fmt="lowerRoman" w:start="5"/>` |
| Page fields | written two ways: runs with `w:fldChar` and `w:instrText`, or a `w:fldSimple` element; `PAGE` and `NUMPAGES` |
| Page number gallery | the automation call `PageNumbers.Add` puts the number in a framed paragraph, and with `FirstPage` true it turns "different first page" off |

### What RedInk does

`app/headers.blood` reads and writes the parts, `app/stories.blood` lays them out and edits them.

- Double-click the top or bottom margin, or use Insert, Header or Footer. The body greys, a rule and the word
  Header or Footer mark the edge, and typing, formatting and Undo work there. Esc, a double-click in the body or
  Close Header and Footer goes back.
- Insert, Page Number: at the top or bottom, centred, alone or as "Page X of Y"; Remove; and, while editing, at
  the caret.
- Different first page and Different odd and even.
- The body moves to make room for a tall header or footer, on screen and in the PDF. The PDF has them too.
- A page field is one character in the text and is written back as a field with `w:fldChar`. A part whose text
  did not change is left byte for byte.

Checked against Word: it opened a file Word had made and RedInk had edited, and a file RedInk made, and showed
the text, the live fields, the Header style and the first-page switch. Tested: 126 automated tests. In the real
window: showing a Word file's header and footer, double-click to edit, Esc, adding "Page X of Y", a new header,
and Different first page.

Limits:

- One height for all pages: the tallest header and footer decide where the body starts, also on pages that show
  a shorter one.
- Only the last section's page numbering and distances are used, and they cannot be changed in the app.
- A header or footer with content RedInk cannot rewrite (content controls, frames, other fields) is shown but
  not edited. Its pictures are left as empty room. Tables and pictures cannot be inserted there.
- Other fields (date, file name) show their last result.
- Undo does not reach back into a header after it has been left (done later, section 69).

## 25. Text colour, highlight and hyperlinks

Method: a string scan of WWLIB.DLL (`docs/evidence/scan_links.js`), a static list of its imports, and a
controlled experiment that set colours, highlights and links in Word and read the XML of the saved files
(`docs/evidence/experiment_links.ps1`).

### What static analysis showed

WWLIB holds the element names for highlight, hyperlink, screen tip, anchor, theme colour and bookmarks, and the
names of the binary properties behind highlighting and colour. Its import table does not show how a link is
followed.

### What Word does

| Question | Observed |
|---|---|
| Highlight | `w:highlight w:val`, one of 16 named colours; a fixed list, not any colour |
| Font colour | `w:color w:val="FF0000"`; back to automatic removes the element |
| Theme colour | `w:color` also carries `w:themeColor` (and `w:themeTint` or `w:themeShade`), with the resolved value |
| Web link | `w:hyperlink r:id` around runs styled `Hyperlink`; the address is an external relationship |
| Link to a bookmark | `w:hyperlink w:anchor` |
| Screen tip | `w:tooltip` on the link |
| Hyperlink style | a character style: colour 0563C1 (theme `hyperlink`), single underline |
| Typing at a link's edge | before and after stay outside the link, inside extends it |
| AutoFormat | links `http://`, `https://`, `ftp://`, `file://`, `www.` and e-mail addresses, not a bare `example.com`; surrounding brackets and trailing punctuation stay outside |

Typing through automation does not run AutoFormat As You Type, so what is linked was measured with AutoFormat.

### What RedInk does

`app/links.blood` holds the links. Each linked byte's format names its link, so editing, copying and Undo carry
links along.

- Font colour and Text highlight colour buttons, each with a palette. The ten font colours offered are Office's
  standard colours, taken from memory and not measured.
- Insert, Link or Ctrl+K: a bar with the address and the text, and Remove Link. The body only.
- An address is linked when Space, Enter or Tab follows it; Undo takes the link off and keeps the text.
- Ctrl+click opens `http`, `https` and `mailto` links, or goes to a bookmark. Other schemes are refused.
- The status bar names the link under the pointer.
- A file's links, screen tips and highlighting are kept when it is saved, and the PDF draws the highlighting.

Differences from Word: Automatic writes `w:color w:val="auto"` instead of removing the element, so that it also
overrides a coloured style. A paragraph with a link, which RedInk used to refuse to rewrite, can now be edited
and removed.

Checked: Word opened a file the app had written and showed the three links with their addresses, blue underlined
link text, both highlights and both colours. In a real window: autolinking, both buttons and palettes, the Link
bar, Ctrl+click on a bookmark link, and the recovery copy bringing all of it back. 136 automated tests pass.

Limits:

- No theme colours or "More colors" in the palette.
- No screen tip box, no list of bookmarks in the Link bar, and bookmarks cannot be made.
- Links in headers and footers are kept but cannot be added.
- Links written as `HYPERLINK` fields are not recognised as links.
- The PDF shows the look of a link but cannot be clicked.

## 26. Paper size, orientation and margins (2027-01-01)

Method: a string scan of WWLIB.DLL (`docs/evidence/scan_layout.js`) and a controlled experiment that changed
page settings in Word and read the XML of the saved files (`docs/evidence/experiment_layout.ps1`).

### What static analysis showed

WWLIB holds the element names `pgSz`, `pgMar`, `orient`, `gutter` and `mirrorMargins`, the binary properties
`sprmSXaPage`, `sprmSDxaLeft` and their siblings, and the names of the Layout tab's three galleries. The
margin preset values were not found.

### What Word does

| Question | Observed |
|---|---|
| A new document | 612 x 792 pt, margins 72 pt, header and footer 36 pt from the edge, no gutter |
| Orientation | `w:pgSz` swaps `w:w` and `w:h` and gains `w:orient="landscape"` |
| Margins on turning | they turn with the paper: new top = old left, right = old top, bottom = old right, left = old bottom; turning back restores them |
| Changing the paper | the orientation and margins stay |
| Limits | a side of at most 1584 pt (22"); margins that leave no room for text are refused |
| Negative top margin | accepted (the header then does not move the body) |
| Table columns, Header style tab stops | unchanged by new margins |
| Mirrored margins | `w:mirrorMargins` in `settings.xml`; the gutter is `w:gutter` |

Paper sizes reported by automation: Letter 612 x 792, Legal 612 x 1008, Executive 522 x 756, A3 842 x 1191,
A4 595 x 842, A5 420 x 595, B4 (JIS) 728.5 x 1032, B5 (JIS) 516 x 729. RedInk uses the standard sizes in
twentieths of a point, such as 11906 x 16838 for A4.

### What RedInk does

- A Layout tab with Margins (Normal, Narrow, Moderate, Wide, Custom Margins), Orientation and Size (ten
  papers). The preset values are Office's published ones, not measured.
- Custom Margins: top, bottom, left, right, header and footer, in inches.
- Undo and Redo cover page settings. Turning the paper turns the margins as measured.
- Saving rewrites only `w:pgSz` and `w:pgMar`, in every section, and only when they were changed.
- Negative margins and the gutter are read, shown and kept. `app/pagesetup.blood` holds the rules.

Checked: in a real window, Narrow, Landscape, A4 and a custom top margin; Word read the same values from the
recovery copy. Word also opened one of its own files after RedInk changed its page. 144 automated tests pass.

Limits:

- The whole document gets one setting; there is no "apply to this section".
- No mirrored margins preset or display, and the gutter cannot be set in the app.
- No columns, breaks or section breaks. The ruler cannot be dragged to set margins.
- Tables keep their widths when the text gets narrower, as in Word, and can then reach past the margin.

## 27. Spell checking (2027-01-01)

Method: a string scan of WWLIB.DLL and msproof7.dll (`docs/evidence/scan_spell.js`) and a controlled experiment
that asked Word what it flags (`docs/evidence/experiment_spell.ps1`).

### What static analysis showed

WWLIB holds the element names `proofErr`, `noProof`, `proofState`, `hideSpellingErrors` and `lang`. The scan
found nothing that shows how Word calls its proofing tools.

### What Word does

| Question | Observed |
|---|---|
| Defaults | check while typing; ignore words in capitals, words with numbers, and web and e-mail addresses |
| Flagged | misspellings, the second of a repeated word, a lone lowercase `i`, `dosn't`, `mixedCASEword`, `helloo,world` |
| Hyphens | of `e-mial` only `mial` is flagged |
| Suggestions for `speling` | spelling, spieling, spilling, spewing, spellings, sperling |
| In the file | a document saved by automation had no `w:proofErr` marks |

### What RedInk does

RedInk does not ship a word list. `app/spell.blood` calls the Windows Spell Checking API (`ISpellChecker`)
through Blood's `@indirect` calls, in the user's language, or US English when Windows has none for it.
Windows agreed with Word on the cases above, except that it lets a lone `i` pass, so RedInk adds that rule.
A paragraph of 75 characters took about 0.2 ms to check, and only paragraphs that changed are checked again.

- A red wave under each flagged word; the word still being typed is not marked.
- Right-click: up to five suggestions, Ignore All, Add to Dictionary; for a repeated word, Delete Repeated Word.
- View, Spelling switches the marks off and on.

Ignore All lasts until the window closes. Add to Dictionary writes to the Windows user dictionary, which other
programs also use. Word keeps its own custom dictionary.

Checked: in a real window the marks matched the list above; a suggestion, Delete Repeated Word and Ignore All
worked. Add to Dictionary was not tried, to leave the dictionary as it was. 149 automated tests pass, one of
them against the real Windows checker.

Limits:

- One language for the whole document; `w:lang` and `w:noProof` in a file are not followed.
- No grammar check, no AutoCorrect, no F7 walk through the errors.
- The marks are not drawn in a header or footer while the body is being edited.

## 28. Opening documents made by Word (2027-01-01)

Method: [make_corpus.ps1](evidence/make_corpus.ps1) has Word make 18 documents, each with one group of
features. RedInk loads each one, exports a PDF, then types and presses Enter at the end of every paragraph and
saves. Word reopens the results and counts pages, paragraphs, tables, pictures, shapes, links, bookmarks,
footnotes, endnotes, comments, revisions, fields, content controls, equations and sections.

All 18 files open. In every edit RedInk accepted, the counts matched the original, no part was lost, and only
`document.xml` changed. A rewritten paragraph loses its `w14:paraId`, `w14:textId` and `rsid` attributes.

### Fixed: paragraphs with bookmarks, comments or note references

RedInk refused to save a change to such a paragraph. Bookmarks are common in Word files (headings listed in a
table of contents, cross-references), so this was the worst case. These markers are now lifted out when the
paragraph is rewritten and put back at the same place in the new text. Word confirms the positions after typing
at both ends of each marked paragraph. A bookmark that starts a paragraph takes in text typed there.

Saving is still refused when the place cannot be told: the marked paragraph is removed, most of its text is
replaced around a marker in the middle, or a note reference shares its run with text.

### Still refused

| Edit | Where |
|---|---|
| The paragraph a floating picture or text box hangs from | floating, textbox |
| Paragraphs with tracked changes | tracked |
| The paragraph that ends a section | sections |
| Enter in a content control | controls |
| A paragraph with an equation | equation |

### Still not shown

- (Character formatting and paragraph borders and shading are shown since section 29.)
- Floating pictures and text box contents; footnote and endnote numbers and their text; comments.
- A next-page section break: Word shows 2 pages, RedInk 1.
- A checkbox content control exports as `?`.
- The PDF uses a Helvetica-like font where Word uses Calibri.

Only these small generated documents were tried, not long documents written by people. The edits were made
through the editor's actions, not by hand in a window.

## 29. Character and paragraph formatting that is shown (2027-01-01)

Method: a string scan of WWLIB.DLL ([scan_formats.js](evidence/scan_formats.js)), and
[measure_formats.ps1](evidence/measure_formats.ps1), which has Word lay out each format and export a PDF.
[pdf_ops.py](evidence/pdf_ops.py) prints where that PDF puts the text and rectangles.

Static: WWLIB holds the element names and names of binary properties for each (`sprmCFStrike`,
`sprmCFDStrike`, `sprmCIss`, `sprmCFSmallCaps`, `sprmCFCaps`, `sprmCDxaSpace`, `sprmCHpsPos`, `sprmCShd`,
`sprmPBrcBetween`, `sprmPShd`). This shows that the formats exist there, not how they are drawn.

Measured with Arial at 20 pt (superscript and subscript also at 11 pt), as parts of the size, from the
baseline:

| Format | What Word does |
|---|---|
| Superscript, subscript | 0.65 of the size; up 0.35, down 0.08; the line keeps its height |
| Small capitals | small letters become capitals at 0.8 of the size |
| Spacing | added after every character |
| Raised or lowered text | moves by that much, and the line grows |
| Strikethrough | top 0.258 above, 0.05 thick |
| Double strikethrough | tops 0.306 and 0.21 above, 0.048 thick |
| Underline | top 0.108 below, 0.072 thick |
| Double, thick | tops 0.054 and 0.144, 0.036 thick; top 0.054, 0.09 thick |
| Dotted, dashed | period 0.144 (dot 0.072); period 0.294 (dash 0.198) |
| Wavy | middle 0.08 below, 0.054 from crest to trough, one wave every 0.12 |
| Character shading | the height of the line |

Paragraphs:

- A border or shading reaches 1.42 pt beyond the text area on each side, plus the border's stated space.
- A border adds its space and width above the first and below the last line.
- Neighbours with the same borders, shading and indents share one box; shading fills the space between them.
- A `between` line sits just above the next paragraph and takes its own width.

RedInk now shows all of these on screen, in headers and footers, and in the PDF. Its PDF export of the
measured documents has the same positions as Word's to within about a point, and the screen was checked by eye
in a real window.
Borders and shading in headers and footers, and clicking and typing in formatted text, were not tried by hand.

Limits:

- Shown only: there are no buttons to apply them. They are kept on save, as before.
- Every border style is drawn as a single line. Shading patterns and table style shading are not shown.
- Capitals are made for Latin letters only. Hidden text is still shown.
- Only Arial was measured; other fonts use the same parts of their size.
- Where superscript text is underlined, the line stays on the normal baseline; this was not measured.

## 30. Editing around fields (2027-01-01)

Method: [experiment_fields.ps1](evidence/experiment_fields.ps1) types and deletes beside a field in Word and
saves several kinds of field. No new static scan was made for this.

| Question | Observed |
|---|---|
| Typing just before or after a field | the text is outside the field |
| Typing inside the result | allowed; the result changes until the field is updated |
| Backspace just after a field | the first press selects the whole field, the second removes it |
| How fields are saved | `w:fldSimple` (DATE, SEQ) or runs with `w:fldChar` begin, separate, end (REF, PAGE, XE, TOC) |
| A table of contents | begins in its first paragraph and ends in a later one, with fields nested inside |

RedInk does not compute or update fields; it shows the saved result. The result's text remembers its field,
like linked text its link, and is written back inside the field's XML. The start and end of a field that runs
over paragraphs are kept in place as bookmarks are (section 28). Typing beside a field and Backspace or Delete
at its edge work as in Word.

Checked: every paragraph of the two Word-made field documents was typed into at both ends, and Word then
listed the same fields with the same codes. Both documents also accept Enter at the end of every paragraph.

Differences and limits:

- Typing at the very start of a table of contents goes inside it; Word puts it before. Updating the table
  removes that text.
- A copy of a whole field is a field; a copy of part of one is plain text.
- Pressing Enter inside a result, or linking part of it, writes two fields with the same code.
- A form field, or a field whose instruction holds another field's result, is still refused.
- Fields are not greyed, and there is no way to insert or update one (page numbers aside).
- Not tried by hand in a window, nor on a date in a header or footer.

## 31. Section breaks (2027-01-01)

Method: a string scan of WWLIB.DLL ([scan_sections.js](evidence/scan_sections.js), then REA's
`inspect_file_strings` on the windows it found) and a controlled experiment in a separate Word
([experiment_sections.ps1](evidence/experiment_sections.ps1)).

### What static analysis showed

WWLIB holds `sectPr`, `nextPage`, `nextColumn`, `continuous`, `evenPage` and `oddPage`, the binary
section property `sprmSBkc` (the break kind), and the name `InsertSectionBreak`. The strings say what can
be stored, not how Word behaves.

### What Word does

| Question | Observed |
|---|---|
| Where a break is stored | `w:sectPr` in the `w:pPr` of the section's last paragraph, often an empty one |
| Where the break's kind is | `w:type` in the `w:sectPr` of the section that **follows**; none means next page |
| Even and odd page | section 2 starts on page 2, or on page 3 with page 2 blank |
| Space before, first line of the new page | only what exceeds the space after of the paragraph before (36 after 8 gives 28) |
| Empty break paragraph, continuous | takes no room |
| Enter in the break paragraph | the break goes with the second half |
| Backspace at the start of the next section | the break stays; the character before it goes, or the break's empty line |
| Delete before the break | the break goes, the following section's settings apply, the first paragraph's format wins |
| Typing over the whole break paragraph | the break stays |
| Selection across the break | the break goes |
| Removing a break | the headers that were showing stay |
| Copying the break paragraph | the break is copied too |

### What RedInk does

- The `w:sectPr` is kept as it was read, on the end mark of its paragraph (`app/sections.blood`), so
  splitting and joining paragraphs move it as in Word. Paragraphs that end a section can now be edited.
- Next-page, even-page and odd-page breaks start a new page, in the window and in the PDF. Continuous
  breaks do not. A column break of a section is treated as next page.
- When a break is removed, its header and footer references move to the section that follows if that one
  has none of its own.
- A page setup change still applies to every section.

Checked: 177 automated tests pass. Word opened 40 edited copies of eight documents (next, continuous,
even, odd, a break inside a paragraph, the corpus document, linked and own headers): typing, Enter, Delete,
Backspace and a margin change. Sections, headers, margins and text came out as above, and RedInk's page
counts equal Word's. In a real window: two pages, typing, and Backspace at the start of section 2.

Differences and limits:

- A copy does not take a section break along, unlike Word.
- Every page is laid out on the last section's paper and shows its headers. Word may differ when sections
  differ; RedInk then says that some content is not shown.
- Breaks cannot be inserted, and no mark shows where one is.
- The blank page before an even or odd page still gets the header and footer.

## 32. Floating pictures and text boxes (2027-01-01)

Method: a string scan of WWLIB.DLL ([scan_floating.js](evidence/scan_floating.js), then REA's
`inspect_file_strings` on the windows it found) and a controlled experiment in a separate Word
([experiment_floating.ps1](evidence/experiment_floating.ps1)).

### What static analysis showed

WWLIB holds the DrawingML names `anchor`, `positionH`, `positionV`, `relativeFrom`, `behindDoc`,
`wrapSquare`, `wrapTight`, `wrapThrough`, `wrapTopAndBottom` and `wrapNone`, and the binary frame
properties such as `sprmPDxaAbs`. The strings say what can be stored, not how Word lays it out.

### What Word does

An object is anchored to one paragraph, in a run inside it (`wp:anchor`).

| Edit on that paragraph | The object |
|---|---|
| Typing at its start | stays |
| Enter at its very start | moves down with the text |
| Enter inside it or at its end | stays with the first part |
| Backspace or Delete joining it to a neighbour | stays on the joined paragraph |
| Deleting only its text, or typing over all of it | stays |
| Deleting the whole paragraph, or a selection across it | is deleted |
| Copying the paragraph | is copied |

Layout, with a 100 x 50 pt picture 10 pt below its paragraph and 9 pt kept free at the sides:

| Wrapping | Text |
|---|---|
| Square, tight | on both sides of the picture |
| Top and bottom | starts below it (paragraph top + 10 + 50) |
| None | takes no notice |
| Square, picture at the left edge | starts at 100 + 9 pt for four lines |
| Square, too wide to leave room | moves below |

A position counted from the paragraph uses the paragraph's top before the text is pushed down.

### What RedInk does

- The anchored run is kept as it was read, on the end mark of its paragraph (`app/floating.blood`), so
  editing the paragraph moves or removes it as in Word. Cut and paste moves it.
- Pictures and text boxes are shown in the window and the PDF, with square, top-and-bottom and no
  wrapping, in front of or behind the text. The text of a box is shown with the document's styles.

Checked: 185 automated tests pass. Word opened copies of nine documents that RedInk had edited and saved
(unchanged, typing, Enter at the start and end, Backspace, deleting the paragraph): the object was on the
paragraph the table above says. In a real window and in the exported PDF: square wrapping and a text box.

Differences and limits:

- A copy does not take the object along, unlike Word.
- Saving writes the anchored run first in its paragraph.
- Only the anchor's paragraph and those after it wrap around an object. Text in table cells does not wrap.
- A paragraph that wraps gets no widow or orphan control. Tight wrapping is treated as square.
- A text box cannot be edited, always has a thin black border and no fill.
- Other shapes are kept in the file and not shown. Objects in headers and footers are not shown.
- Objects cannot be selected, moved, resized or inserted.

## 33. Footnotes, endnotes and comments (2027-01-01)

Method: a string scan of WWLIB.DLL ([scan_notes.js](evidence/scan_notes.js), then REA's
`inspect_file_strings` on the windows it found) and a controlled experiment in a separate Word
([experiment_notes.ps1](evidence/experiment_notes.ps1)).

### What static analysis showed

WWLIB holds `footnoteReference`, `footnoteRef`, `endnoteReference`, `continuationSeparator`,
`footnotePr`, `numFmt`, `numRestart`, `commentRangeStart`, `commentReference`, `annotationRef`,
`paraIdParent`, and command names such as `InsertFootnote` and `NewComment`. The strings say what can be
stored, not how Word lays it out.

### What Word does

| Question | Observed |
|---|---|
| Numbering | footnotes 1, 2, 3 and endnotes i, ii, iii, by place in the text |
| Footnotes | at the foot of the page that refers to them, under a 2 inch line |
| A line whose note does not fit | moves to the next page with the note |
| Endnotes | after the last paragraph, under the same kind of line |
| Typing just after a number | the text is not raised |
| Deleting a number | its note goes and the rest are renumbered |
| Copying a paragraph with a note or comment | the note or comment is copied |
| Typing at either end of commented text | the new text is outside the comment |
| Deleting all the commented text | the comment goes |
| Comments in Print Layout | cards to the right of the page, the text tinted |
| A note or comment left in its part with no reference | the file opens, and it is ignored |

### What RedInk does

- A note's number is a character of the text that keeps the run it was read from (`app/notes.blood`), so
  editing moves, removes and renumbers it. A comment is a property of the text it covers, and its range is
  written from that. Cut and paste moves both.
- Footnotes take room under their lines in the page layout. Notes are shown in the window and the PDF.
- Comments are shown as cards beside the page. The PDF has none, as with Word's default export.
- `footnotes.xml`, `endnotes.xml` and `comments.xml` are not changed when saving.

Checked: 190 automated tests pass. RedInk edited and saved seven Word-made documents (typing, Enter,
deleting, cut and copy with paste, replacing everything); Word opened all the copies with the expected
numbers of notes and comments. In a real window: numbers, endnotes and comment cards. In the PDF: footnotes
at the foot of the page and endnotes.

Differences and limits:

- Notes and comments cannot be inserted or edited.
- A copy does not repeat a note or comment, unlike Word.
- Numbers are always 1, 2, 3 and i, ii, iii; the document's own formats and restarts are ignored.
- A footnote is never split over two pages. Footnotes in table cells, or beside a floating object, are not
  counted when fitting lines, and can overlap the text.
- A reply is a card of its own; resolved comments look like others; cards have no date or connecting line.
- Spell check can underline a word that has a note number inside it.

## 34. Tracked changes, equations and content controls (2027-01-01)

Method: a string scan of WWLIB.DLL ([scan_changes.js](evidence/scan_changes.js), then REA's
`inspect_file_strings` on the windows it found) and a controlled experiment in a separate Word
([experiment_changes.ps1](evidence/experiment_changes.ps1)).

### What static analysis showed

WWLIB holds `ins`, `delText`, `moveFrom`, `rPrChange`, `pPrChange`, `trackRevisions`, `oMath`,
`oMathPara`, the math structures, `sdt`, `sdtContent`, `showingPlcHdr`, `checkbox` and the event name for
entering a content control. The strings say what can be stored, not how Word behaves.

### What Word does

The editing cases were measured with tracking off, on a document that already holds changes.

| Question | Observed |
|---|---|
| Typing inside an insertion | splits it; the new text is not tracked; the second part gets a new id |
| Typing at either end of an insertion | outside it, not tracked |
| Typing inside a deletion | splits it; the new text is not tracked |
| Deleting a character of an insertion or a deletion | it leaves the change |
| Enter inside an insertion | one insertion in each paragraph |
| Display | insertions red and underlined, deletions red and struck through, a bar left of the line |
| An equation on a line of its own | centred |
| Enter in a rich text content control | a new paragraph inside the control |
| Enter in a plain text or check box control | refused |

### What RedInk does

- A change and an equation are properties of the characters they cover (`app/changes.blood`), and are
  written back from that. A change that editing splits gets a second id.
- An equation is shown on one line, as in Word's linear format (`a^2+b^2=c^2`). The caret steps over it,
  Backspace or Delete selects it before removing it, and its XML is written back unchanged.
- A content control is a property of its paragraphs. Enter works in a rich one and does nothing in a plain
  one. Deleting does not cross a control's edge.
- Copy, plain and formatted, leaves deleted text behind, and the word count skips it.
- A check box the PDF's font lacks is drawn with lines.

Checked: 198 automated tests pass. RedInk edited and saved Word-made documents (typing in an insertion,
deleting from a deletion, Enter in an insertion and in controls, copying an equation); Word opened the
copies with the expected changes, equations and controls. In a real window: a tracked change and a centred
equation. In the PDF: a tracked change and a check box.

Differences and limits:

- Edits are not recorded as changes, even in a document with Track Changes on. Changes cannot be accepted
  or rejected.
- All changes are the same red; Word gives each author a colour.
- Moved text, and changes to formatting, keep their paragraph read-only. So does a change around a field.
- Equations are not typeset, and cannot be inserted or edited.
- A content control inside a line keeps its paragraph read-only. A check box cannot be ticked.
- A new table cannot be inserted into a content control, and rows added to a table that is inside one may
  stop the document from saving.
- A header or footer with a change, a control or an equation is shown and not edited.
- Spell check can underline a deleted word.

## 35. Trying whole documents (2027-01-01)

Method: the documents in `app/testdata` (an empty one, a 36-page one with 18 pictures, a resume, a mix of
headings, lists, a table and a picture, and the earlier sample) were opened in Word and in RedInk. RedInk
typed, pressed Enter and pressed Backspace in every paragraph and saved; Word opened the copies.

| Checked | Result |
|---|---|
| Saving after an edit in any paragraph | never refused |
| Word opening the saved copies | all open |
| Page count | same as Word in all five |
| Line and page breaks in the pages compared | same as Word |
| A body with no paragraph | RedInk read none and could not save it. Word reads one empty paragraph; fixed |
| List bullets and numbers in the PDF | missing or garbled when the text is not in Helvetica; fixed |
| A styled table (Light Grid Accent 1) | plain black lines: the style's borders, shading and bold are not applied |
| Word count | 154 against Word's 156 on the mixed document; not looked into |

In a real window the 36-page document opens, scrolls and takes typing without delay.

These are sample files with few features. They say little about fields, notes, headers or floating objects.

## 36. Table styles (2027-01-01)

Static scan: `evidence/scan_tables_style.js` finds the element names (`tblStylePr`, `tblLook`, `cnfStyle`,
the region names) in WWLIB.DLL. The behaviour comes from two experiments, `evidence/experiment_table_styles.ps1`
(a style with a different colour for every region, built by `evidence/table_style_cases.py`) and
`evidence/experiment_cell_rows.ps1` (row positions and text colour on shading).

| Question | What Word does |
|---|---|
| Which shading a cell gets | corner, else first or last row, else first or last column, else column band, else row band, else the whole table's |
| What the cell states itself | its shading, borders and text formatting beat the style |
| Which regions apply | those `w:tblLook` switches on; bands count after the first row or column and skip first and last |
| Text formatting of regions | merges: a bold white first row and an italic first column give bold white italic in the corner |
| Where two cells' lines meet | the heavier line (double over single), then the wider |
| Documents of Word 2013 or older | the table hangs 5.4 pt into the margin, so the text lines up with the margin |
| Row height | each row adds the drawn thickness of the line above it (a double line counts three widths); no line adds nothing |
| Space after a cell's last paragraph | part of the row |
| Automatic text on dark shading | white: on 404040 and C00000, not on FF0000, 4D4D4D or 2F5496 |

RedInk follows these in the window, in headers and footers and in the PDF. The dark limit it uses is a
luminance of 70 out of 255, between the fills Word turned white and those it did not.

Compared with Word's PDF of the same files, the first page of the region document matches and so does the
styled table of the sample. Known differences:

- A row that starts a new page repeats the line it shares with the row before; Word draws the table's top line.
- The paragraph settings of a region (`w:pPr` inside `w:tblStylePr`) are not applied; the style's own are.
- `w:cnfStyle` and `w:tblPrEx` are not read: a cell's region comes from its place.
- A table's style cannot be chosen or changed in RedInk; it is kept on saving.

## 37. Buttons for strikethrough, scripts, borders and shading (2027-01-01)

Static: `evidence/scan_buttons.js` finds the command names (`Strikethrough`, `Subscript`, `Superscript`,
`BorderBottom`, `ShadingColorPicker`...) and binary property names (`sprmCFStrike`, `sprmCIss`, `sprmCBrc`,
`sprmPBrcTop`, `sprmPShd`...) in WWLIB.DLL (REA evidence
`ev_21a96511f366c339f27d804fc1a9266c4fabdf4e59b99d188389ecc7ee0b209a`, the border command names).

Experiment: `evidence/experiment_buttons.ps1` presses Word's own buttons and reads back the XML. Further
cases were run with variants of it.

| Question | What Word does |
|---|---|
| A selection only partly formatted | all of it gets the format; pressed again, all of it loses it |
| Superscript and subscript | `w:vertAlign`; one replaces the other |
| Strikethrough on double strikethrough | `w:strike` replaces `w:dstrike` |
| Caret inside a word | the whole word is formatted, also by Bold |
| Border button, selection inside a paragraph without its end | a box around the text (`w:bdr`), whichever side was asked for |
| Border button, caret, paragraph end selected, or several paragraphs | `w:pBdr` on each paragraph |
| A second side | added to those there; a side that all have is taken away |
| All, Outside | All is Outside and the line between; on one paragraph a second All changes nothing |
| Lines written | single, half a point; 1 pt from the text above and below, 4 pt at the sides |
| Shortcuts in this build | Ctrl+Shift+= superscript, Ctrl+Shift+- subscript; Ctrl+= is zoom |

Not measured: what the Shading button does with a chosen colour (it does nothing in an automated Word with
none chosen, and the object model shades the text even when the paragraph end is selected). RedInk gives
shading the same scope as borders, which is inferred.

RedInk now has the seven buttons, draws the box around text on screen and in the PDF, and keeps borders and
shading in a new document (they were dropped on first save). A document saved with them opens in Word with
the formats in place.

Limits: one line style, width and colour; no double strikethrough button; the shading colours are a fixed
set; a box that wraps is drawn once on each line. The keyboard shortcuts were not tried in a real window.

## 38. Inserting, editing, replying to, resolving and deleting comments (2027-01-01)

Static evidence is that of section 33. Experiment: `evidence/experiment_comments.ps1` adds, answers,
resolves and deletes comments through Word's object model and reads back the saved XML.

| Question | What Word does |
|---|---|
| Nothing selected | the comment covers the word the caret touches; past a word's end or between spaces, the one before; in an empty document, nothing |
| Parts | `comments`, `commentsExtended`, `commentsIds`, `commentsExtensible`, `people` |
| In the text | `w:commentRangeStart` and `End`, then a run with `w:commentReference` |
| A reply | shares the parent's range; `w15:paraIdParent` names the parent |
| Which paragraph names a comment | its last one (`w15:paraId`) |
| Resolved | `w15:done="1"` on every comment of the thread |
| Deleting the first of a thread | the object model refuses unless told to take the replies too |
| Shortcut | Ctrl+Alt+M |

RedInk has a Review tab with New Comment, Delete, Edit, Reply and Resolve, a bar to type in, and Ctrl+Alt+M.
Clicking a card selects the commented text and outlines the card; the buttons act on that comment, or on the
one at the caret. Replies are listed under their comment. All of it can be undone, which is why an edited or
resolved comment is written as a new copy with a new number.

Word opened files that RedInk wrote (a new document, an edited Word document, and one saved from the
window) without asking to repair them, and listed the expected comments, replies and resolved state.

Limits: a comment is plain text, so editing one drops its formatting and paragraph breaks; new comments
have no date and no `commentsIds` or `commentsExtensible` entry; entries there for deleted comments are
left behind only in `commentsExtensible`; Resolve and Delete ask no question; no Previous, Next or Show
Comments; no comments in headers or footers.

## 39. Inserting and editing footnotes and endnotes (2027-01-01)

Static: [scan_footnotes.js](evidence/scan_footnotes.js), then REA's `inspect_file_strings` on the command
table it found (evidence `ev_85ad212ef03619079d7123b48c7808fc2f9464537e5745086fc00e8e74a17ed5`). WWLIB names
the commands `InsertFootnoteNow`, `InsertEndnoteNow`, `InsertFootnote` (the dialog), `NoteOptions` and
`GoToNextFootnote` and its relatives, and the section properties `sprmSNFtn`, `sprmSNfcFtnRef` and
`sprmSRncFtn` (first number, number format, restart). Names say what exists, not what it does.

Experiment: [experiment_footnote_edit.ps1](evidence/experiment_footnote_edit.ps1). A hidden Word refused
to run `InsertFootnoteNow`, so notes were inserted through the object model.

| Question | What Word does |
|---|---|
| Parts | `footnotes.xml` and `endnotes.xml`, each with a separator (id -1) and a continuation separator (id 0) |
| In the text | a run in the `FootnoteReference` style, which is superscript, with `w:footnoteReference` |
| The note | a `FootnoteText` paragraph (10 pt, single, no space after): its number, a space, the words |
| A range that is not empty | the number goes after it (object model) |
| Deleting a number | its note is removed from the part |
| Deleting a note's words | the note stays |
| Shortcuts | Alt+Ctrl+F footnote, Alt+Ctrl+D endnote |

RedInk has a References tab with Insert Footnote, Insert Endnote, Edit Note and Next Footnote, and the two
shortcuts. A note is typed into a bar above the page, not at the foot of the page as in Word; clicking a
note opens the bar on it. A note is deleted by deleting its number. Saving adds the parts and styles where
they are missing and removes notes whose number is gone. All of it can be undone.

This also mended a fault in section 38's work: after a comment was deleted, saved and brought back by Undo,
the next save did not write its text again. Whatever the text uses and the part lacks is now written.

Word opened files RedInk wrote (a new document, Word documents with and without notes, and one saved from
the window) and listed the expected notes, raised numbers and `Footnote Text` style.

Limits: a note is plain text, so editing one drops its formatting and paragraph breaks; no Note options
(formats, first number, restart, custom marks, converting); no Previous Footnote or endnote navigation;
notes in the body only.

## 40. Track Changes and the rest of the Review tab (2027-01-01)

Command names read from `WWLIB.DLL` ([scan_review.js](evidence/scan_review.js)):
`PreviousChangeOrComment`, `NextChangeOrComment`, `AcceptChangesSelected`, `AcceptAllChangesInDoc`,
`RejectChangesSelected`, `RejectAllChangesInDoc`, `ToolsRevisionMarksToggle`, `ToolsWordCount`. Names
say what exists, not what it does.

Experiment: [experiment_tracking.ps1](evidence/experiment_tracking.ps1).

| Edit with tracking on | What Word writes |
|---|---|
| Typing | `w:ins` around the run; typing on adjacent to it joins the same one |
| Deleting | `w:del` around the run, its text as `w:delText` |
| Deleting your own insertion | nothing is left |
| Typing over a selection | the deletion, then the insertion after it |
| Enter | `w:ins` in the run properties of the first paragraph's mark |
| Deleting a paragraph mark | `w:del` in that mark's run properties; accepting joins, rejecting restores |
| Bold | `w:rPrChange` |
| Shortcut | Ctrl+Shift+E switches tracking |

RedInk records typing, deleting, Enter, paste, replace, pictures, page breaks and new notes, and writes
`w:trackRevisions` in `settings.xml`. Accept and Reject act on the change at the caret or in the selection
and go to the next; there are also Accept All, Reject All, Previous and Next. The rest of the Review tab
has Spelling (goes to the next mistake), Word Count, Previous, Next and Show Comments.

Word opened a tracked document RedInk wrote, both as a new file and saved over an existing one. It listed
the revisions with their author, and its Accept All and Reject All gave the same paragraphs as RedInk's.
A file saved from the window, with typed text and a comment, was read the same way.

Not recorded: formatting, paragraph settings, table rows and columns, anything in headers and footers.
Deleting inside another person's insertion marks the text as deleted only. All authors share one colour.
Word Count was not compared with Word's own window.

## 41. Tab stops (2027-01-01)

Names in `WWLIB.DLL` ([scan_tabs.js](evidence/scan_tabs.js)): `sprmPChgTabs`, `sprmPChgTabsPapx`,
`FormatTabs`, `DefaultTabStop`, `ptab`. Experiments: [experiment_tabs.ps1](evidence/experiment_tabs.ps1)
and [experiment_tabs2.ps1](evidence/experiment_tabs2.ps1).

| Question | What Word does |
|---|---|
| In the file | `w:tabs` of `w:tab` with `val` (left, center, right, decimal, bar, clear), `pos` in twips, `leader` |
| Counted from | the margin or the cell's edge, not the indent |
| Default stops | every `w:defaultTabStop` (half an inch); none before a custom stop |
| Hanging indent | works as a stop beside the custom ones |
| Decimal | aligns at the first period, or after the first number, whichever comes first; else as a right stop |
| A right or centre stop past the margin | ends at the margin |
| A left stop past the margin | the text goes to the next line |
| No room before a right or centre stop | the text follows where the tab is |
| Removing a style's stop | `w:val="clear"` at its place |

RedInk places text by these rules (`tabs_tests.blood` holds Word's positions, to within a point), draws
leaders and bar stops on screen and in the PDF, and uses the same stops in headers and footers, which
replaces the fixed centre and right there. Stops are set by clicking the ruler (the button at its left
picks the kind), moved by dragging, removed by dragging off, or set with a leader in Layout > Tabs.

A file saved from the window with a dotted right stop was opened in Word, which listed the stop and put
the text at the same places.

Not done: absolute position tabs (`w:ptab`); a comma as the decimal separator of other locales.

## 42. Resizing and moving pictures (2027-01-01)

Names in `WWLIB.DLL` ([scan_picture_edit.js](evidence/scan_picture_edit.js)): `effectExtent`,
`posOffset`, `relativeFrom`, `layoutInCell`, `allowOverlap`, `FormatPicture`, `PictureReset`.
Experiment: [experiment_picture_edit.ps1](evidence/experiment_picture_edit.ps1).

| Change | What Word writes |
|---|---|
| Another size | `cx`, `cy` of `wp:extent` and of the shape's `a:ext` |
| A floating picture moved | `wp:posOffset` in `wp:positionH` and `wp:positionV`, `relativeFrom` kept |
| From an alignment to a place | `wp:align` replaced by `wp:posOffset` |

The experiment set these through the object model. That a corner drag keeps proportions and that a dragged
floating object hangs from the paragraph it is dropped beside is Word's known behaviour, not measured here.

RedInk: a click picks a picture; a corner square resizes it in proportion, a side square one length;
dragging moves an inline picture to the text position under the pointer, and a floating one anywhere,
hanging it from the paragraph beside it; Delete removes it. All can be undone.

A document made by Word, with a picture corner-resized and a floating one dragged in the window and saved,
was opened in Word: the inline picture was 90 x 45 pt and the floating one within 1.5 pt of where RedInk
drew it.

Not done: crop, rotate, change of wrapping, arrow-key nudging, pictures in headers and footers. Resizing
is not recorded by Track Changes.

## 43. Editing tables (2027-01-01)

### What Word does

Behaviour (`evidence/experiment_table_edit.ps1`, `evidence/experiment_table_rows.ps1`), through the object
model:

| Case | Result |
|---|---|
| Merge across | one cell with `w:gridSpan`, the text of all of them in it |
| Merge down | `w:vMerge` restart holding the text, then empty cells with `w:vMerge` |
| Split into two columns | a new grid column; the other rows' cells span both |
| Split a merged cell back | one paragraph to each cell |
| First column narrowed with its neighbour | the two trade width, the table keeps its own |
| Last column narrowed | only the table's width changes |
| Row height 40 pt, at least | `w:trHeight` 800; the next row is 40.5 pt lower (the border is added) |
| Row height 8 pt, exactly | the next row is 7.5 pt lower (the border is inside it) |
| Six lines in a cell merged over three rows | the first two rows stay one line high, the third takes the rest |
| Insert a row above | empty cells like those of the row |
| Insert a column (object model) | a column of the same width, the table grows past the margin |
| Delete the column under half of a merged cell | the whole merged cell goes, and `w:gridAfter` is left |

Taking the object model's column sizing to be what dragging a border does is an inference; the drag itself
was not observed.

### What RedInk does

- `app/table_edit.blood`: insert rows above and below, columns left and right; delete them, also in tables
  with merged cells; merge the selected cells; split a cell; set column borders and row heights.
- Dragging a cell's right border sizes the columns, its bottom border the row.
- Row heights and vertically merged cells are now laid out as measured.
- Differences from Word, on purpose: inserting a column keeps the table's width; deleting a column under a
  merged cell shrinks the cell and keeps its text.

Tested: 251 automated tests. In the real window: dragging a column and a row border, merging across and
down, splitting a cell, saving. Word opened the saved files with the same cells, widths and row positions.

Not tried in the real window: Insert Above, Insert Left, deleting under a merged cell, dragging the
table's right edge, page breaks inside a merged cell.

Limits:

- A cell splits into two columns only, never into rows; there is no dialog to choose.
- The table's left edge cannot be dragged, and the pointer does not change over a border.
- A row of exact height does not clip text that does not fit.

### The caret and merged cells

Behaviour (`evidence/experiment_merged_caret.ps1`): the cells merged from above are never a stop. Right and
Left pass over them, Down from the merged cell goes below the merge and Up comes back into it.

RedInk does the same, and a click anywhere in a merged cell goes to its text. One difference: by the object
model, Tab into a covered cell goes back to the merged cell; RedInk goes on to the next cell instead, since
going back would make Tab circle.

## 44. Inserting section breaks (2027-01-01)

### What Word does

Behaviour (`evidence/experiment_section_insert.ps1`), `InsertBreak` for each of the four kinds:

- The paragraph splits at the caret, also at its start or end, which leaves an empty paragraph there. Both
  halves keep the paragraph's settings.
- The first half gets a copy of the `w:sectPr` of the section the caret was in.
- The kind chosen goes into `w:type` of the section that **follows**; a next-page break has none.
- The caret ends at the start of the second half.

### What RedInk does

- Layout tab: Next Page, Continuous, Even Page, Odd Page (`app/sections.blood`, `insert_section`). Undo
  takes the break out again.
- On saving, the last section's start kind is written, and when only the last section has headers and
  footers, the first section is given them too, so that every section shows them.

Tested: 255 automated tests. In the real window: a Next Page break in a Word document with a header, saved;
Word opened it with two sections, two pages and the header on both.

Limits:

- Every section has the same columns, headers and footers (paper and margins: section 45).
- A break cannot be inserted in a table, a header or a content control.
- With "Different first page" on, a header lent to the first section makes Word show the first-page header
  at the start of the last section too.

## 45. Each section's own page (2027-01-01)

### What Word does

Behaviour (`evidence/experiment_section_pages.ps1`):

- A page setup change reaches only the section that holds the caret.
- A different paper size or orientation always starts a new page, also after a continuous break.
- A continuous break with other margins moves the left margin at the break, in the middle of the page; the
  top margin changes from the next page.
- Landscape is written as `w:orient="landscape"` with width and height swapped.
- Turning a section narrows an auto-fit table that filled the line, by the change in the text width.

### What RedInk does

- Layout tab: Margins, Orientation and Size apply to the caret's section (`app/sections.blood`,
  `set_section_page`); saving changes only that section's `w:sectPr`.
- Lines wrap at their own section's width, pages have their own size and are centred, and the rulers follow
  the caret's page (`app/section_pages.blood`). The PDF gives each page its own size.

Tested: automated tests, including the PDF page sizes. In the real window: a portrait and a landscape
section shown together; each one turned in turn and saved, and Word read the other one unchanged.

Limits:

- Headers and footers for each section: section 47.
- Tables are fitted to the new page (section 46).
- In a section unlike the last one: footnotes use the last section's width, floating objects placed from
  the page are approximate, and paragraph shading may be offset in a continuous section.
- A continuous section with other top and bottom margins uses its own page depth from the break on.
- Columns of earlier sections are not shown.

## 46. Fitting tables to the page (2027-01-01)

### What Word does

Behaviour (`evidence/experiment_table_refit.ps1`), after a change of orientation or margins:

- A fixed layout (`w:tblLayout w:type="fixed"`) and a table width in points keep their columns.
- A percentage width follows the text width.
- An automatic width: the cells' `w:tcW` is what is wanted and stays; `w:gridCol` is what is laid out.
  Columns that fit are as wanted, also when there is room to spare. Columns that do not fit each give up a
  share of the excess in proportion to their width above about 222 twips: 60, 100 and 308 pt in 288 pt of
  text became 794, 1262 and 3694 twips. They grow back when the room returns.
- `Cell.Width` in the object model can still report the old width; the saved grid is what to compare.

### What RedInk does

Margins, Orientation and Size refit the tables of the section they change, as one step to undo with the page
(`app/table_edit.blood`, `fit_tables`). The same three cases, with the same arithmetic. A table narrower
than the line that did not fill it before is left alone. Opening a file changes nothing.

Tested: automated tests, including Word's numbers. In the real window: a landscape section with a table
turned to portrait, and back; Word read 233.75 pt a column, as it makes them itself, then 323.75 pt again.

Limits:

- A column can be shrunk below its longest word. Word's auto-fit looks at the content; that was not
  measured.
- An indented table is fitted to the text width less the indent. This is assumed, not measured.
- Tables in headers and footers are not fitted.

## 47. Headers and footers for each section (2027-01-01)

### What Word does

Behaviour (`evidence/experiment_section_headers.ps1`):

- Each of the six (header and footer; most pages, first, even) is linked or not by itself. A linked one is
  simply not referenced by the section, which then shows the one before. The first section holds the
  references everything else carries on with.
- Typing in a linked header changes the section it comes from.
- Unlinking writes a reference to a copy; linking again removes the reference and the copy is gone.
- "Different first page" (`w:titlePg`) and a numbering restart (`w:pgNumType w:start`) belong to one
  section. Numbering carries on from a restart into the sections after it.
- A page shows the header of the section at its top, also when a continuous break is further down it.
- A break inserted into a section leaves that section's references with the first part; the second is
  linked.

### What RedInk does

- The six stories in `Heads` are the document's; a section overrides one by its own reference, which
  travels with its `w:sectPr` on the break (`app/headers.blood`, `shown_by`).
- Double-clicking a page's header edits the one that page shows. Link to Previous, in the Insert tab's
  Close group, unlinks and links again, as one step to undo. The status bar names the section.
- "Different first page" applies to the caret's section. Page numbers added from the ribbon also go into
  the sections' own headers and footers.
- Removing a break hands its references to the section that stays.
- Saving writes each section's references, `w:titlePg` and `w:pgNumType`; unchanged files stay as they
  were.

Tested: automated tests. In the real window: section 2 of a two-section file unlinked, typed in and saved,
and Word read section 1 unchanged. A three-section file made by Word, with its own header in section 2 and
its own first page in section 3, was edited and saved, and Word read the same headers back.

Limits:

- No Previous or Next buttons, and no tags on the page naming the section.
- Page number format and start are shown but cannot be set (done later, section 69).
- A restart on a continuous section that starts part of the way down a page counts from the next page it
  heads. Neither this nor a different first page there was measured.
- As before, Undo does not reach back into typing in a header once it is closed (done later,
  section 69).

## 48. Table of contents (2027-01-01)

### What Word does (measured: `docs/evidence/experiment_toc.ps1`)

- The table is one `TOC` field over several paragraphs. The field's start is ahead of the first entry,
  and its end is in an ordinary paragraph of its own after the last one.
- Levels 1 to 3 are listed, in styles `TOC 1` to `TOC 3` (100 twips after; levels 2 and 3 indented 240
  and 480). A level 4 heading and an empty heading are left out.
- An entry is a hyperlink to a `_Toc` bookmark on the heading: the text, a tab to a right stop with dot
  leaders, and the page number in a `PAGEREF` field.
- A heading holding a tab keeps it, and its entry gains a left stop (960 twips in the case measured).
- The runs carry the `Hyperlink` character style, yet Word draws the entries black and not underlined
  (seen in its PDF export).
- "Update page numbers only" keeps the old words. A full update takes the headings as they are and
  makes new bookmark names.
- With no headings the table is one paragraph: "No table of contents entries found."

### What RedInk does

- References > Table of Contents puts a "Contents" title (`TOC Heading`) and the table ahead of the
  caret's paragraph. Where there is a table already, it updates it. The title is modelled on Word's
  gallery and was not measured.
- Update Table, or F9, rebuilds the entries and page numbers, as one step to undo (`app/toc.blood`).
- The page numbers come from laying the document out with the table in it, numbered as each section
  numbers its pages.
- The field's start and end, and the heading bookmarks it makes, travel with their paragraphs, ahead of
  the text. Enter at the end of a heading leaves the bookmark on it.
- A table that Word made is recognised, updated and saved.
- The link style is not shown inside `TOC` paragraphs. Ctrl+click on an entry goes to its heading.
- The width that places a tabbed heading's left stop is estimated at 110 twips a character.

Tested: automated tests. In the real window: a table inserted in a 36-page sample and saved, and one
Word made updated with the button and saved; F9. Word opened both, counted one table in each, and its
own update gave the same page numbers (all 18 in the long sample). Ctrl+click was not tried in the window.

Limits:

- Levels 1 to 3 from the heading styles only: no choice of levels, no headings made by outline level, and
  list numbers of numbered headings are not copied into the entries.
- No "update page numbers only". (F9 and other fields: section 50.)
- Each update makes new bookmarks. Those a file already had stay in it, unused.
- A table that holds a section break or a table is left as it is.

## 49. Speed with long documents (2027-01-01)

### Word (measured: `docs/evidence/experiment_long_speed.ps1`)

A 281-page file (the 36-page sample's body eight times over) opens in 0.36 s, its pages are counted by
1.4 s, and a typed character takes about 10 ms with the screen refreshed. It shows the first page before
it has laid out the rest.

### RedInk, before and after

Processor time per typed character in the real window: 36 pages, 17 ms to 11 ms; 281 pages, 88 ms to
36 ms. Scrolling was about 1 ms a frame at both lengths, and saving the long file about 0.2 s.

What the time was, and what changed:

- Reading the fonts for each character's width took about 50 ms of the long file's relayout. The
  styles' font names are now read once for each style and format, glyphs are found by halving the
  character map, and kerning pairs are read without a loop.
- Finding which font files to load laid out every character's look, on each keystroke. It no longer does.
- The looks of all characters were copied for floating objects even with none.
- Spell check ran over the whole file before the first page showed (2.5 s). It now works 12 ms at a
  time, from the caret's paragraph on, and the rest follows while the window is idle.

The whole document is still laid out on each change. At 281 pages a character takes about three to four times Word's time;
a cache of unchanged paragraphs is the next step if longer files matter.

Tested: automated tests; timings and screenshots in the real window. The spelling slices have no
automated test.

## 50. Inserting and updating fields (2027-01-01)

### What Word does (measured: `docs/evidence/experiment_field_update.ps1`, en-US)

- Insert > Date & Time with "Update automatically" writes a `DATE` field with a `\@` format, runs marked
  `w:noProof`. A time format is a `DATE` field too.
- Field shading is "When selected" by default: grey while the caret is in the field.
- Updating gives: `DATE` as `1/1/2027` and `TIME` as `5:24 AM` without a format; `PAGE`, `NUMPAGES`,
  `PAGEREF` numbers, in roman numerals with `\* roman` or `\* ROMAN`; `NUMWORDS`; `FILENAME` with the
  document's name; `REF` the bookmark's text.

### What RedInk does

- Insert > Date & Time offers six formats, shown as they read now, and inserts a `DATE` field.
- F9 updates the field at the caret, or the fields in the selection, and the table of contents where the
  caret or selection is in it. The table's own button still updates it from anywhere.
- It works out `DATE`, `TIME`, `PAGE`, `NUMPAGES`, `NUMWORDS`, `FILENAME` and `PAGEREF`. Other fields
  keep their text, and the status bar says how many did.
- The caret's field, or the whole table of contents, is shaded grey.

Tested: automated tests. In the real window: a time inserted from the menu, shaded, updated with F9 and
saved; Word read one `DATE` field and updated it.

Limits: English month and day names only; no `REF`, and no field over several paragraphs other than
the table of contents; fields in headers and footers update `DATE`, `TIME`, `NUMPAGES`, `NUMWORDS` and
`FILENAME` only; no `w:noProof` on the inserted date; no "Update automatically" choice (a plain date is
typed by hand).

## 51. Columns (2027-01-01)

### What Word does (measured: `docs/evidence/experiment_columns.ps1`, Letter, 1" margins)

- The section's `w:cols`: `w:num`, `w:space` (720 by default), and `w:sep="1"` for the line between.
- Two columns are 216 pt wide, 36 pt apart; three are 132 pt. Text fills a column, then the next, then
  the next page.
- A column break is `<w:br w:type="column"/>`; the text after it starts the next column.
- Columns set on selected text are meant to add continuous section breaks; the experiment through COM
  did not, so that is not established.
- A picture wider than its column keeps its size (seen in a saved RedInk file opened in Word).
- Word breaks a line after a hyphen inside a word ("Sample Multi-" / "Page Document").

### What RedInk does

- Layout > Columns: One, Two, Three, Line Between, Column Break, for the section the caret is in.
  Ctrl+Shift+Enter also inserts a column break.
- Reads and writes `w:cols` and column breaks. A `w:cols` that did not change is kept as it was.
- Lays the text out column by column, on screen and in the PDF, with the line between; a continuous
  section break goes on under the deepest column; the Down and Up arrows cross columns.
- Lines now also break after a hyphen inside a word.

Tested: automated tests. In the real window: two columns, the line between, a column break, typing, the
Down arrow into the second column. Word read both saved files with the same column count and the same
number of pages (18, and 19 with the break).

Limits: columns are always equal (unequal ones are kept in the file but shown equal); no balancing at a
continuous break, which Word does; tables are not narrowed to the column, and a row split over two
columns is shaded in one; floating objects are placed as if there were one column and text does not
wrap around them inside columns; footnotes go across the page, not under their column; a non-breaking
hyphen in a file is treated as a plain one and can now end a line.

## 52. Ribbon buttons and drop-down galleries (2027-01-01)

### What Word does (screenshots: `docs/evidence/experiment_toolbar.ps1`, 96 DPI, dark theme)

- Small Home buttons with a list are split buttons, about 37 x 23: the button repeats the last choice,
  the arrow opens the list. Large buttons have a picture of about 32 px over the name and a chevron
  when they open a list.
- Borders is a list of rows, each an icon and a name, in groups divided by lines. It is not a grid of
  icons only. It also has diagonals, Horizontal Line, Draw Table, View Gridlines and a dialog.
- Font Color: Automatic, then "Theme Colors" (ten columns: a base row, a gap, five rows of lighter and
  darker shades), "Standard Colors" (C00000 EE0000 FFC000 FFFF00 92D050 00B050 00B0F0 0070C0 002060
  7030A0), More Colors and Gradient. Shading has the same grids with No Color.
- Text Highlight Color is a grid of five by three, with No Color and Stop Highlighting.
- Margins, Orientation, Size and Columns are lists of icon and name, with the measurements under the
  name in Margins and Size. Page Number is a list of icon rows. Breaks is one list with descriptions.

### What RedInk does

- Lists with an icon on each row for Borders, Margins, Orientation, Size, Columns and Page Number.
- The theme and standard colour grids for Font Color and Shading; the five by three grid for highlight.
- The border button shows the border it will apply. Large buttons have 32 px icons, and a chevron when
  they open a list. Buttons in one group sit on the same rows.

Tested: automated tests. In the real window: every tab and list looked at in screenshots; a font colour,
a shading and All Borders applied from the new lists, then typing went on in the page.

Limits: theme colours are saved as plain colours, so they do not follow a change of theme; no More
Colors, Gradient or Stop Highlighting; the border list lacks Word's inside vertical and inside borders,
diagonals, Horizontal Line, Draw Table and the dialog; breaks are still four buttons, three with the
same icon; lists open at fixed places, as the interface library does not say where a button is.

## 53. The clipboard (2027-01-01)

Measured with `docs/evidence/experiment_clipboard.ps1`.

A copy in Word puts these on the clipboard, among others: `HTML Format`, `Rich Text Format`, plain
text, a metafile and OLE formats. Pasted into Word, plain HTML keeps headings (`h1` becomes Heading
1), bold, italic, underline, strikethrough, superscript, font, size, colour, background (as shading),
alignment, left margin, bulleted and numbered lists with their levels, tables and links.

Word's own HTML says its base font in rules for `p.MsoNormal` in the style sheet, not on the text.
Its lists are paragraphs with `mso-list:l1 level1 lfo1`, whose bullet or number is text inside
`mso-list:Ignore`.

| Feature | RedInk |
|---|---|
| Copy, Cut | Plain text and HTML |
| Paste (Ctrl+V) | Keeps source formatting, from HTML; plain text when there is no HTML |
| Merge Formatting | Emphasis, headings, lists, tables and links; the document's font, size and colours |
| Keep Text Only | In the Paste button's list, and Ctrl+Shift+V |

HTML alone is used: Word, browsers and mail programs all write and read it, so Rich Text is not
needed for them. Blood's clipboard calls carry plain text only, so `program/system_clipboard.blood`
calls Windows itself. A paste inside RedInk still uses RedInk's own copy, which has more in it
(pictures, notes, comments).

Found on the way: a document whose body has no paragraph could not be saved when what was put in it
ended with an empty line, as a pasted table does. Fixed.

Tested: 310 automated tests. In the window: Word's HTML pasted (Keep Source, Merge, Text Only),
copied out again, saved and opened in Word; RedInk's HTML pasted into Word. Not tried: copies from a
browser, Outlook or Excel, Cut, and Ctrl+Shift+V.

## 54. The window: resizing, the caret and the right-click menu (2027-01-01)

Measured with `docs/evidence/experiment_window.ps1`, on Word's command bars and screenshots.

Resizing: Word lays out again while the edge is dragged. The page keeps its zoom and stays centred;
when the window is too narrow it gets a scroll bar across, and ribbon groups fold into buttons.

The caret: Word uses the system's blink time (530 ms here). It does not show one beside a selection.

Right-click: outside the selection it moves the caret there, inside it the selection is kept. The menu
starts with Cut, Copy (greyed with nothing selected) and Paste, then depends on the place: in a table,
insert and delete, split and merge; in a list, indents and numbering; on a link, open, edit and
remove; then New Comment. Suggestions for a misspelled word come first. Shift+F10 opens it at the
caret.

RedInk: Blood redraws during Windows' own resize loop only for a screen that never asks its size, so
`program/system_window.blood` keeps presses on the edges from Windows and moves the edge itself. The
menu is `ui/context_menu.blood`. Word's Font and Paragraph dialogs are not in it, as RedInk has none.

Tested: 310 automated tests. In the window: the menu on text, a selection, a link, a misspelled word,
a table, a list and a table of contents, Shift+F10, Cut, Insert Row Below, New Comment; the caret
blinking; widening through the new edge handling, with the held button stood in for. Not tried: a real
drag of each edge and corner.

## 55. Line and paragraph spacing (2027-01-01)

Static: [scan_spacing.js](evidence/scan_spacing.js), then REA's `inspect_file_strings` on Word's command
table (evidence `ev_c8e1a8b3dc892274be5a52631dab11e57b3221f4bb2cf753a557436ab3a51ead`), which names
`SpacePara1`, `SpacePara15`, `SpacePara2`, `OpenUpPara`, `CloseUpPara` and `OpenOrCloseUpPara`.

Experiment: [experiment_spacing.ps1](evidence/experiment_spacing.ps1), a hidden Word.

| Done in Word | What it writes on the paragraph |
|---|---|
| 1.0, 1.15, 1.5, 2.0, 2.5, 3.0 lines | `w:line` 240, 276, 360, 480, 600, 720 with `w:lineRule="auto"` |
| `OpenUpPara` | `w:before="240"` (12 pt), on a heading too, whatever its style says |
| `CloseUpPara` | nothing when the style has no space before, else `w:before="0"` |

Not measured: what "Add Space After Paragraph" adds (RedInk uses 8 pt, Word's default space after), and
how the menu treats a selection of unlike paragraphs (RedInk goes by the caret's). The script's last
part, line heights, hung in the hidden Word and gave nothing.

RedInk: the Home tab has Line and Paragraph Spacing, with the six values, Line Spacing Options (the
Paragraph dialog, 56), and add or remove space before and after. Ctrl+1, Ctrl+2 and
Ctrl+5 set single, double and one and a half; Ctrl+0 adds or removes the space before.

Tested: 313 automated tests. In the window: the menu, 2.0, space before, a typed 2.7, Ctrl+1, and the
XML of the saved files.

## 56. Font and Paragraph dialogs, and a ribbon that shrinks (2027-01-01)

Experiment: [experiment_dialogs.ps1](evidence/experiment_dialogs.ps1), a hidden Word.

| Setting in Word | What it writes |
|---|---|
| At least, Exactly 18 pt | `w:line="360"` with `w:lineRule="atLeast"` or `"exact"` |
| Indents | `w:ind` with `w:left`, `w:right` and `w:firstLine` or `w:hanging` |
| Keep with next, keep lines, page break before | `w:keepNext`, `w:keepLines`, `w:pageBreakBefore` |
| Widow control off | `w:widowControl w:val="0"` |
| Strikethrough, double, small caps, all caps | `w:strike`, `w:dstrike`, `w:smallCaps`, `w:caps` |
| Underline kinds | `w:u` single, words, double, dotted, thick, dash, wave |

Seen in Word's window at narrower widths: the Styles gallery shows fewer tiles first, then groups fold
into one button each (Editing, Styles, Paragraph), and Clipboard and Font stay longest.

RedInk: the dialogs open from the arrow in the corner of the Font and Paragraph groups, from the
right-click menu, with Ctrl+D (Font), and from Line Spacing Options. OK changes only what was changed,
as one undo step. Keep lines together is now honoured in layout. In a narrow window the ribbon folds
groups into buttons that open them in a panel.

Tested: 316 automated tests. In the window: both dialogs, their OK and the saved XML; the Home ribbon
at 1000, 820 and 660 pixels and widened again; folded groups, a menu and a dialog opened from them; the
Insert, Layout, Review and View tabs at 660. Not tried: resizing by dragging with the mouse.

## 57. Tables: size, selecting, deleting and moving (2027-01-01)

Static: [scan_table_select.js](evidence/scan_table_select.js) over `WWLIB.DLL` names the commands
`InsertTableGallery`, `TableInsertTable`, `TableSelectTable`, `TableSelectRow`, `TableSelectColumn`,
`TableSelectCell`, `TableDeleteTable` and `Word_TableMove`.

Experiment: [experiment_table_select.ps1](evidence/experiment_table_select.ps1), a hidden Word.

| Case | Result |
|---|---|
| Insert Table dialog | offers 5 columns and 2 rows |
| A selection from inside one cell to inside another | the rectangle of whole cells between them |
| Whole table selected, Delete | the cells are emptied, the table stays |
| Whole table selected, Backspace, or Delete Table | the table goes |
| One row selected, Backspace | the row goes |
| A block of cells, typing | only the first cell is replaced |
| A block of cells, Backspace | hangs a hidden Word, presumably on the Delete Cells dialog |
| Relocate a table up or down | it passes one paragraph |
| Wrap around on | `w:tblpPr` with 180 twips each side: a floating table |

Not observed: Word's handle, grid and shading on screen. RedInk's follow Word's as generally known.

RedInk:

- Insert > Table opens a 10 by 8 grid, and Insert Table... asks for columns, rows and column width.
- A selection across cells is a block, shaded whole. A click just inside a cell's left edge selects the
  cell, above a column the column, left of a row the row.
- A handle at the table's corner selects the table; dragging it puts the table between other
  paragraphs, shown by a blue line. Alt+Shift+Up and Down move a selected table.
- Delete empties, Backspace removes whole rows, columns or the table, typing replaces the first cell.
- Table Layout has Select Table and Delete Table, also in the right-click menu.

Differences from Word: a moved table stays in line with the text (no floating); Backspace on a block
that is no whole row or column empties it instead of asking; Backspace on whole columns removing them
was not measured.

Tested: 324 automated tests. In the window: the grid, the dialog, typing and Tab, block, column, row
and table selection, dragging the table and the saved order, Backspace on a table, Table Layout. Hover
(the grid's preview, the handle appearing under the pointer) cannot be driven by posted messages.

## 58. The top of the window: quick buttons, tabs and alignment (2027-01-01)

Word, looked at in a screenshot of the window at 1400 pixels: Save, Undo and Redo sit at the left of
the title bar, and the tabs start at the left edge of the row below it with File.

RedInk before: the three buttons shared the tab row and pushed File to the right, many buttons sat off
centre over their group names, the Zoom columns on View did not line up, and stacked pairs of buttons
sat slightly off level.

RedInk now: a row of its own for Save, Undo and Redo with the document name centred, then the tabs,
starting at the left with File. The contents of every group are centred over its name. The system title
bar is still drawn by Windows, so the quick buttons cannot sit in it. The extra row takes 30 pixels from
the page.

Tested: in the window, the File, Home, Insert, Layout, References, Review, View and Table Layout tabs;
the drop-downs on Home, Layout and Insert Table; widths of 860, 660 and 480 pixels and the panels of
folded groups. Not tried: hover.

## 59. Pictures: wrapping, turning, cropping and nudging (2027-01-01)

Static: [scan_wrap_crop.js](evidence/scan_wrap_crop.js) over `WWLIB.DLL` names `wrapSquare`,
`wrapTight`, `wrapTopAndBottom`, `wrapNone`, `behindDoc`, `effectExtent`, `flipH` and `flipV`, and the
commands `DrawNudgeUp`, `DrawNudgeUpPixel` and their three siblings: two step sizes.

Experiment: [experiment_wrap_crop.ps1](evidence/experiment_wrap_crop.ps1), a hidden Word.

| Case | What Word writes or does |
|---|---|
| In line to floating | `wp:anchor`, placed from the column and the paragraph, 9 pt kept free at the sides |
| Square, tight, top and bottom | `wp:wrapSquare`, `wp:wrapTight` with a polygon, `wp:wrapTopAndBottom` |
| In front of, behind the text | `wp:wrapNone`, `behindDoc` 0 or 1 |
| Crop | `a:srcRect` in 100000ths, and a smaller `wp:extent`; a later resize keeps the crop |
| Flip | `flipH` or `flipV` on `a:xfrm` |
| Quarter turn | `rot` on `a:xfrm`; the extent stays, `wp:effectExtent` takes what sticks out above and below |

Word's object model ignored a request to rotate, so turned pictures were written by hand and opened:
Word lays an in-line one out as its extent plus `wp:effectExtent`, and writes only positive values.

RedInk: a Picture Format tab appears while a picture is picked, with Wrap Text, Rotate, Crop and Reset
Crop; the right-click menu on a picture offers the wraps, Rotate Right and Crop. The arrow keys move a
floating picture by 9 pt, with Ctrl by one pixel. Crop, turns and flips are made in the pixels for the
screen and the PDF, and the drawing XML keeps them as Word writes them.

Tested: 330 automated tests. In the window: Square, Tight, Top and Bottom, Behind Text and back in line,
arrow keys, rotating and cropping a floating and an in-line picture, the right-click menu, Undo, saving.
Word opened both saved files with the same size, turn and crop. Not tried: PDF export, flips in the
window, dragging with a real mouse.

Limits:

- The 9 pt step is Word's default drawing grid as commonly documented, not measured.
- Angles other than quarter turns are kept in the file and shown unturned.
- Tight wraps as square. Track Changes does not record these changes.
- A floating picture's paragraph can change when the arrows move it past another, as with dragging.
- The ruler shows the narrow width of a line that goes round a picture when the caret is on it.

## 60. Renaming from the name at the top (2027-01-01)

Static: [scan_rename.js](evidence/scan_rename.js) over `WWLIB.DLL` finds no command for a title-bar
rename, only `RenameStyle` and field renames; the box is presumably in Office's shared libraries, which
were not searched. RedInk follows Word's title box as commonly known: a File Name box under the name.
Not measured.

RedInk: the name stands in a bordered box with a pencil, which lights up under the pointer, so that it
is seen to be editable; a long name is cut short. A click opens Rename under it, with the name and the folder. Enter or OK
renames the file where it is, keeping unsaved changes unsaved; Escape cancels. A name Windows would not
take, or one already in the folder, is refused. A document never saved goes to Save As with the name
typed.

Tested: 332 automated tests, and in the window a rename with Enter (the file on disk took the new name)
and Escape. Not tried: the never-saved route, which opens a system dialog.

## 61. Exporting to other formats (2027-01-01)

Measured: [experiment_export.ps1](evidence/experiment_export.ps1) saved one sample from Word 16.0 as
plain text, Unicode text, Rich Text, filtered web page and template.

- Plain text is Windows-1252 with CR LF; bullets are "* " and numbers "1. "; a lone CR ends each table
  cell; a footnote's number stands in the line and its text at the end; the header's text follows.
- The filtered web page is Windows-1252 with a style block, and its pictures in a folder beside it.
- A template differs from a document in the content type of its main part
  (`...wordprocessingml.template.main+xml`).
- Word reads footnotes from Rich Text only when the file says `\fet0\ftnbj` (`\fet2` with endnotes),
  found by opening small variants.

RedInk: File, Export has Plain Text, Web Page, Template and Rich Text beside PDF. Each writes a copy
and leaves the open document, its name and its unsaved state as they were.

- Plain text: UTF-8 with a byte order mark; a table row is one line with tabs between cells; the header
  is left out.
- Web page: one UTF-8 `.htm` file with its pictures inside it; floating pictures go at the start of
  their paragraph; footnotes at the end.
- Template: the document as Save would write it, marked as a template. Open takes `.dotx` too, as a new
  untitled document.
- Rich Text: heading styles, text and paragraph formatting, lists as typed markers with a hanging
  indent, tables, pictures (cropped and turned as shown), links, footnotes and endnotes.

Left out of text, web page and Rich Text: headers and footers, comments, text boxes and deleted text
of tracked changes.

Tested: 339 automated tests. Word 16.0 opened RedInk's export of the sample in all four formats and made
a new document from the template; the web page was rendered in Edge; the buttons were looked at in the
window, also narrow. Not tried: clicking a button through the system Save dialog.

## 62. Inserting shapes (2027-01-01)

Measured: [experiment_shapes.ps1](evidence/experiment_shapes.ps1) had Word 16.0 add about forty shapes,
lines, a recoloured one and an unfilled one, and saved the document.
[scan_shapes.js](evidence/scan_shapes.js) looked for preset names in the strings of WWLIB.DLL and found
some of them (`WedgeRectCallout`, `DownArrow`); this does not show how Word draws them.

- A shape is a `wps:wsp` drawing in a floating `wp:anchor`, wrapped in `mc:AlternateContent`. It is placed
  from the column and the paragraph, in front of the text.
- The outline is named, not drawn: `a:prstGeom prst="ellipse"`.
- Its colours are often not written on the shape. `wps:style` points into the theme: accent 1 for the
  fill, a darker shade of it for the edge, light text.
- Defaults seen: fill 4472C4, edge 172C51 at 1 pt; a line is 4472C4 at 0.5 pt.
- A line is a connector (`wps:cNvCnPr`) that may be flipped; an arrow is its `a:tailEnd`.
- Text in a shape is ordinary paragraphs in `wps:txbx`, centred both ways.

RedInk: Insert, Shapes shows 42 presets in eight groups. Drag on the page to draw one, or click for one
an inch across. A selected shape has a Shape Format tab: Shape Fill, Outline (colour and weight), Add
Text, Wrap Text and Rotate. It is moved, resized and deleted like a floating picture. RedInk draws the
outlines itself, on screen and in the PDF, and writes the anchor without `mc:AlternateContent`.

Tested: automated tests; in the window, drawing, Add Text, fill, outline weight, move, resize, rotate,
delete, undo and save. Word 16.0 opened a file saved by RedInk and reported the eight shapes with their
kinds, sizes and text, and after editing, the red fill and quarter turn. A document of Word's shapes
displayed in RedInk. Not tried: PDF export of shapes in the window.

## 63. Keys lost in a burst (2027-01-01)

Blood 0.0.28's window keeps at most 256 events waiting and takes 64 of them each turn of its loop; what
does not fit is dropped without a word. Measured by posting characters with no delay: of 1,024, exactly
256 were saved. The two figures are inferred from the counts (256; then 320 with 200 handed over at
once), as the library has no source to read.

RedInk now forwards at most 48 keys per turn and holds the rest on the window, in order
(`program/system_window.blood`). Afterwards 1,024 of 1,024 arrived, and 150 words typed in one burst,
each with Backspace and Enter, came out right. Pointer messages are not held back.

Not explained: earlier runs lost short runs of characters at 60 ms a key, too slow to fill the queue
unless the window had stalled for seconds. With every message logged, 8 runs of 384 characters, and 12
more on the normal build and at 5 ms a key, lost nothing. Loss of focus and minimising lose nothing
either.

## 64. Typing in long documents (2027-01-01)

Timed in the window on 2,000 paragraphs (167 pages, Cambria): a redraw after a key took about 53 ms.
Working out each paragraph's look (25 ms) and breaking lines (14 ms) were done again for the whole text.
Now both are kept for unchanged paragraphs (`layout/reuse.blood`), and a redraw takes about 13 ms. The
first layout of an opened document is unchanged (48 ms).

Laid out anew every time: table cells, paragraphs with a picture or a note number, and the whole text
after a change of styles or when the document has comments (so those documents gain less from the
first step). Headers and footers being edited keep nothing.

Tested: reused results against fresh ones in automated tests; in the window, typing, Enter, Backspace,
bold and undo on three samples, then each saved file reopened and compared picture by picture.

## 65. Typing and editing commands (2027-01-01)

### What Word does (measured: `docs/evidence/experiment_typing_keys.ps1`, `experiment_typing_behaviour.ps1`)

- Next case (Shift+F3): all capitals become lower case; all lower case becomes Capitalize Each
  Word, or Sentence case when the text ends a sentence; anything else becomes all capitals.
  With a caret inside a word it applies to the word.
- Capitalize Each Word and Sentence case leave a word written all in capitals; a hyphen starts
  a new word for the former.
- Clear All Formatting with a caret or a whole paragraph gives Normal and drops direct
  formatting; with part of a paragraph it drops only the characters'. Highlighting stays.
- Ctrl+Space drops direct character formatting and keeps the paragraph.
- Format painter: from a caret or a whole paragraph it takes the characters' and the
  paragraph's formatting, from part of a paragraph the characters' only. Onto a caret it
  formats the word and the paragraph, onto part of a paragraph the selected characters,
  onto a whole paragraph both. Highlighting is taken too.
- Smart cut removes the doubled space left by a deleted word.
- As you type: quotes, symbols, ordinals, fractions, links, lists, borders and capitals are on
  by default, headings are off; there are 926 replacement entries. The results were not
  measured: keys sent to a hidden Word did not arrive reliably.

### What RedInk does

- The commands above follow the measured rules. Format painter, Change Case, Clear All
  Formatting and Insert Symbol are on the ribbon; the rest of Word's editing keys are bound.
- Ctrl+Shift+Z drops character formatting, as in Word; it no longer redoes.
- Mouse: margin click (line, paragraph, everything), Ctrl+click for a sentence, dragging by
  words from a double-click, and dragging selected text to move it (with Ctrl, to copy).
  Words cut, deleted or dropped keep single spaces between them.
- As you type: AutoCorrect is on by default, switched on the Review tab, and does nothing
  while changes are tracked. Undo takes back only the correction. The list of misspellings
  is short, not Word's 926 entries.
- Not done: several selections at once and column selection. The editor keeps one selection
  from an anchor to a caret.

## 66. Text effects, theme colours and styles (2027-01-01)

Measured with `evidence/experiment_text_styles.ps1` in a hidden Word.

- A theme colour is written with its value and its name:
  `<w:color w:val="D9E2F3" w:themeColor="accent1" w:themeTint="33"/>`. Shading uses
  `w:fill`, `w:themeFill` and `w:themeFillTint`.
- The palette has a column per theme colour and five shades under each. White darkens by
  F2, D8, BF, A5, 7F; black lightens by 7F, A5, BF, D8, F2; the second background darkens by
  E5, BF, 7F, 3F, 19; the others lighten by 33, 66, 99 and darken by BF, 7F.
- Text effects are `w14` elements in the run properties: glow, shadow, reflection,
  textOutline and textFill.
- A new style has `w:customStyle="1"`, a based-on style and a linked character style.
- Deleting a style sends its paragraphs to Normal, whatever it was based on.

### What RedInk does

- The pickers show the document's theme colours and shades, and write the theme name with
  the value. The values can differ from Word's by one step in a channel.
- A new document carries a theme part, and declares `w14` where effects are used.
- Styles can be added, modified, updated from the selection and deleted (the user's own
  only). Only the fields that changed are rewritten; the rest of the style is kept.
- Checked: Word opens a new document and an edited one without repair, and reports the
  custom styles, their base styles, the theme colours and the effects.

## 67. List galleries, restart and continue (2027-01-01)

Static: `evidence/scan_lists.js` finds the commands `RestartNumbering`, `ContinueNumbering` and
`SetNumberingValue` in `WWLIB.DLL`. Behaviour: `evidence/experiment_list_gallery.ps1`.

- Libraries: bullets Symbol dot, `o`, square, a picture, four diamonds, arrowhead, tick; numbers
  `1.` `1)` `I.` `A.` `a)` `a.` `i.`; seven multilevel lists, four tied to Heading 1 to 9.
- A heading list puts `w:numPr` in the heading styles; the paragraphs carry only the style.
- Picking a library entry with the caret in a list changes the whole list; levels stay.
- Restart at 1 moves the item and all that follows it in its list to a new list; Continue
  Numbering moves them to the list above.
- A list that begins on level 2 counts level 1 as started, so the next level 1 item is 2.

### What RedInk does

- The same entries with the measured levels, except the picture bullet.
- Restart is written as a second `w:num` over the same definition with `w:startOverride`. Word
  instead copies the definition; it shows RedInk's file with the same numbers.
- Lists from an opened file are now carried into a new document as written.
- Bullets the PDF fonts lack are drawn as shapes.
- Checked: Word opens an edited and a new document without repair and shows the same markers.

## 68. Table design and properties (2027-01-01)

Behaviour: `evidence/experiment_table_design.ps1`.

- A new table has `w:tblStyle TableGrid` and `w:tblLook` 04A0 (header row, first column, banded
  rows). Each switch of Table Style Options changes one bit of it.
- Applying a table style removes the shading and borders put on cells by hand.
- Vertical alignment is `w:vAlign` in the cell. Cell margins are `w:tblCellMar` for the table
  and `w:tcMar` for one cell; they move the text, not the table's edge. Table alignment is `w:jc`.
- AutoFit Contents: table and cell widths become `auto`; a column is its widest line plus the
  margins and a border, and columns that do not fit share the line between their longest word and
  longest line. AutoFit Window: the table is `5000 pct`, columns scaled in proportion. Fixed:
  `w:tblLayout fixed`.

### What RedInk does

- The same elements. The gallery's style definitions are Word's, with the accent colours worked
  out from the document's theme; a tint can differ from Word's by one step in a channel.
- A style is added to the file when first used; one the file already has is left as it is.
- AutoFit Window writes cell widths as shares (`pct`), as Word does.
- A change to only a row's or table's properties is now saved in an opened file. Before this, a
  row height dragged in an opened file was lost on saving.
- Checked: Word opens files saved from the window and generated ones without repair, and reports
  the style, Total Row, row height, margins, alignments and fill. On a four-column table Word's
  AutoFit left RedInk's column widths unchanged.

## 69. Header and footer content, page number format, and Undo (2027-01-01)

### What Word does (`docs/evidence/experiment_header_content.ps1`)

- Page Number Format is per section: `<w:pgNumType w:fmt="..." w:start="..."/>`. The formats are
  plain digits (no `w:fmt`), `numberInDash`, `lowerLetter`, `upperLetter`, `lowerRoman` and
  `upperRoman`; "Continue from previous section" leaves out `w:start`. Page 0 is written `0` or
  `- 0 -`, and as nothing in letters or roman numerals.
- Date & Time as a field writes `DATE \@ "picture"` with the shown text as its result.
- When a file is opened, `DATE`, `TIME` and `SAVEDATE` fields in a header read anew. `FILENAME`,
  `AUTHOR`, `CREATEDATE` and `PRINTDATE` keep the saved result.
- A picture in a header is an ordinary `wp:inline`, with its relationship in the header part's
  own `.rels`. The body starts at the header distance plus the header's height when that is past
  the top margin (36 + 75 pt for a 75 pt picture: 111 pt).
- A table in a header is an ordinary `w:tbl`, its paragraphs in the Header style, and the part
  still ends with a paragraph.
- Undo takes back header typing from the body, after the header was closed, one step at a time,
  and does not reopen the header.

### What RedInk does

- Page Number > Format Page Numbers: the six formats, and "Continue from previous section" or
  "Start at" for the section the caret is in. A number typed in "Start at" chooses it.
- Pictures and tables can be put in headers and footers; they are saved, read back, drawn on
  screen and written to the PDF. Table borders of headers are now drawn too (before, a table in
  an opened file showed only its text).
- `DATE` and `TIME` fields of headers and footers are brought up to date when a file is opened.
  Date & Time > File name inserts a `FILENAME` field, which F9 updates.
- What is typed in a header or footer joins the body's undo history when it is closed, step by
  step; so do added or removed page numbers and "Different odd and even pages". While the header
  is open, Undo goes back only through the current visit.
- Checked: in the window, the dialog, a page number, a table typed into a header, Undo, Redo and
  Save; Word opens both a saved and a generated file without repair and reports the picture,
  table, fields and roman numbering from IV.

## 70. Watermark, page borders, page colour, hyphenation and line numbers (2027-01-01)

Measured with `docs/evidence/experiment_page_layout.ps1` (a hidden Word, saved as .docx and PDF).

### What Word does

- A text watermark is a VML WordArt shape (`v:shapetype` 136, `PowerPlusWaterMarkObject1`) in a run
  of every header, centred between the margins, with its letters stretched to fill the box.
  `rotation:315` makes it diagonal and `<v:fill opacity=".5"/>` half transparent.
- Page borders are `<w:pgBorders>` in the section. By default `w:offsetFrom="page"` with 24 pt of
  space; without that attribute the space is measured from the text. `w:display` limits them to the
  first page or to all but the first.
- Page colour is `<w:background w:color="..."/>` before `w:body`. With
  `<w:displayBackgroundShape/>` in the settings, Word's Save as PDF draws the colour; setting only
  the background through automation does not.
- Line numbers are `<w:lnNumType w:countBy="1"/>` in the section, with `w:restart="continuous"` or
  `"newSection"` (neither: each page). The file's `w:start` is one less than the first number. The
  numbers end 18 pt left of the text. Table lines and `w:suppressLineNumbers` paragraphs are not
  counted.
- Hyphenation is `<w:autoHyphenation/>` in the settings, with `w:consecutiveHyphenLimit` and
  `w:doNotHyphenateCaps`; a paragraph opts out with `w:suppressAutoHyphens`.

### What RedInk does

- All five are read, edited with Undo, saved, drawn on screen and, except where Word differs,
  written to the PDF.
- The watermark's run is taken out of a header when it is read, so the header stays editable, and
  put back when written. Screen and PDF fill the outlines of the font's own letters.
- Hyphenation uses Liang's method with the American English patterns of hyph-utf8, at least two
  letters before the hyphen and three after.
- Checked: in the window, each feature, saving, and Undo and Redo of a watermark; Word opens a
  saved file without repair and reports the line numbers, border, page colour, watermark and
  hyphenation. Word's PDF of that file and RedInk's match apart from small font differences, and
  in a two-column test Word broke the same three words at the same places.

## 71. Text boxes, WordArt, icons, charts, SmartArt and free rotation (2027-01-01)

Evidence: `evidence/scan_drawing_objects.js`, `evidence/experiment_drawing_objects.ps1`,
`evidence/smartart_own_definitions.py`.

### What Word writes (seen in files Word made)

- A turned object has `a:xfrm rot` in 60000ths of a degree, clockwise. `wp:extent` keeps the size
  before turning.
- A text box is a `wps:wsp` with `txBox="1"`, its paragraphs in `w:txbxContent` and its inner
  margins and anchoring on `wps:bodyPr` (0.1 in at the sides, 0.05 in above and below).
- WordArt made in the current way is a text box whose letters carry `w14` effects
  (`w14:textOutline`, `w14:shadow`). The old `Shapes.AddTextEffect` call writes VML `v:textpath`.
- An inserted SVG, which is what Word's Icons are, is an inline picture: a PNG as the ordinary
  blip, and the SVG beside it in an `asvg:svgBlip` extension
  (`{96DAC541-7B7A-43D3-8B79-37D633B846F1}`).
- A chart is a `graphicData` of the chart namespace holding `<c:chart r:id>`. Beside it are the
  chart part, its style and colour parts and an embedded `.xlsx` with the data. New charts are
  6 by 3.5 in (5486400 by 3200400 EMU).
- SmartArt is `<dgm:relIds r:dm r:lo r:qs r:cs>`: data, layout, quick style and colours. Word adds
  a drawing part with the finished shapes, named from the data part by `dsp:dataModelExt relId`.

### What Word reads (tried with files of our own)

- Word lays SmartArt out from the definition parts. A drawing part written by hand was ignored.
- One of Word's layout names with an empty definition gave unstyled words and no shapes.
- Our own layout, style and colour definitions, written from ECMA-376 under `urn:redink:*` names,
  work: the algorithms `snake`, `lin`, `cycle` and `conn` (arrows through `sibTrans`) are laid
  out, and Word treats the result as SmartArt. No Microsoft definition is needed.
- Inferred, not tried: Word cannot offer our layouts in its gallery, and changing one of these
  diagrams to one of Word's layouts should work as for any other.

### What RedInk does

- Free rotation: a handle above the selected shape, picture or text box, and More Rotation
  Options. Drawing, handles, hit testing and the PDF follow the angle.
- Text Box: inserts one to type straight into.
- WordArt: a gallery; the result is a text box with `w14` effects.
- Icons: 24 of RedInk's own, saved as PNG with the SVG beside it.
- Charts: column, bar, line and pie, drawn by RedInk, with a grid to edit the data and an
  embedded workbook.
- SmartArt: Basic List, Process, Vertical List and Cycle from RedInk's own definitions, with Edit
  Text. The shapes are placed as Word places its own four. RedInk draws any diagram that has a
  drawing part, so ones made in Word are shown.
- Checked: in the window, each insert; in Word, that the saved files open and look alike
  (fonts and the blue differ with the theme), and that it takes an added SmartArt item and added
  chart data; in Excel, the values of the embedded workbook. The PDF export of these new objects
  has not been looked at.

## 72. Files: recent files, passwords, printing, .odt and .doc (2027-01-01)

Evidence: `docs/evidence/experiment_files.ps1` (hidden Word saves the same text as .docx, as a
.docx with a password, as .doc and as .odt). The formats are read from their published
descriptions: ECMA-376 and MS-OFFCRYPTO, MS-CFB, MS-DOC, and OpenDocument.

Observed in Word
- The recent files list holds up to 50.
- A .docx with a password is a compound file, not a zip: `EncryptionInfo` (version 4.4: AES-256
  in CBC, SHA-512, 100000 rounds, 16-byte salt), `EncryptedPackage` and `\6DataSpaces`.
- A .doc is a compound file with `WordDocument`, `1Table`, `Data` and the summary streams.
- The .odt holds `content.xml` and `styles.xml`; headings are `text:h`, a page is a
  `style:master-page` with its header and footer.

What RedInk does
- Recent: the 50 last files, 12 shown, kept in `%LOCALAPPDATA%\RedInk\recent.txt`.
- Passwords: opens and saves Word's current encryption, checking the integrity value. The
  recovery copy and the backup of a protected document are encrypted too. RedInk's AES is its
  own and does not run in constant time. The older Office 2007 and binary schemes are not read.
- Print: a dialog with the PC's printers, copies and a page range. Pages are drawn through GDI
  from the same layout as the PDF.
- .odt: opening translates it into a .docx in memory and saving translates it back, so the
  editor is the same for both. Saving says what was not kept.
- .doc: opening only. The reader follows the piece table, the formatting pages, styles, lists,
  tables, footnotes, the first section's page, header and footer, and PNG and JPEG pictures.
  Save asks for a .docx or .odt name. Writing .doc is not done.

Checked
- Word opens RedInk's protected file with the right password and refuses a wrong one; RedInk
  opens Word's.
- Word opens the .odt files RedInk writes, with headings, lists, tables with merged cells,
  footnote, link, header, page number field and pictures.
- Word's .odt and .doc files, converted, open in Word with the same text, fonts of headings,
  merged cells, shading, footnote, link, footer field and 18 pictures.
- In the window: the Password dialog and Recent menu; opening .odt and .doc, and saving .odt.
- Printing was checked with "Microsoft Print to PDF" to a file.

Not checked, or left out
- No page was printed on paper, and the dialog's OK was not pressed in the window.
- Files from LibreOffice or older Word versions than the one here were not tried.
- .odt loses shapes, text boxes, WordArt, charts, SmartArt, comments, watermarks, columns, page
  borders, section breaks, table style shading, equations and symbols inserted by code; tracked
  changes are written as accepted. It cannot hold a password here.
- .doc leaves out drawn shapes, text boxes, comments, other picture kinds and later sections'
  page setup; tables inside tables become paragraphs. It does not open with a password.
