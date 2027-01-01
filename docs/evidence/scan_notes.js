// Read-only search for footnote and comment strings (ASCII and UTF-16LE) in Word's main library, with file offsets.
const fs = require("fs");
const file = "C:/Program Files/Microsoft Office/root/Office16/WWLIB.DLL";
const groups = {
  xml: /^(footnote|footnotes|footnoteReference|footnoteRef|endnote|endnoteReference|endnoteRef|separator|continuationSeparator|continuationNotice|footnotePr|endnotePr|numFmt|numRestart|numStart|comment|comments|commentRangeStart|commentRangeEnd|commentReference|annotationRef|commentsExtended|commentsIds|paraIdParent)$/,
  styles: /^(footnote text|footnote reference|endnote text|endnote reference|annotation text|annotation reference|FootnoteText|FootnoteReference|CommentText|CommentReference|Balloon Text)$/i,
  names: /(InsertFootnote|InsertEndnote|InsertAnnotation|NewComment|DeleteComment|FootnoteContinuation|ViewFootnotes|ReviewingPane)/,
};
const buf = fs.readFileSync(file);
console.log(`${buf.length} bytes`);
const found = {};
for (const [enc, view, step, base] of [["latin1", buf, 1, 0], ["utf16le", buf, 2, 0], ["utf16le", buf.subarray(1), 2, 1]])
  for (const m of view.toString(enc).matchAll(/[\x20-\x7e]{3,120}/g))
    for (const [g, re] of Object.entries(groups))
      if (re.test(m[0])) (found[g] ??= []).push(`${(base + m.index * step).toString()} ${m[0]}`);
for (const [g, s] of Object.entries(found)) console.log(`[${g}] ${s.length}\n  ` + s.slice(0, 60).join("\n  "));
