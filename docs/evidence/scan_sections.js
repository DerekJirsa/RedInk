// Read-only search for section-break strings (ASCII and UTF-16LE) in Word's main library, with file offsets.
const fs = require("fs");
const file = "C:/Program Files/Microsoft Office/root/Office16/WWLIB.DLL";
const groups = {
  xml: /^(sectPr|sectPrChange|nextPage|nextColumn|continuous|evenPage|oddPage|titlePg|pgNumType|lnNumType|formProt|noEndnote|paperSrc)$/,
  sprm: /^sprm(SBkc|SFTitlePage|SFPgnRestart|SPgnStart|SCcolumns)[A-Za-z0-9]*$/,
  names: /(Section Break|SectionBreak|BreakSection|InsertBreak|PageBreakInsert|SectionStart)/,
};
const buf = fs.readFileSync(file);
console.log(`${buf.length} bytes`);
const found = {};
for (const [enc, view, step, base] of [["latin1", buf, 1, 0], ["utf16le", buf, 2, 0], ["utf16le", buf.subarray(1), 2, 1]])
  for (const m of view.toString(enc).matchAll(/[\x20-\x7e]{3,120}/g))
    for (const [g, re] of Object.entries(groups))
      if (re.test(m[0])) (found[g] ??= []).push(`${(base + m.index * step).toString()} ${m[0]}`);
for (const [g, s] of Object.entries(found)) console.log(`[${g}] ${s.length}\n  ` + s.slice(0, 60).join("\n  "));
