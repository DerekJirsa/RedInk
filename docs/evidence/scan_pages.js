// Read-only search for pagination strings (ASCII and UTF-16LE) in Word's main library.
const fs = require("fs");
const buf = fs.readFileSync("C:/Program Files/Microsoft Office/root/Office16/WWLIB.DLL");
const groups = {
  xml: /^(pgSz|pgMar|pageBreakBefore|widowControl|keepNext|keepLines|lastRenderedPageBreak|sectPr)$/,
  sprm: /^sprm[PS](F?Widow|F?Keep|F?PageBreak|XaPage|YaPage|Dya|Dxa)\w*/i,
  layout: /(widow|orphan|repaginat|background pagination|page ?break)/i,
};
const found = {};
for (const t of [buf.toString("latin1"), buf.toString("utf16le"), buf.subarray(1).toString("utf16le")])
  for (const m of t.matchAll(/[\x20-\x7e]{4,120}/g))
    for (const [g, re] of Object.entries(groups))
      if (re.test(m[0])) (found[g] ??= new Set()).add(m[0]);
for (const [g, s] of Object.entries(found)) console.log(`[${g}] ${s.size}: ` + [...s].slice(0, 30).join(" | "));
