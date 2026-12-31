// Read-only search for header, footer and page number strings (ASCII and UTF-16LE) in Word's libraries.
const fs = require("fs");
const root = "C:/Program Files/Microsoft Office/root/Office16/";
const groups = {
  xml: /^(headerReference|footerReference|titlePg|evenAndOddHeaders|pgNumType|fldSimple|fldChar|instrText|hdr|ftr|pgMar|chapStyle)$/,
  sprm: /^sprmS(DyaHdrTop|DyaHdrBottom|FTitlePage|PgnStart\w*|FPgnRestart|NfcPgn|GprfIhdt)$/,
  fields: /^(PAGE|NUMPAGES|SECTIONPAGES|SECTION)$/,
  parts: /(relationships\/(header|footer)$|wordprocessingml\.(header|footer)\+xml)/,
};
for (const name of ["WWLIB.DLL"]) {
  const buf = fs.readFileSync(root + name);
  const found = {};
  for (const t of [buf.toString("latin1"), buf.toString("utf16le"), buf.subarray(1).toString("utf16le")])
    for (const m of t.matchAll(/[\x20-\x7e]{3,120}/g))
      for (const [g, re] of Object.entries(groups))
        if (re.test(m[0])) (found[g] ??= new Set()).add(m[0]);
  console.log(`== ${name} (${buf.length} bytes)`);
  for (const [g, s] of Object.entries(found)) console.log(`[${g}] ${s.size}: ` + [...s].slice(0, 70).join(" | "));
}
