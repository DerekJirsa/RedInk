// Read-only search for the footnote editing commands and properties in Word's main library, with file offsets.
const fs = require("fs");
const file = "C:/Program Files/Microsoft Office/root/Office16/WWLIB.DLL";
const groups = {
  commands: /(Footnote|Endnote|NoteNow|NoteOptions|NextNote|PreviousNote)/,
  sprms: /^sprm[CPS].*(Ftn|Edn|Nfc|Rnc)/i,
};
const buf = fs.readFileSync(file);
console.log(`${buf.length} bytes`);
const found = {};
for (const [enc, view, step, base] of [["latin1", buf, 1, 0], ["utf16le", buf, 2, 0], ["utf16le", buf.subarray(1), 2, 1]])
  for (const m of view.toString(enc).matchAll(/[\x20-\x7e]{3,80}/g))
    for (const [g, re] of Object.entries(groups))
      if (re.test(m[0])) (found[g] ??= []).push([base + m.index * step, m[0]]);
for (const [g, s] of Object.entries(found)) console.log(`[${g}] ${s.length}\n  ` + s.map(x => x.join(" ")).join("\n  "));
