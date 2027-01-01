// Read-only search for the tab stop commands and properties in Word's main library, with file offsets.
const fs = require("fs");
const file = "C:/Program Files/Microsoft Office/root/Office16/WWLIB.DLL";
const re = /^(FormatTabs|TabStops?\b|defaultTabStop$|tabs$|ptab$|sprmP(ChgTabs|ChgTabsPapx|DxaTab)\w*|sprmDyaDefaultTab\w*|sprmD?xaTabDefault\w*|FormatDefineStyleTabs|RulerTab\w*|BarTab\w*)/i;
const buf = fs.readFileSync(file);
const found = new Map();
for (const [enc, view, step, base] of [["latin1", buf, 1, 0], ["utf16le", buf, 2, 0], ["utf16le", buf.subarray(1), 2, 1]])
  for (const m of view.toString(enc).matchAll(/[\x20-\x7e]{3,60}/g))
    if (re.test(m[0]) && !found.has(m[0])) found.set(m[0], base + m.index * step);
console.log([...found].sort((a, b) => a[1] - b[1]).map(([s, at]) => at + " " + s).join("\n"));
