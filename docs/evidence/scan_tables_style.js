// Read-only search for table style strings (ASCII and UTF-16LE) in Word's main library, with file offsets.
const fs = require("fs");
const file = "C:/Program Files/Microsoft Office/root/Office16/WWLIB.DLL";
const groups = {
  elements: /^(tblStyle|tblStylePr|tblLook|tblStyleRowBandSize|tblStyleColBandSize|cnfStyle|tblBorders|tcBorders|tblCellMar|tblInd|firstRow|lastRow|firstColumn|lastColumn|noHBand|noVBand)$/,
  regions: /^(wholeTable|firstCol|lastCol|band1Vert|band2Vert|band1Horz|band2Horz|neCell|nwCell|seCell|swCell)$/,
  names: /(TableStyle|TableAutoFormat|ApplyStyleHeadingRows|ApplyStyleFirstColumn|ApplyStyleRowBands)/,
};
const buf = fs.readFileSync(file);
console.log(`${buf.length} bytes`);
const found = {};
for (const [enc, view, step, base] of [["latin1", buf, 1, 0], ["utf16le", buf, 2, 0], ["utf16le", buf.subarray(1), 2, 1]])
  for (const m of view.toString(enc).matchAll(/[\x20-\x7e]{3,120}/g))
    for (const [g, re] of Object.entries(groups))
      if (re.test(m[0])) (found[g] ??= []).push(`${(base + m.index * step).toString()} ${m[0]}`);
for (const [g, s] of Object.entries(found)) console.log(`[${g}] ${s.length}\n  ` + s.slice(0, 60).join("\n  "));
