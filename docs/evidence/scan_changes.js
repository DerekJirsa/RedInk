// Read-only search for tracked change, equation and content control strings (ASCII and UTF-16LE) in Word's main library, with file offsets.
const fs = require("fs");
const file = "C:/Program Files/Microsoft Office/root/Office16/WWLIB.DLL";
const groups = {
  changes: /^(ins|del|delText|delInstrText|moveFrom|moveTo|rPrChange|pPrChange|trackRevisions)$/,
  math: /^(oMath|oMathPara|oMathParaPr|sSup|sSub|sSubSup|nary|rad|limLow|limUpp|func|eqArr|mathPr)$/,
  controls: /^(sdt|sdtPr|sdtContent|showingPlcHdr|multiLine|checkbox|checkedState|uncheckedState|comboBox|dropDownList|richText|lock)$/,
  names: /(AcceptAllChanges|RejectAllChanges|TrackRevisions|ShowRevisions|RevisionsPane|EquationInsert|OMathBuildUp|OMathLinearize|ContentControlOnEnter|InsertContentControl)/,
};
const buf = fs.readFileSync(file);
console.log(`${buf.length} bytes`);
const found = {};
for (const [enc, view, step, base] of [["latin1", buf, 1, 0], ["utf16le", buf, 2, 0], ["utf16le", buf.subarray(1), 2, 1]])
  for (const m of view.toString(enc).matchAll(/[\x20-\x7e]{3,120}/g))
    for (const [g, re] of Object.entries(groups))
      if (re.test(m[0])) (found[g] ??= []).push(`${(base + m.index * step).toString()} ${m[0]}`);
for (const [g, s] of Object.entries(found)) console.log(`[${g}] ${s.length}\n  ` + s.slice(0, 60).join("\n  "));
