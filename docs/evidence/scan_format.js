// Read-only search for character-formatting strings (ASCII and UTF-16LE) in Word binaries.
const fs = require("fs");
const root = "C:/Program Files/Microsoft Office/root/Office16/";
const groups = {
  // names of run-property elements and toggles
  xml: /^(rPr|rStyle|rFonts|bCs|iCs|szCs|vertAlign|rPrChange|dstrike|smallCaps)$|<w:(b|i|u|rPr)\b|w:rPr/,
  commands: /^(Bold|Italic|Underline|ToggleBold|ToggleItalic|WordUnderline|DoubleUnderline|ResetChar|FormatFont|GrowFont|ShrinkFont)(Run)?$/i,
  runs: /\b(CHPX?|chpx|FKP|sprmC\w+|run properties|formatting run)\b/i,
  fonts: /^(Aptos|Calibri|Times New Roman)$/,
};
for (const f of ["WWLIB.DLL"]) {
  const buf = fs.readFileSync(root + f);
  const found = {};
  for (const t of [buf.toString("latin1"), buf.toString("utf16le"), buf.subarray(1).toString("utf16le")])
    for (const m of t.matchAll(/[\x20-\x7e]{1,200}/g))
      for (const [g, re] of Object.entries(groups))
        if (re.test(m[0])) (found[g] ??= new Set()).add(m[0]);
  console.log("=== " + f);
  for (const [g, s] of Object.entries(found))
    console.log(`  [${g}] ${s.size}: ` + [...s].slice(0, 40).map(x => x.slice(0, 80)).join(" | "));
}
