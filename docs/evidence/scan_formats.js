// Read-only search for character and paragraph formatting strings (ASCII and UTF-16LE) in Word's libraries.
const fs = require("fs");
const root = "C:/Program Files/Microsoft Office/root/Office16/";
const groups = {
  run: /^(strike|dstrike|vertAlign|smallCaps|caps|spacing|position|shd|superscript|subscript|vanish)$/,
  underline: /^(words|double|thick|dotted|dottedHeavy|dash|dashedHeavy|dashLong|dotDash|dotDotDash|wave|wavyHeavy|wavyDouble)$/,
  paragraph: /^(pBdr|between|bar|shd|framePr)$/,
  sprm: /^sprm(C(FStrike|FDStrike|Iss|FSmallCaps|FCaps|DxaSpace|HpsPos|Kul|Shd\w*)|P(Brc\w*|Shd\w*))$/,
};
for (const name of ["WWLIB.DLL"]) {
  const buf = fs.readFileSync(root + name);
  const found = {};
  for (const t of [buf.toString("latin1"), buf.toString("utf16le"), buf.subarray(1).toString("utf16le")])
    for (const m of t.matchAll(/[\x20-\x7e]{3,120}/g))
      for (const [g, re] of Object.entries(groups))
        if (re.test(m[0])) (found[g] ??= new Set()).add(m[0]);
  console.log(`== ${name} (${buf.length} bytes)`);
  for (const [g, s] of Object.entries(found)) console.log(`[${g}] ${s.size}: ` + [...s].slice(0, 80).join(" | "));
}
