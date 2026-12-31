// Read-only search for style and font-size strings (ASCII and UTF-16LE) in Word's main library.
const fs = require("fs");
const buf = fs.readFileSync("C:/Program Files/Microsoft Office/root/Office16/WWLIB.DLL");
const groups = {
  xml: /^(pStyle|rStyle|basedOn|docDefaults|rPrDefault|pPrDefault|latentStyles|outlineLvl|contextualSpacing|spacing|szCs|styleId|qFormat|stylesWithEffects|uiPriority)$/,
  sprm: /^sprm(PIstd|CIstd|CHps|PDya)\w*/,
  names: /^(heading \d|Heading \d|Normal|Title|Subtitle|GrowFont|ShrinkFont|GrowFontOnePoint|ShrinkFontOnePoint|ApplyHeading\d|NormalStyle)$/,
};
const found = {};
for (const t of [buf.toString("latin1"), buf.toString("utf16le"), buf.subarray(1).toString("utf16le")])
  for (const m of t.matchAll(/[\x20-\x7e]{3,60}/g))
    for (const [g, re] of Object.entries(groups))
      if (re.test(m[0])) (found[g] ??= new Set()).add(m[0]);
for (const [g, s] of Object.entries(found)) console.log(`[${g}] ${s.size}: ` + [...s].join(" | "));
