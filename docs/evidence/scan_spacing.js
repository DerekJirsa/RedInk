// Read-only search for line and paragraph spacing strings (ASCII and UTF-16LE) in Word's main library.
const fs = require("fs");
const buf = fs.readFileSync("C:/Program Files/Microsoft Office/root/Office16/WWLIB.DLL");
const groups = {
  sprm: /^sprmP(Dya\w+|F?ContextualSpacing|FDya\w+Auto)$/,
  commands: /^(SpacePara1|SpacePara15|SpacePara2|SpacePara115|LineSpacing\w*|OpenOrCloseUpPara|OpenUpPara|CloseUpPara|AddSpaceBefore\w*|AddSpaceAfter\w*|RemoveSpace\w*|FormatParagraph|ParagraphSpacing\w*|FormatFont)$/,
  xml: /^(spacing|lineRule|beforeLines|afterLines|beforeAutospacing|afterAutospacing|contextualSpacing|exact|atLeast)$/,
};
const found = {};
for (const [enc, t, shift] of [["ascii", buf.toString("latin1"), 0], ["utf16", buf.toString("utf16le"), 0], ["utf16", buf.subarray(1).toString("utf16le"), 1]])
  for (const m of t.matchAll(/[\x20-\x7e]{2,60}/g))
    for (const [g, re] of Object.entries(groups))
      if (re.test(m[0])) (found[g] ??= new Map()).set(m[0], enc === "ascii" ? m.index : m.index * 2 + shift);
for (const [g, s] of Object.entries(found)) console.log(`[${g}] ${s.size}: ` + [...s].map(([n, o]) => `${n}@${o}`).join(" | "));
