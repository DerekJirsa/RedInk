// Read-only search for alignment, indent and list strings (ASCII and UTF-16LE) in Word's main library.
const fs = require("fs");
const buf = fs.readFileSync("C:/Program Files/Microsoft Office/root/Office16/WWLIB.DLL");
const groups = {
  xml: /^(jc|ind|firstLine|hanging|firstLineChars|leftChars|startChars|mirrorIndents|adjustRightInd|autoSpaceDE|bidi|distribute|both|thaiDistribute|lowKashida|defaultTabStop|numberingDefinitions)$/,
  sprm: /^sprmP(Jc|Dxa|Dxc|FBiDi|IndentIncDec)\w*/,
  commands: /^(LeftPara|CenterPara|RightPara|JustifyPara|DistributePara|Indent|UnIndent|HangingIndent|UnHang|IncreaseIndent|DecreaseIndent|ResetPara|Outdent)$/,
  lists: /^(sprmPIl\w*|numPr|numId|ilvl|abstractNum|abstractNumId|numFmt|lvlText|lvlJc|lvlRestart|lvlOverride|startOverride|multiLevelType|isLgl|suff|numStyleLink|styleLink|decimal|bullet|lowerLetter|upperRoman|lowerRoman|upperLetter|ListParagraph|List Paragraph|FormatBulletDefault|FormatNumberDefault|BulletDefault|NumberDefault|ListIndent|ListOutdent|AutoFormatAsYouTypeApply\w*Lists)$/,
};
const found = {};
for (const t of [buf.toString("latin1"), buf.toString("utf16le"), buf.subarray(1).toString("utf16le")])
  for (const m of t.matchAll(/[\x20-\x7e]{2,60}/g))
    for (const [g, re] of Object.entries(groups))
      if (re.test(m[0])) (found[g] ??= new Set()).add(m[0]);
for (const [g, s] of Object.entries(found)) console.log(`[${g}] ${s.size}: ` + [...s].join(" | "));
