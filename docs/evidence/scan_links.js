// Read-only search for colour, highlight and hyperlink strings (ASCII and UTF-16LE) in Word's libraries.
const fs = require("fs");
const root = "C:/Program Files/Microsoft Office/root/Office16/";
const groups = {
  xml: /^(highlight|themeColor|themeTint|themeShade|hyperlink|tooltip|tgtFrame|docLocation|anchor|bookmarkStart|bookmarkEnd|history|TargetMode|External)$/,
  style: /^(Hyperlink|FollowedHyperlink|hlink|folHlink)$/,
  sprm: /^sprmC(Ico|Cv|Highlight|Shd\w*|FData|Istd|HressiOld)$/,
  fields: /^(HYPERLINK|INCLUDEPICTURE)$/,
  links: /(relationships\/hyperlink$|^Hlink\w+|^(https?|mailto|ftp|file):\/*$|^www\.$)/,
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
