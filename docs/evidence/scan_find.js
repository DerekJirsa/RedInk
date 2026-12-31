// Read-only search for find-and-replace strings (ASCII and UTF-16LE) in Word's libraries.
const fs = require("fs");
const root = "C:/Program Files/Microsoft Office/root/Office16/";
const groups = {
  findNames: /^(Find|Replacement|MatchCase|MatchWholeWord|MatchWildcards|MatchSoundsLike|MatchAllWordForms|MatchPrefix|MatchSuffix|IgnorePunct|IgnoreSpace|MatchFuzzy|MatchByte|MatchKashida|MatchDiacritics|Forward|Wrap|ReplaceWith|Replace)$/,
  findCode: /(FindReplace|FindNext|ReplaceAll|FRRep|FindBar|DocFind|FindInDoc|NavPane.*Find|Search.*Highlight|wdFind|wdReplace)/i,
  matching: /^(FindNLSString\w*|CompareString\w*|LCMapString\w*|FindStringOrdinal)$/,
  messages: /(finished searching|reached the (end|beginning)|replacements?\b.*made|was not found|couldn.t find|Find what|Replace with)/i,
};
for (const name of ["WWLIB.DLL", "1033/WWINTL.DLL"]) {
  const buf = fs.readFileSync(root + name);
  const found = {};
  for (const t of [buf.toString("latin1"), buf.toString("utf16le"), buf.subarray(1).toString("utf16le")])
    for (const m of t.matchAll(/[\x20-\x7e]{3,120}/g))
      for (const [g, re] of Object.entries(groups))
        if (re.test(m[0])) (found[g] ??= new Set()).add(m[0]);
  console.log(`== ${name} (${buf.length} bytes)`);
  for (const [g, s] of Object.entries(found)) console.log(`[${g}] ${s.size}: ` + [...s].slice(0, 70).join(" | "));
}
