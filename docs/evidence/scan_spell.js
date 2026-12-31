// Read-only search for spelling strings (ASCII and UTF-16LE) in Word's libraries.
const fs = require("fs");
const root = "C:/Program Files/Microsoft Office/root/Office16/";
const groups = {
  xml: /^(proofErr|spellStart|spellEnd|gramStart|gramEnd|noProof|proofState|hideSpellingErrors|lang)$/,
  windows: /^(ISpellChecker\w*|SpellCheck\w*\.dll|msspell\w*)/i,
  proofing: /^(mssp\w*|msspell\w*|CUSTOM\.DIC|RoamingCustom\.dic|SpellerEngine\w*)/i,
  menu: /^(&?Ignore( All| Once)?|&?Add to Dictionary|No Spelling Suggestions|\(no spelling suggestions\)|Delete Repeated Word)$/i,
};
for (const name of ["WWLIB.DLL", "msproof7.dll"]) {
  const buf = fs.readFileSync(root + name);
  const found = {};
  for (const t of [buf.toString("latin1"), buf.toString("utf16le"), buf.subarray(1).toString("utf16le")])
    for (const m of t.matchAll(/[\x20-\x7e]{3,120}/g))
      for (const [g, re] of Object.entries(groups))
        if (re.test(m[0])) (found[g] ??= new Set()).add(m[0]);
  console.log(`== ${name} (${buf.length} bytes)`);
  for (const [g, s] of Object.entries(found)) console.log(`[${g}] ${s.size}: ` + [...s].slice(0, 40).join(" | "));
}
