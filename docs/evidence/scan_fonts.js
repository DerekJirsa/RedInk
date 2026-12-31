// Read-only search for font strings (ASCII and UTF-16LE) in Word's main library.
const fs = require("fs");
const buf = fs.readFileSync("C:/Program Files/Microsoft Office/root/Office16/WWLIB.DLL");
const groups = {
  fontXml: /^(rFonts|ascii|hAnsi|cs|eastAsia|asciiTheme|hAnsiTheme|cstheme|eastAsiaTheme|hint|fontTable|altName|panose1|charset|family|pitch|embedRegular|embedBold|majorFont|minorFont|latin|fontScheme|majorHAnsi|minorHAnsi|majorAscii|minorAscii|w14:ligatures|ligatures|kern)$/,
  fontSprm: /^sprmC(RgFtc\d|FtcBi|HpsKern|Ftc\w*|Hps\w*)$/,
  fontNames: /^(Aptos|Aptos Display|Calibri|Calibri Light|Cambria|Times New Roman|Arial|MS Mincho|Segoe UI)$/,
  substitution: /(FontSubstitut|SubstituteFont|FontFallback|DefaultFont)/i,
};
const found = {};
for (const t of [buf.toString("latin1"), buf.toString("utf16le"), buf.subarray(1).toString("utf16le")])
  for (const m of t.matchAll(/[\x20-\x7e]{2,60}/g))
    for (const [g, re] of Object.entries(groups))
      if (re.test(m[0])) (found[g] ??= new Set()).add(m[0]);
for (const [g, s] of Object.entries(found)) console.log(`[${g}] ${s.size}: ` + [...s].join(" | "));
