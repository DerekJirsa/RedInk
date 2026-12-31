// Read-only search for page setup strings (ASCII and UTF-16LE) in Word's libraries.
const fs = require("fs");
const root = "C:/Program Files/Microsoft Office/root/Office16/";
const groups = {
  xml: /^(pgSz|pgMar|orient|landscape|portrait|gutter|mirrorMargins|gutterAtTop|pgBorders|printerSettings|vAlign|textDirection)$/,
  sprm: /^sprmS(XaPage|YaPage|BOrientation|DxaLeft|DxaRight|DyaTop|DyaBottom|DzaGutter|DyaHdrTop|DyaHdrBottom|DmPaperReq)$/,
  controls: /^(Page(Margins|Orientation|Size|Setup)[A-Za-z]*|FilePageSetup)$/,
  presets: /^(Normal|Narrow|Moderate|Wide|Mirrored|Custom Margins\.*|Office 2003 Default)$/,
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
