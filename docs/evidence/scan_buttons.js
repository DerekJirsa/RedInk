// Read-only search for the command names behind the Home tab's strikethrough, script, border and
// shading buttons (ASCII and UTF-16LE), with file offsets.
const fs = require("fs");
const root = "C:/Program Files/Microsoft Office/root/Office16/";
const groups = {
  commands: /^(Strikethrough|Subscript|Superscript|DoubleStrikethrough|ShadingColorPicker|BordersSelectionGallery|BorderBottom|BorderTop|BorderLeft|BorderRight|BorderNone|BordersAll|BorderOutside|BorderInside|BordersShadingDialog|BorderBottomNoToggle|FormatBordersAndShading)$/,
  binary: /\bsprm(CFStrike|CFDStrike|CIss|CShd|PShd|PBrcTop|PBrcBottom|PBrcBetween|CBrc)\b/,
};
for (const f of ["WWLIB.DLL"]) {
  const buf = fs.readFileSync(root + f);
  console.log(`=== ${f} ${buf.length} bytes`);
  const found = {};
  for (const [enc, view, step, base] of [["latin1", buf, 1, 0], ["utf16le", buf, 2, 0], ["utf16le", buf.subarray(1), 2, 1]])
    for (const m of view.toString(enc).matchAll(/[\x20-\x7e]{3,120}/g))
      for (const [g, re] of Object.entries(groups))
        if (re.test(m[0])) (found[g] ??= []).push(`${base + m.index * step} ${enc} ${m[0].slice(0, 80)}`);
  for (const [g, s] of Object.entries(found)) console.log(`  [${g}] ${s.length}\n    ` + s.slice(0, 40).join("\n    "));
}
