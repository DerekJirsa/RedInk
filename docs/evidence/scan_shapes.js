// Read-only search for the shape names and commands Word's libraries hold.
const fs = require("fs");
const dir = "C:/Program Files/Microsoft Office/root/Office16/";
const re = /^(flowChart\w+|\w+Callout\w*|\w+Arrow\w*|star\d+|math[A-Z]\w+|ellipseRibbon\d?|ShapesInsertGallery|InsertShapes\w*|ShapeFill\w*|ShapeOutline\w*|DrawingCanvas\w*|ShapeStylesGallery)$/;
for (const name of ["WWLIB.DLL"]) {
  const buf = fs.readFileSync(dir + name);
  const found = new Set();
  for (const [enc, view] of [["latin1", buf], ["utf16le", buf], ["utf16le", buf.subarray(1)]])
    for (const m of view.toString(enc).matchAll(/[\x20-\x7e]{4,40}/g)) if (re.test(m[0])) found.add(m[0]);
  console.log(name, found.size, [...found].sort().join(" "));
}
