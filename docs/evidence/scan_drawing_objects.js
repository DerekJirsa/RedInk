// Read-only search for the names Word's libraries hold for text boxes, WordArt, SmartArt,
// charts, icons and turning.
const fs = require("fs");
const dir = "C:/Program Files/Microsoft Office/root/Office16/";
const re = /^(TextBox\w*|\w*WordArt\w*|SmartArt\w*|Chart(Insert|Type|Style|Element)\w*|InsertChart\w*|Icons?Insert\w*|InsertIcons?\w*|\w*Rotat\w+|text(Arch|Wave|Circle|Button|Inflate|Deflate|NoShape|Plain)\w*|urn:microsoft\.com\/office\/officeart\/\S+)$/;
for (const name of ["WWLIB.DLL"]) {
  const buf = fs.readFileSync(dir + name);
  const found = new Set();
  for (const [enc, view] of [["latin1", buf], ["utf16le", buf], ["utf16le", buf.subarray(1)]])
    for (const m of view.toString(enc).matchAll(/[\x20-\x7e]{4,80}/g)) if (re.test(m[0])) found.add(m[0]);
  console.log(name, found.size, [...found].sort().join(" "));
}
