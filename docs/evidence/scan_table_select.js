// Read-only search of Word's main library for the commands that size, select, delete and move a table.
const fs = require("fs");
const buf = fs.readFileSync("C:/Program Files/Microsoft Office/root/Office16/WWLIB.DLL");
const re = /^(Table(Insert|Delete|Select|Move|Draw)\w*|InsertTable\w*|\w*TableMove\w*|Move(Up|Down)\w*Table\w*)$/;
const found = new Set();
for (const t of [buf.toString("latin1"), buf.toString("utf16le"), buf.subarray(1).toString("utf16le")])
  for (const m of t.matchAll(/[\x20-\x7e]{2,60}/g)) if (re.test(m[0])) found.add(m[0]);
console.log([...found].sort().join(" | "));
