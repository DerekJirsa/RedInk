// Read-only search for the list commands and names Word's libraries hold.
const fs = require("fs");
const dir = "C:/Program Files/Microsoft Office/root/Office16/";
const re = /^(\w*(Numbering|Bullet|MultilevelList|ListLevel|ListStyle|OutlineNumber|ListTemplate)\w*|startOverride|lvlOverride|lvlRestart|multiLevelType|numPicBullet|lvlPicBulletId|numStyleLink|styleLink|nsid|tmpl|hybridMultilevel|singleLevel|multilevel)$/;
for (const name of ["WWLIB.DLL"]) {
  const buf = fs.readFileSync(dir + name);
  const found = new Set();
  for (const [enc, view] of [["latin1", buf], ["utf16le", buf], ["utf16le", buf.subarray(1)]])
    for (const m of view.toString(enc).matchAll(/[\x20-\x7e]{4,50}/g)) if (re.test(m[0])) found.add(m[0]);
  console.log(name, found.size, [...found].sort().join(" "));
}
