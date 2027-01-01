// Read-only search for the commands of the Review tab in Word's main library, with file offsets.
const fs = require("fs");
const file = "C:/Program Files/Microsoft Office/root/Office16/WWLIB.DLL";
const re = /^(AcceptAll|AcceptChange|AcceptOrReject|RejectAll|RejectChange|NextChange|PreviousChange|NextChangeOrComment|PreviousChangeOrComment|NextComment|PreviousComment|ToolsRevisionMarksToggle|ReviewTrack|ShowAnnotations|ToolsWordCount|DeleteAnnotation|trackRevisions$)\w*/;
const buf = fs.readFileSync(file);
const found = [];
for (const [enc, view, step, base] of [["latin1", buf, 1, 0], ["utf16le", buf, 2, 0], ["utf16le", buf.subarray(1), 2, 1]])
  for (const m of view.toString(enc).matchAll(/[\x20-\x7e]{3,80}/g))
    if (re.test(m[0])) found.push([base + m.index * step, m[0]]);
console.log(found.sort((a, b) => a[0] - b[0]).map(x => x.join(" ")).join("\n"));
