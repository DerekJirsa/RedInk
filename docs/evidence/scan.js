// Read-only search for .docx-related strings (ASCII and UTF-16LE) in Office binaries.
const fs = require("fs");
const root = "C:/Program Files/Microsoft Office/root/";
const files = ["Office16/WINWORD.EXE", "Office16/WWLIB.DLL", "Office16/EXP_PDF.DLL",
  "vfs/ProgramFilesCommonX64/Microsoft Shared/OFFICE16/MSO.DLL",
  "Office16/Mso20win32client.dll", "Office16/Mso30win32client.dll", "Office16/Mso98win32client.dll"];
const groups = {
  parts: /word\/(document|styles|settings)|\/word\/|\[Content_Types\]|_rels\/|document\.xml/i,
  schema: /schemas\.openxmlformats\.org\/(wordprocessingml|package)/i,
  open: /\.doc[xm]\b|wordcnv|PDFREFLOW|compatibility mode|ProtectedView|Protected View/i,
  save: /AutoRecover|AutoSave|\.asd\b|\.wbk\b|ReplaceFile|~WRD|~WRL|SaveAs2?\b/,
  export: /ExportAsFixedFormat|EXP_PDF|EXP_XPS|FixedFormat/i,
  classes: /^\.\?AV.*(Docx|Oox|OOXml|OpcPackage|ZipArchive|XmlImport|XmlExport|PdfExport|FixedFormat)/i,
};
for (const f of files) {
  let buf;
  try { buf = fs.readFileSync(root + f); } catch { console.log("MISSING", f); continue; }
  const found = {};
  const texts = [buf.toString("latin1"), buf.toString("utf16le"), buf.subarray(1).toString("utf16le")];
  for (const t of texts)
    for (const m of t.matchAll(/[\x20-\x7e]{4,200}/g))
      for (const [g, re] of Object.entries(groups))
        if (re.test(m[0])) (found[g] ??= new Set()).add(m[0]);
  console.log("\n=== " + f);
  for (const [g, s] of Object.entries(found))
    console.log(`  [${g}] ${s.size}: ` + [...s].slice(0, 14).map(x => x.slice(0, 100)).join(" | "));
}
