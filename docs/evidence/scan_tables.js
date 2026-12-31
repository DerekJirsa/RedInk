// Read-only search for table and picture strings (ASCII and UTF-16LE) in Word's main library.
const fs = require("fs");
const buf = fs.readFileSync("C:/Program Files/Microsoft Office/root/Office16/WWLIB.DLL");
const groups = {
  tableXml: /^(tbl|tblPr|tblGrid|gridCol|gridSpan|vMerge|hMerge|tcPr|trPr|tcW|tblW|tblInd|tblBorders|tblCellMar|tblHeader|cantSplit|trHeight|tblLayout|tblStyle|tblLook|TableGrid|Table Grid|insideH|insideV|vAlign|noWrap|tblpPr)$/,
  tableSprm: /^sprmT(Def|DxaLeft|DxaGapHalf|Jc|TableWidth|TableBorders|CellPadding|TableHeader|FCantSplit|DyaRowHeight|Istd|Insert|Delete|Merge|Split)\w*/,
  tableCommands: /^(TableInsertTable|InsertTableDialog|TableInsertRowBelow|TableInsertRowAbove|TableInsertColumnRight|TableDeleteRows|TableDeleteColumns|NextCell|PrevCell|TableSelectCell)$/,
  pictureXml: /^(drawing|inline|anchor|extent|docPr|graphic|graphicData|pic|blip|blipFill|spPr|xfrm|prstGeom|effectExtent|cNvGraphicFramePr|graphicFrameLocks|imagedata|pict|svgBlip|srcRect)$/,
  pictureCommands: /^(InsertPicture|InsertPictureFromFile|PictureInsertFromFile|FormatPicture|PictureReset|WrapInline)$/,
  types: /^(image\/(png|jpeg|gif|bmp|tiff|x-emf|x-wmf|svg\+xml)|\.?(png|jpeg|jpg|emf))$/,
};
const found = {};
for (const t of [buf.toString("latin1"), buf.toString("utf16le"), buf.subarray(1).toString("utf16le")])
  for (const m of t.matchAll(/[\x20-\x7e]{2,60}/g))
    for (const [g, re] of Object.entries(groups))
      if (re.test(m[0])) (found[g] ??= new Set()).add(m[0]);
for (const [g, s] of Object.entries(found)) console.log(`[${g}] ${s.size}: ` + [...s].join(" | "));
