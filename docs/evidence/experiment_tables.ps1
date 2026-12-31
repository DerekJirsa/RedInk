# How Word makes and lays out tables, and what it writes. Test text only, nothing saved.
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }
function Part($d, $name) {
  $flat = [xml]$d.Content.WordOpenXML
  ($flat.package.part | Where-Object { $_.name -eq $name }).xmlData.InnerXml -replace ' xmlns:\w+="[^"]*"', '' -replace ' w(14|15|16\w*)?:(rsid\w*|paraId|textId)="[^"]*"', ''
}
function Body($d) { $x = Part $d '/word/document.xml'; $x.Substring($x.IndexOf('<w:body')) }
function At($d, $pos) {
  $d.Range($pos, $pos).Select()
  "x=$($word.Selection.Information(5)) y=$($word.Selection.Information(6)) page=$($word.Selection.Information(3))"
}
function Plain() {
  $d = $word.Documents.Add()
  $d.PageSetup.PageWidth = 612; $d.PageSetup.PageHeight = 792
  $d.PageSetup.LeftMargin = 72; $d.PageSetup.RightMargin = 72; $d.PageSetup.TopMargin = 72; $d.PageSetup.BottomMargin = 72
  $d.Content.Font.Name = 'Arial'; $d.Content.Font.Size = 11
  $pf = $d.Content.ParagraphFormat; $pf.SpaceAfter = 0; $pf.LineSpacingRule = 0
  $word.ActiveWindow.View.Type = 3
  $d
}
try {
  $word.Visible = $true; $word.DisplayAlerts = 0

  "=== 1. A 3 x 3 table as the Insert Table button makes it"
  $d = Plain; $s = $word.Selection
  $s.TypeText("before"); $s.TypeParagraph()
  $t = $d.Tables.Add($s.Range, 3, 3, 1, 0)
  "style=$($t.Style.NameLocal) columns: $(($t.Columns | ForEach-Object Width) -join ', ')"
  "padding left=$($t.LeftPadding) right=$($t.RightPadding) top=$($t.TopPadding) bottom=$($t.BottomPadding)"
  $t.Cell(1,1).Range.Text = 'one'
  $t.Cell(1,2).Range.Text = 'two words that are long enough to wrap onto a second line in this cell'
  $t.Cell(1,3).Range.Text = 'three'
  $t.Cell(2,1).Range.Text = "a`rsecond paragraph`rthird"
  $t.Cell(3,3).Range.Text = 'last'
  $d.Repaginate()
  foreach ($r in 1..3) { foreach ($c in 1..3) { "cell($r,$c) start: $(At $d $t.Cell($r,$c).Range.Start)" } }
  "after the table: $(At $d $t.Range.End)"
  Body $d
  $sx = Part $d '/word/styles.xml'
  [regex]::Match($sx, '<w:style [^>]*w:styleId="TableGrid".*?</w:style>').Value
  [regex]::Match($sx, '<w:style [^>]*w:styleId="TableNormal".*?</w:style>').Value

  "=== 2. Tab in the last cell, and Enter and typing in a cell"
  $t.Cell(3,3).Range.Select(); $s.Collapse(0); $s.MoveLeft(1, 1) | Out-Null
  "rows before: $($t.Rows.Count)"
  $s.MoveRight(12) | Out-Null   # wdCell, what Tab does
  "rows after moving a cell past the last: $($t.Rows.Count)"
  $d.Close([ref]0)

  "=== 3. A tall row at a page break, and a repeated header row"
  $d = Plain; $s = $word.Selection
  foreach ($i in 1..46) { $s.TypeText("line $i"); $s.TypeParagraph() }
  $t = $d.Tables.Add($s.Range, 4, 2, 1, 0)
  foreach ($r in 1..4) { $t.Cell($r,1).Range.Text = "row $r`rr$r second`rr$r third`rr$r fourth" }
  $d.Repaginate()
  foreach ($r in 1..4) { $p = $t.Cell($r,1).Range.Paragraphs; "row $r first: $(At $d $p.First.Range.Start) | last: $(At $d $p.Last.Range.Start)" }
  "allow break across pages: $($t.Rows.AllowBreakAcrossPages)"
  $d.Close([ref]0)

  "=== 4. Widths when text is wider than a cell, and a long word"
  $d = Plain; $s = $word.Selection
  $t = $d.Tables.Add($s.Range, 1, 4, 1, 0)
  "columns: $(($t.Columns | ForEach-Object Width) -join ', ')"
  $t.Cell(1,1).Range.Text = 'x' * 40
  $d.Repaginate()
  "columns after a long word: $(($t.Columns | ForEach-Object Width) -join ', ') autofit=$($t.AllowAutoFit)"
  "cell 2 starts: $(At $d $t.Cell(1,2).Range.Start)"
  $d.Close([ref]0)
} finally {
  $word.Quit([ref]0)
  [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
