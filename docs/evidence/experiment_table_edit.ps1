# What Word writes when a table is edited: merging, splitting, column and row sizes,
# inserting above and to the left. Test text only, nothing saved.
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }
function Table-Xml($d) {
  $flat = [xml]$d.Content.WordOpenXML
  $x = ($flat.package.part | Where-Object { $_.name -eq '/word/document.xml' }).xmlData.InnerXml -replace ' xmlns:\w+="[^"]*"', '' -replace ' w(14|15|16\w*)?:(rsid\w*|paraId|textId)="[^"]*"', ''
  [regex]::Match($x, '<w:tbl>.*</w:tbl>').Value
}
function New-Grid() {
  $d = $word.Documents.Add()
  $d.PageSetup.PageWidth = 612; $d.PageSetup.LeftMargin = 72; $d.PageSetup.RightMargin = 72
  $t = $d.Tables.Add($d.Range(0, 0), 3, 3, 1, 0)
  foreach ($r in 1..3) { foreach ($c in 1..3) { $t.Cell($r, $c).Range.Text = "r$r c$c" } }
  $d, $t
}
function Show($d, $what) { "=== $what"; Table-Xml $d; $d.Close([ref]0) }
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  $d, $t = New-Grid; $t.Cell(1,1).Merge($t.Cell(1,2)); Show $d "merge two cells in a row"
  $d, $t = New-Grid; $t.Cell(1,1).Merge($t.Cell(2,1)); Show $d "merge two cells in a column"
  $d, $t = New-Grid; $t.Cell(1,1).Merge($t.Cell(2,2)); Show $d "merge a 2 x 2 block"
  $d, $t = New-Grid; $t.Cell(2,2).Split(1, 2); Show $d "split one cell into two columns"
  $d, $t = New-Grid; $t.Cell(2,2).Split(2, 1); Show $d "split one cell into two rows"
  $d, $t = New-Grid; $t.Cell(1,1).Merge($t.Cell(1,2)); $t.Cell(1,1).Split(1, 2); Show $d "split a merged cell back"
  $d, $t = New-Grid; $t.Columns(1).SetWidth(100, 2); Show $d "first column narrowed to 100 pt, as dragging its right border"
  $d, $t = New-Grid; $t.Columns(3).SetWidth(100, 0); Show $d "last column narrowed to 100 pt, as dragging the table's right edge"
  $d, $t = New-Grid; $t.Rows(2).Height = 40; Show $d "row 2 dragged to 40 pt high"
  $d, $t = New-Grid; $t.Cell(2,2).Select(); $word.Selection.InsertRowsAbove(1); Show $d "insert a row above row 2"
  $d, $t = New-Grid; $t.Cell(2,2).Select(); $word.Selection.InsertColumns(); Show $d "insert a column left of column 2"
  $d, $t = New-Grid; $t.Cell(1,1).Merge($t.Cell(1,2)); $t.Cell(2,3).Select(); $word.Selection.Columns.Delete(); Show $d "delete column 3 under a merged cell"
  $d, $t = New-Grid; $t.Cell(1,1).Merge($t.Cell(1,2)); $t.Cell(2,2).Select(); $word.Selection.Columns.Delete(); Show $d "delete column 2, under half of a merged cell"
} finally {
  $word.Quit([ref]0)
  [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
