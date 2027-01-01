# Where Word puts table rows when a row has a height, and beside a vertically merged cell.
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }
function New-Grid() {
  $d = $word.Documents.Add()
  $d.PageSetup.PageWidth = 612; $d.PageSetup.PageHeight = 792; $d.PageSetup.TopMargin = 72
  $d.Content.Font.Name = 'Arial'; $d.Content.Font.Size = 11
  $pf = $d.Content.ParagraphFormat; $pf.SpaceAfter = 0; $pf.LineSpacingRule = 0
  $word.ActiveWindow.View.Type = 3
  $t = $d.Tables.Add($d.Range(0, 0), 3, 2, 1, 0)
  foreach ($r in 1..3) { foreach ($c in 1..2) { $t.Cell($r, $c).Range.Text = "r$r c$c" } }
  $d, $t
}
function Y($d, $pos) { $d.Range($pos, $pos).Select(); $word.Selection.Information(6) }
function Rows($d, $t, $what) {
  $d.Repaginate()
  "=== $what"
  "  column 2 text y: $((1..3 | ForEach-Object { Y $d $t.Cell($_, 2).Range.Start }) -join ', ')  after table: $(Y $d $t.Range.End)"
}
try {
  $word.Visible = $true; $word.DisplayAlerts = 0
  $d, $t = New-Grid; Rows $d $t "plain"; $d.Close([ref]0)
  $d, $t = New-Grid; $t.Rows(2).Height = 40; Rows $d $t "row 2 at least 40"; $d.Close([ref]0)
  $d, $t = New-Grid; $t.Rows(2).Height = 8; $t.Rows(2).HeightRule = 2; Rows $d $t "row 2 exactly 8"; $d.Close([ref]0)
  $d, $t = New-Grid
  $t.Cell(1,1).Merge($t.Cell(3,1))
  $t.Cell(1,1).Range.Text = "a`rb`rc`rd`re`rf"
  $d.Repaginate()
  "=== six lines in a cell merged over three rows"
  "  column 2 text y: $((1..3 | ForEach-Object { Y $d $t.Cell($_, 2).Range.Start }) -join ', ')  after table: $(Y $d $t.Range.End)"
  $p = $t.Cell(1,1).Range.Paragraphs
  "  merged text y: $((1..$p.Count | ForEach-Object { Y $d $p.Item($_).Range.Start }) -join ', ')"
  $d.Close([ref]0)
} finally {
  $word.Quit([ref]0)
  [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
