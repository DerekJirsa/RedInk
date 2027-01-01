# What Word does to a table's widths when the page changes. Test text only, nothing saved.
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }

# A portrait page with one-inch margins (468 pt of text) and a 2 x 3 table.
function Make($auto = $true) {
  $d = $word.Documents.Add()
  $d.PageSetup.PageWidth = 612; $d.PageSetup.PageHeight = 792
  foreach ($m in 'LeftMargin','RightMargin','TopMargin','BottomMargin') { $d.PageSetup.$m = 72 }
  $d.Content.Text = "before`r`rafter"
  $t = $d.Tables.Add($d.Paragraphs.Item(2).Range, 2, 3)
  $t.Borders.Enable = 1
  $t.AllowAutoFit = $auto
  $word.ActiveWindow.View.Type = 3
  $d
}
function Xml($d) {
  $flat = [xml]$d.Content.WordOpenXML
  $x = ($flat.package.part | Where-Object { $_.name -eq '/word/document.xml' }).xmlData.InnerXml
  $x = $x -replace ' xmlns:\w+="[^"]*"', '' -replace ' w(14)?:(rsid\w*|paraId|textId)="[^"]*"', ''
  $m = [regex]::Match($x, '<w:tbl>.*?</w:tr>').Value
  "    xml: " + ([regex]::Matches($m, '<w:(tblW|tblInd|tblLayout|gridCol|tcW)\b[^>]*>') | ForEach-Object { $_.Value -replace 'w:', '' }) -join ' '
}
function Show($d, $label) {
  $d.Repaginate()
  $t = $d.Tables.Item(1)
  $w = ($t.Rows.Item(1).Cells | ForEach-Object { $_.Width }) -join ', '
  "  ${label}: text=$($d.PageSetup.PageWidth - $d.PageSetup.LeftMargin - $d.PageSetup.RightMargin) cells=$w type=$($t.PreferredWidthType) preferred=$($t.PreferredWidth) autofit=$($t.AllowAutoFit)"
  Xml $d
}
function Turn($d, $to) { $d.PageSetup.Orientation = $to }
function Try-Case($name, [scriptblock]$prepare) {
  "=== $name"
  $d = Make; & $prepare $d.Tables.Item(1); Show $d 'portrait'
  Turn $d 1; Show $d 'landscape'
  Turn $d 0; Show $d 'portrait again'
  $d.Close([ref]0)
}
try {
  $word.Visible = $true; $word.DisplayAlerts = 0
  "=== a fixed layout (AllowAutoFit off): nothing changes"
  $d = Make $false; Show $d 'portrait'; Turn $d 1; Show $d 'landscape'; $d.Close([ref]0)
  Try-Case 'auto width, as inserted' { param($t) }
  Try-Case 'unequal columns, full width' { param($t) $t.Columns.Item(1).Width = 60; $t.Columns.Item(2).Width = 100; $t.Columns.Item(3).Width = 308 }
  Try-Case 'narrow table, 60 pt columns' { param($t) foreach ($c in $t.Columns) { $c.Width = 60 } }
  Try-Case 'wider than the text, 200 pt columns' { param($t) foreach ($c in $t.Columns) { $c.Width = 200 } }
  Try-Case 'preferred width in points (300)' { param($t) $t.PreferredWidthType = 3; $t.PreferredWidth = 300 }
  Try-Case 'preferred width 100 percent' { param($t) $t.PreferredWidthType = 2; $t.PreferredWidth = 100 }
  Try-Case 'indented 72 pt' { param($t) $t.Rows.LeftIndent = 72 }
  Try-Case 'long text in one column' { param($t) $t.Cell(1,1).Range.Text = 'word ' * 40; $t.Cell(1,2).Range.Text = 'x' }
  "=== margins instead of orientation"
  $d = Make; Show $d 'as made'
  $d.PageSetup.LeftMargin = 144; Show $d 'left margin 144'
  $d.PageSetup.LeftMargin = 36; $d.PageSetup.RightMargin = 36; Show $d 'margins 36'
  $d.Close([ref]0)
  "=== margins narrowed to 288 pt of text under each kind of width"
  function Narrow($name, [scriptblock]$prepare) {
    "  -- $name"; $d = Make; & $prepare $d.Tables.Item(1); Show $d 'before'
    $d.PageSetup.LeftMargin = 162; $d.PageSetup.RightMargin = 162; Show $d 'narrow'
    $d.PageSetup.LeftMargin = 72; $d.PageSetup.RightMargin = 72; Show $d 'wide again'; $d.Close([ref]0)
  }
  Narrow 'auto, unequal 60/100/308' { param($t) $t.Columns.Item(1).Width = 60; $t.Columns.Item(2).Width = 100; $t.Columns.Item(3).Width = 308; $t.PreferredWidthType = 1 }
  Narrow 'table width in points' { param($t) $t.PreferredWidthType = 3; $t.PreferredWidth = 400 }
  Narrow 'auto, narrower than the text' { param($t) foreach ($c in $t.Columns) { $c.Width = 60 } }
  Narrow 'auto, indented 72 pt' { param($t) $t.PreferredWidthType = 1; $t.Rows.LeftIndent = 72 }
  "=== a table made on a landscape page, then turned to portrait"
  $d = $word.Documents.Add(); $d.PageSetup.PageWidth = 612; $d.PageSetup.PageHeight = 792
  foreach ($m in 'LeftMargin','RightMargin','TopMargin','BottomMargin') { $d.PageSetup.$m = 72 }
  $d.PageSetup.Orientation = 1
  $d.Content.Text = "before`r`rafter"
  $t = $d.Tables.Add($d.Paragraphs.Item(2).Range, 2, 2); $t.AllowAutoFit = $true
  Show $d 'landscape'; Turn $d 0; Show $d 'portrait'; Turn $d 1; Show $d 'landscape again'; $d.Close([ref]0)
} finally {
  $word.Quit([ref]0)
  [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
