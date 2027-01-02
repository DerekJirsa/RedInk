# The table styles of Word's gallery, and what the table design and layout commands write.
# Nothing is saved but the dumps, which go to -Out.
param([Parameter(Mandatory)][string]$Out)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $Out | Out-Null
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
if (@(Get-Process WINWORD | Where-Object { $before -notcontains $_.Id }).Count -ne 1) { throw "No separate Word process was started; nothing was touched." }
function Get-Part($d, $name) { $flat = [xml]$d.Content.WordOpenXML; ($flat.package.part | Where-Object { $_.name -eq $name }).xmlData.InnerXml -replace ' xmlns:\w+="[^"]*"', '' -replace ' w(14|15|16\w*)?:(rsid\w*|paraId|textId)="[^"]*"', '' -replace ' w:rsid\w*="[^"]*"', '' }
function New-Table($rows = 3, $columns = 3) {
  $d = $word.Documents.Add()
  $t = $d.Tables.Add($d.Range(0, 0), $rows, $columns)
  $t.Style = 'Table Grid'
  $d
}
function Show($d, $title) {
  $body = Get-Part $d '/word/document.xml'
  "=== $title"
  "  tblPr " + [regex]::Match($body, '<w:tblPr>.*?</w:tblPr>').Value
  "  grid " + [regex]::Match($body, '<w:tblGrid>.*?</w:tblGrid>').Value
  "  trPr " + [regex]::Match($body, '<w:trPr>.*?</w:trPr>').Value
  "  tc1 " + [regex]::Match($body, '<w:tcPr>.*?</w:tcPr>').Value
  "  p1 " + [regex]::Match($body, '<w:pPr>.*?</w:pPr>').Value
}
try {
  $word.DisplayAlerts = 0
  $names = @('Table Grid', 'Table Grid Light') + (1..5 | ForEach-Object { "Plain Table $_" })
  foreach ($kind in 'Grid Table', 'List Table') {
    foreach ($n in '1 Light', '2', '3', '4', '5 Dark', '6 Colorful', '7 Colorful') { $names += "$kind $n"; $names += "$kind $n - Accent 1"; $names += "$kind $n - Accent 2" }
  }
  $d = New-Table
  foreach ($name in $names) {
    try { $d.Tables(1).Style = $name } catch { "no style $name"; continue }
    $styles = Get-Part $d '/word/styles.xml'
    $all = [regex]::Matches($styles, '<w:style w:type="table".*?</w:style>') | ForEach-Object Value
    $id = [regex]::Match((Get-Part $d '/word/document.xml'), '<w:tblStyle w:val="([^"]+)"').Groups[1].Value
    $one = $all | Where-Object { $_ -match "w:styleId=`"$id`"" }
    Set-Content -Path "$Out\$($name -replace ' ', '_').xml" -Value $one -Encoding utf8
  }
  Show $d 'after a gallery style'
  $d.Close([ref]0)

  $d = New-Table; $t = $d.Tables(1); $t.Cell(1,1).Range.Text = 'a'
  Show $d 'new table'
  $t.Style = 'Grid Table 4 - Accent 1'
  $t.ApplyStyleHeadingRows = $true; $t.ApplyStyleLastRow = $true; $t.ApplyStyleFirstColumn = $false; $t.ApplyStyleLastColumn = $true; $t.ApplyStyleRowBands = $false; $t.ApplyStyleColumnBands = $true
  Show $d 'options: header, total, last column, column bands on; first column, row bands off'
  $d.Close([ref]0)

  foreach ($v in 0, 1, 3) {
    $d = New-Table; $t = $d.Tables(1); $t.Cell(1,1).Range.Text = 'a'; $t.Rows(1).Height = 100; $t.Rows(1).HeightRule = 1
    $t.Cell(1,1).VerticalAlignment = $v
    Show $d "vertical alignment $v, row 100pt"
    "  text y $($t.Cell(1,1).Range.Characters(1).Information(6)) page top $($d.PageSetup.TopMargin)"
    $d.Close([ref]0)
  }

  $d = New-Table; $t = $d.Tables(1); $t.Cell(1,1).Range.Text = 'a'
  $y0 = $t.Cell(2,1).Range.Information(6); $x0 = $t.Cell(1,1).Range.Characters(1).Information(5)
  $t.TopPadding = 10; $t.BottomPadding = 6; $t.LeftPadding = 12; $t.RightPadding = 2
  Show $d 'table margins 10 6 12 2'
  "  row2 y $y0 -> $($t.Cell(2,1).Range.Information(6)); text x $x0 -> $($t.Cell(1,1).Range.Characters(1).Information(5))"
  $t.Cell(1,1).TopPadding = 3
  Show $d 'one cell top margin 3'
  $d.Close([ref]0)

  foreach ($a in 1, 2) {
    $d = New-Table 2 2; $t = $d.Tables(1); $t.Columns(1).Width = 80; $t.Columns(2).Width = 80
    $t.Rows.Alignment = $a
    Show $d "table alignment $a"
    $d.Close([ref]0)
  }

  $d = New-Table 2 3; $t = $d.Tables(1)
  $t.Cell(1,1).Range.Text = 'a'; $t.Cell(1,2).Range.Text = 'a much longer piece of text here'; $t.Cell(1,3).Range.Text = 'mid length'
  Show $d 'before autofit'
  $t.AutoFitBehavior(1); Show $d 'autofit contents'
  $t.AutoFitBehavior(2); Show $d 'autofit window'
  $t.AutoFitBehavior(0); Show $d 'fixed width'
  $d.Close([ref]0)

  $d = New-Table 2 2; $t = $d.Tables(1); $t.Cell(1,1).Range.Text = 'Incomprehensibilities'; $t.Cell(1,2).Range.Text = (('word ' * 60).Trim())
  $t.AutoFitBehavior(1); Show $d 'autofit contents, one long word and one long paragraph'
  $d.Close([ref]0)

  $d = New-Table 3 3; $t = $d.Tables(1)
  $t.Rows(1).HeadingFormat = -1; $t.Rows(1).AllowBreakAcrossPages = 0; $t.Rows(1).Height = 30
  $t.Cell(1,1).Shading.BackgroundPatternColor = 255
  Show $d 'header row, no split, height 30 at least, shaded'
  $t.Columns(1).Width = 60; $t.Columns.DistributeWidth(); Show $d 'distribute columns after narrowing the first'
  $d.Close([ref]0)
} finally {
  $word.Quit([ref]0)
  [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
