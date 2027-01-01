# What Word does when one section has its own paper and margins. Test text only, nothing saved.
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }
function Make($kind) {
  $d = $word.Documents.Add()
  $d.PageSetup.PageWidth = 612; $d.PageSetup.PageHeight = 792
  foreach ($m in 'LeftMargin','RightMargin','TopMargin','BottomMargin') { $d.PageSetup.$m = 72 }
  $d.Content.Font.Name = 'Arial'; $d.Content.Font.Size = 11
  $d.Content.Text = "one one one`rtwo two two`rthree three three`rfour four four"
  $at = $d.Paragraphs.Item(3).Range.Start
  $d.Range($at, $at).InsertBreak($kind)
  $word.ActiveWindow.View.Type = 3
  $d
}
function Show($d) {
  $d.Repaginate()
  foreach ($p in $d.Paragraphs) {
    $r = $d.Range($p.Range.Start, $p.Range.Start); $r.Select()
    "  page=$($word.Selection.Information(3)) x=$($word.Selection.Information(5)) y=$($word.Selection.Information(6)) [$($p.Range.Text.Trim())]"
  }
  $i = 0
  foreach ($s in $d.Sections) { $i++; "  section ${i}: $($s.PageSetup.PageWidth) x $($s.PageSetup.PageHeight) left=$($s.PageSetup.LeftMargin) top=$($s.PageSetup.TopMargin) orientation=$($s.PageSetup.Orientation)" }
}
try {
  $word.Visible = $true; $word.DisplayAlerts = 0
  "=== next page, then landscape with the caret in the first section"
  $d = Make 2; $d.Paragraphs.Item(1).Range.Select(); $word.Selection.PageSetup.Orientation = 1; Show $d; $d.Close([ref]0)
  "=== continuous, second section with a 144 pt left and top margin"
  $d = Make 3; $s = $d.Sections.Item(2).PageSetup; $s.LeftMargin = 144; $s.TopMargin = 144; Show $d
  "  and with a page break inside the second section"
  $end = $d.Paragraphs.Item($d.Paragraphs.Count).Range.Start; $d.Range($end, $end).InsertBreak(7); Show $d; $d.Close([ref]0)
  "=== continuous, then landscape for the second section"
  $d = Make 3; $d.Sections.Item(2).PageSetup.Orientation = 1; Show $d
  $flat = [xml]$d.Content.WordOpenXML
  $x = ($flat.package.part | Where-Object { $_.name -eq '/word/document.xml' }).xmlData.InnerXml
  [regex]::Matches($x, '<w:sectPr.*?</w:sectPr>') | ForEach-Object { $_.Value -replace ' xmlns:\w+="[^"]*"', '' -replace ' w:rsid\w*="[^"]*"', '' }
  $d.Close([ref]0)
} finally {
  $word.Quit([ref]0)
  [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
