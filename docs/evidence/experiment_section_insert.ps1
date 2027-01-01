# What Word writes when each kind of section break is inserted. Test text only, nothing saved.
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }
function Body($d) {
  $flat = [xml]$d.Content.WordOpenXML
  $x = ($flat.package.part | Where-Object { $_.name -eq '/word/document.xml' }).xmlData.InnerXml -replace ' xmlns:\w+="[^"]*"', '' -replace ' w(14|15|16\w*)?:(rsid\w*|paraId|textId)="[^"]*"', ''
  $x.Substring($x.IndexOf('<w:body'))
}
function Case($name, $at, $kinds) {
  "=== $name"
  $d = $word.Documents.Add()
  $d.Content.Text = "first line`rsecond line`rthird line"
  $d.Content.ParagraphFormat.Alignment = 1
  $pos = $at
  foreach ($k in $kinds) { $d.Range($pos, $pos).Select(); $word.Selection.InsertBreak($k) }
  "paragraphs=$($d.Paragraphs.Count) sections=$($d.Sections.Count) caret=$($word.Selection.Start)"
  Body $d
  $d.Close([ref]0)
}
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  Case "next page in the middle of the second line" 17 @(2)
  Case "continuous at the start of the second line" 11 @(3)
  Case "even page at the end of the second line" 22 @(4)
  Case "odd page, then continuous before it" 11 @(5, 3)
} finally {
  $word.Quit([ref]0)
  [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
