# What the toolbar's multilevel list holds (gallery 3, second template), level by level. Nothing saved.
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }
try {
  $word.Visible = $true; $word.DisplayAlerts = 0
  foreach ($gallery in 3) {
    $d = $word.Documents.Add(); $s = $word.Selection
    $d.Content.Text = (@('a','b','c','d') -join "`r")
    $d.Content.ListFormat.ApplyListTemplate($word.ListGalleries.Item($gallery).ListTemplates.Item(2))
    foreach ($n in 2, 3, 4) { foreach ($k in 2..$n) { $d.Paragraphs($n).Range.ListFormat.ListIndent() } }
    "=== gallery $gallery"
    $i = 0
    foreach ($p in $d.Paragraphs) {
      $i++; $lf = $p.Range.ListFormat
      $mark = ($lf.ListString.ToCharArray() | ForEach-Object { if ([int]$_ -lt 128) { "$_" } else { 'U+{0:X4}' -f [int]$_ } }) -join ''
      "$i : mark=[$mark] level=$($lf.ListLevelNumber) left=$($p.LeftIndent) first=$($p.FirstLineIndent)"
    }
    $flat = [xml]$d.Content.WordOpenXML
    $part = { param($name) ($flat.package.part | Where-Object { $_.name -eq $name }).xmlData.InnerXml -replace ' xmlns:\w+="[^"]*"', '' -replace ' w(14|15|16\w*)?:(tplc|tentative|rsid\w*|paraId|textId)="[^"]*"', '' }
    [regex]::Match((& $part '/word/numbering.xml'), '<w:abstractNum .*?(?=<w:lvl w:ilvl="4")').Value
    $body = & $part '/word/document.xml'
    [regex]::Matches($body, '<w:numPr>.*?</w:numPr>(<w:spacing[^>]*/>)?(<w:ind[^>]*/>)?').Value
    $d.Close([ref]0)
  }
} finally {
  $word.Quit([ref]0)
  [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
