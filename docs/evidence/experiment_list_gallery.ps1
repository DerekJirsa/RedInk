# The list galleries entry by entry, and what restart and continue write. Nothing is saved.
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }
function Get-Part($d, $name) {
  $flat = [xml]$d.Content.WordOpenXML
  ($flat.package.part | Where-Object { $_.name -eq $name }).xmlData.InnerXml -replace ' xmlns:\w+="[^"]*"', '' -replace ' w(14|15|16\w*)?:(tplc|tentative|rsid\w*|paraId|textId|restartNumberingAfterBreak)="[^"]*"', ''
}
function Show-Marks($d) {
  $i = 0
  foreach ($p in $d.Paragraphs) {
    $i++; $lf = $p.Range.ListFormat
    $mark = ($lf.ListString.ToCharArray() | ForEach-Object { if ([int]$_ -lt 128) { "$_" } else { 'U+{0:X4}' -f [int]$_ } }) -join ''
    "  $i $($p.Range.Text.Trim()) : [$mark] lvl=$($lf.ListLevelNumber) left=$($p.LeftIndent) first=$($p.FirstLineIndent) style=$($p.Style.NameLocal)"
  }
}
function Show-Xml($d) {
  $n = Get-Part $d '/word/numbering.xml'
  [regex]::Matches($n, '<w:num w:numId=.*?</w:num>') | ForEach-Object { "  $($_.Value)" }
  $body = Get-Part $d '/word/document.xml'
  $k = 0
  [regex]::Matches($body, '<w:p[ >].*?</w:p>') | ForEach-Object { $k++; "  p$k $([regex]::Match($_.Value, '<w:numPr>.*?</w:numPr>').Value)" }
}
try {
  $word.DisplayAlerts = 0
  foreach ($g in 1, 2, 3) {
    foreach ($t in 1..7) {
      $d = $word.Documents.Add()
      $d.Content.Text = (@('a','b','c') -join "`r")
      $lt = $word.ListGalleries.Item($g).ListTemplates.Item($t)
      $d.Content.ListFormat.ApplyListTemplate($lt)
      $d.Paragraphs(2).Range.ListFormat.ListIndent()
      $d.Paragraphs(3).Range.ListFormat.ListIndent(); $d.Paragraphs(3).Range.ListFormat.ListIndent()
      "=== gallery $g template $t modified=$($word.ListGalleries.Item($g).Modified($t))"
      Show-Marks $d
      $n = Get-Part $d '/word/numbering.xml'
      [regex]::Match($n, '<w:abstractNum .*?</w:abstractNum>').Value
      $d.Close([ref]0)
    }
  }

  $d = $word.Documents.Add()
  $d.Content.Text = (@('a','b','c','plain','e','f') -join "`r")
  $lt = $word.ListGalleries.Item(2).ListTemplates.Item(1)
  $d.Range($d.Paragraphs(1).Range.Start, $d.Paragraphs(3).Range.End).ListFormat.ApplyListTemplate($lt)
  $d.Range($d.Paragraphs(5).Range.Start, $d.Paragraphs(6).Range.End).ListFormat.ApplyListTemplate($lt, $false)
  "=== two runs of the same template"; Show-Marks $d; Show-Xml $d
  foreach ($cmd in 'ContinueNumbering', 'RestartNumbering') {
    $d.Paragraphs(5).Range.Select(); $word.Selection.Collapse(1)
    try { $word.CommandBars.ExecuteMso($cmd); "--- $cmd by ExecuteMso at e" } catch { try { $word.Run($cmd); "--- $cmd by Run at e" } catch { "--- $cmd failed: $($_.Exception.Message)" } }
    Show-Marks $d; Show-Xml $d
  }
  foreach ($at in 2, 6) {
    $d.Paragraphs($at).Range.Select(); $word.Selection.Collapse(1)
    try { $word.Run('RestartNumbering'); "--- RestartNumbering at paragraph $at" } catch { "--- restart failed: $($_.Exception.Message)" }
    Show-Marks $d; Show-Xml $d
  }
  $d.Paragraphs(2).Range.Select(); $word.Selection.Collapse(1)
  try { $word.Run('ContinueNumbering'); "--- ContinueNumbering at paragraph 2" } catch { "--- failed: $($_.Exception.Message)" }
  Show-Marks $d; Show-Xml $d
  $d.Close([ref]0)

  $d = $word.Documents.Add()
  $d.Content.Text = (@('a','b','c','d','e') -join "`r")
  $d.Content.ListFormat.ApplyListTemplate($word.ListGalleries.Item(3).ListTemplates.Item(2))
  foreach ($k in 2, 3, 4) { $d.Paragraphs($k).Range.ListFormat.ListIndent() }
  $d.Paragraphs(3).Range.Select(); $word.Selection.Collapse(1)
  try { $word.Run('RestartNumbering') } catch { "failed: $($_.Exception.Message)" }
  "=== restart on a second-level item"; Show-Marks $d; Show-Xml $d
  $d.Close([ref]0)

  $d = $word.Documents.Add()
  $d.Content.Text = (@('a','b','c') -join "`r")
  $d.Content.ListFormat.ApplyListTemplate($word.ListGalleries.Item(1).ListTemplates.Item(1))
  $d.Paragraphs(2).Range.Select(); $word.Selection.Collapse(1)
  $word.Selection.Range.ListFormat.ApplyListTemplateWithLevel($word.ListGalleries.Item(1).ListTemplates.Item(4), $true, 0, 2)
  "=== another bullet picked with the caret in item b"; Show-Marks $d; Show-Xml $d
  $d.Close([ref]0)
} finally {
  $word.Quit([ref]0)
  [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
