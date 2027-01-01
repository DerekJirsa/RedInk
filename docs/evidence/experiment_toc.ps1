# What Word writes for a table of contents, and what updating it does. Test text only.
param($keep)
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }

function Part($d, $name) {
  $flat = [xml]$d.Content.WordOpenXML
  ($flat.package.part | Where-Object { $_.name -eq $name }).xmlData.InnerXml -replace ' xmlns:\w+="[^"]*"', '' -replace ' w(14)?:(rsid\w*|paraId|textId)="[^"]*"', ''
}
function Lines($d) {
  $t = $d.TablesOfContents.Item(1)
  foreach ($p in $t.Range.Paragraphs) { "    [$($p.Style.NameLocal)] $($p.Range.Text -replace "`t", '<tab>' -replace "`r", '')" }
}
try {
  $word.Visible = $true; $word.DisplayAlerts = 0
  $d = $word.Documents.Add()
  $d.PageSetup.PageWidth = 612; $d.PageSetup.PageHeight = 792
  # Text, style: a level 4 heading, an empty heading, a heading in a table, one with a tab in it.
  $items = @(
    @('', -1), @('Alpha heading', -2), @('plain text', -1), @('Beta second level', -3), @('Gamma third level', -4),
    @('Delta fourth level', -5), @('', -2), @('Epsilon	with a tab', -2), @('after', -1), @('Zeta on a later page', -2))
  $d.Content.Text = ($items | ForEach-Object { $_[0] }) -join "`r"
  for ($i = 0; $i -lt $items.Count; $i++) { $d.Paragraphs.Item($i + 1).Style = $items[$i][1] }
  $d.Paragraphs.Item($items.Count).Range.InsertBefore([string][char]12)
  $word.ActiveWindow.View.Type = 3
  "=== inserted (levels 1 to 3, hyperlinks)"
  $null = $d.TablesOfContents.Add($d.Range(0, 0), $true, 1, 3, $false, '', $true, $true, '', $true)
  Lines $d
  $body = Part $d '/word/document.xml'
  "--- first entry:";  [regex]::Match($body, '<w:p>.*?</w:p>|<w:p [^>]*>.*?</w:p>').Value
  "--- last entry and what follows:"
  $ps = [regex]::Matches($body, '<w:p( [^>]*)?>.*?</w:p>'); $ps[3].Value; $ps[4].Value; $ps[5].Value; $ps[6].Value
  "--- the first heading, with its bookmark:"
  [regex]::Match($body, '<w:p>(?:(?!</w:p>).)*?<w:bookmarkStart [^>]*>(?:(?!</w:p>).)*?Alpha heading.*?</w:p>').Value
  "--- styles:"
  $styles = Part $d '/word/styles.xml'
  [regex]::Matches($styles, '<w:style [^>]*w:styleId="(TOC\w*|Hyperlink)"[^>]*>.*?</w:style>') | ForEach-Object { $_.Value }
  [regex]::Match($styles, '<w:docDefaults>.*?</w:docDefaults>').Value

  "=== a heading changed and one added, page numbers only"
  $p = $d.Paragraphs | Where-Object { $_.Range.Text.StartsWith('Beta') -and $_.Style.NameLocal -like 'Heading*' } | Select-Object -First 1
  $p.Range.InsertBefore('Changed ')
  $d.TablesOfContents.Item(1).UpdatePageNumbers(); Lines $d
  "=== whole table"
  $d.TablesOfContents.Item(1).Update(); Lines $d
  "--- bookmarks now"
  $d.Bookmarks.ShowHidden = $true; ($d.Bookmarks | ForEach-Object { "$($_.Name)=[$($_.Range.Text.Trim())]" }) -join '  '
  if ($keep) { $d.SaveAs2([string]$keep, 16) }
  $d.Close([ref]0)

  "=== no headings"
  $d = $word.Documents.Add(); $d.Content.Text = "plain"
  $null = $d.TablesOfContents.Add($d.Range(0, 0), $true, 1, 3)
  Lines $d
  $d.Close([ref]0)
} finally {
  $word.Quit([ref]0)
  [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
