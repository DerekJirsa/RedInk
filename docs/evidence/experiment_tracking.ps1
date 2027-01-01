# What Word writes while it tracks changes, and what accepting and rejecting leave. Starts its own Word.
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
if (@(Get-Process WINWORD | ForEach-Object Id | Where-Object { $before -notcontains $_ }).Count -ne 1) { throw "not exactly one new Word" }
function Body($d) {
  $x = $d.Content.WordOpenXML
  $m = [regex]::Match($x, '<w:body>(.*?)</w:body>', 'Singleline').Groups[1].Value
  $m -replace ' w(14)?:(rsid\w*|paraId|textId)="[^"]*"', '' -replace ' w(16du)?:(author|date|dateUtc)="[^"]*"', '' -replace '<w:sectPr.*', ''
}
function Text($d) { $d.Content.Text.Replace("`r", '|') }
function New-Doc { $d = $word.Documents.Add(); $d.Content.Text = "one two three`rfour five"; $d.TrackRevisions = $true; $d }
function Case($name, [scriptblock]$edit) {
  $d = New-Doc; & $edit $d
  "-- $name : revisions $($d.Revisions.Count)  text [$(Text $d)]"; Body $d
  $d.Range().Select(); $d.Revisions.AcceptAll(); "   accept all [$(Text $d)]"; $d.Undo() | Out-Null
  $d.Revisions.RejectAll(); "   reject all [$(Text $d)]"
  $d.Close([ref]0)
}
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  Case 'typed in a word' { param($d) $d.Range(2, 2).InsertBefore('XY') }
  Case 'typed twice, side by side' { param($d) $d.Range(2, 2).InsertBefore('X'); $d.Range(3, 3).InsertBefore('Y') }
  Case 'word deleted' { param($d) $d.Range(4, 8).Delete() | Out-Null }
  Case 'own insertion deleted again' { param($d) $d.Range(2, 2).InsertBefore('XY'); $d.Range(2, 4).Delete() | Out-Null }
  Case 'selection typed over' { param($d) $d.Range(4, 7).Select(); $word.Selection.TypeText('2') }
  Case 'Enter' { param($d) $d.Range(3, 3).Select(); $word.Selection.TypeParagraph() }
  Case 'paragraph mark deleted' { param($d) $d.Range(13, 14).Delete() | Out-Null }
  Case 'own Enter deleted again' { param($d) $d.Range(3, 3).Select(); $word.Selection.TypeParagraph(); $word.Selection.TypeBackspace() }
  Case 'deleted across paragraphs' { param($d) $d.Range(8, 18).Delete() | Out-Null }
  Case 'made bold' { param($d) $d.Range(0, 3).Bold = 1 }
  "Ctrl+Shift+E : $($a = 256; $k = [int][char]'E'; $word.FindKey($word.BuildKeyCode(512, [ref]$a, [ref]$k)).Command)"
} finally { $word.Quit([ref]0); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
