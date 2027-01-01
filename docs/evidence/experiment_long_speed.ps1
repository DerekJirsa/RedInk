# How long Word takes to open a long document and to take a typed character in it.
param($doc)
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }
try {
  $word.Visible = $true; $word.DisplayAlerts = 0
  $clock = [Diagnostics.Stopwatch]::StartNew()
  $d = $word.Documents.Open($doc, $false, $true)
  "open: $($clock.ElapsedMilliseconds) ms; background repagination: $($word.Options.Pagination)"
  $clock.Restart(); $pages = $d.ComputeStatistics(2)
  "count $pages pages (finishes laying out): $($clock.ElapsedMilliseconds) ms"
  $sel = $word.Selection
  $sel.SetRange($d.Paragraphs.Item(3).Range.End - 1, $d.Paragraphs.Item(3).Range.End - 1)
  foreach ($round in 1, 2) {
    $clock.Restart(); for ($i = 0; $i -lt 20; $i++) { $sel.TypeText('a'); $word.ScreenRefresh() }
    "type, round $round`: $([math]::Round($clock.Elapsed.TotalMilliseconds / 20, 1)) ms per character"
  }
  $d.Close([ref]0)
} finally { $word.Quit([ref]0); [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null }
