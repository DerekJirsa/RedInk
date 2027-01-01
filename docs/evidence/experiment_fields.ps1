# What Word does with typing and deleting beside a field, and how it writes fields. Starts its own Word.
param([Parameter(Mandatory)][string]$Out)
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$mine = @(Get-Process WINWORD | ForEach-Object Id | Where-Object { $before -notcontains $_ })
if ($mine.Count -ne 1) { throw "not exactly one new Word" }
function Show($d, $what) {
  $f = if ($d.Fields.Count) { $d.Fields.Item(1); "fields $($d.Fields.Count) result [$($d.Fields.Item(1).Result.Text)]" } else { "fields 0" }
  "${what}: [$($d.Paragraphs.Item(1).Range.Text.TrimEnd([char]13))] $($f | Select-Object -Last 1)"
}
function Fresh {
  $d = $word.Documents.Add()
  $d.Content.Text = 'Before  after.'
  $null = $d.Fields.Add($d.Range(7, 7), -1, 'QUOTE "FIELD"', $false)
  $d
}
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  $d = Fresh; Show $d 'start'
  $s = $word.Selection
  $s.SetRange($d.Fields.Item(1).Result.End + 1, $d.Fields.Item(1).Result.End + 1); $s.TypeText('Y'); Show $d 'typed after'
  $s.SetRange(7, 7); $s.TypeText('X'); Show $d 'typed before'
  $d.Close([ref]0)
  $d = Fresh; $s = $word.Selection
  $s.SetRange($d.Fields.Item(1).Result.End + 1, $d.Fields.Item(1).Result.End + 1)
  $s.TypeBackspace(); Show $d 'one Backspace after'; "  selected [$($s.Text)]"
  $s.TypeBackspace(); Show $d 'two Backspaces after'
  $d.Close([ref]0)
  $d = Fresh; $s = $word.Selection
  $r = $d.Fields.Item(1).Result; $s.SetRange($r.Start + 2, $r.Start + 2); $s.TypeText('Z'); Show $d 'typed inside'
  $d.Close([ref]0)
  # How several fields are saved.
  $d = $word.Documents.Add()
  $d.Content.Text = "Marked words here.`rDate: `rRef: `rPage: `rNumber: `rEntry: "
  $null = $d.Bookmarks.Add('spot', $d.Range(0, 6))
  $codes = 'DATE', 'REF spot \h', 'PAGE', 'SEQ Figure', 'XE "term"'
  for ($i = 0; $i -lt 5; $i++) {
    $r = $d.Paragraphs.Item($i + 2).Range; $r.MoveEnd(1, -1) | Out-Null; $r.Collapse(0)
    $null = $d.Fields.Add($r, -1, $codes[$i], $false)
  }
  $d.SaveAs2("$Out\kinds.docx", 16); $d.Close([ref]0)
} finally { $word.Quit([ref]0); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
