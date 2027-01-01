# Where Word's caret goes around a cell merged downwards. Test text only, nothing saved.
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }
try {
  $word.Visible = $true; $word.DisplayAlerts = 0
  $d = $word.Documents.Add(); $word.ActiveWindow.View.Type = 3
  $t = $d.Tables.Add($d.Range(0, 0), 3, 3, 1, 0)
  foreach ($r in 1..3) { foreach ($c in 1..3) { $t.Cell($r, $c).Range.Text = "r$r c$c" } }
  $t.Cell(1,1).Merge($t.Cell(2,1)); $t.Cell(1,1).Range.Text = "tall"
  $d.Repaginate()
  $s = $word.Selection
  function Where-Now { "r$($s.Information(13)) c$($s.Information(16)) [$(($s.Paragraphs.Item(1).Range.Text) -replace '[\r\a]', '')] start=$($s.Start)" }
  function Go($name, $cell, $toEnd, [scriptblock]$move) {
    $r = $cell.Range
    $at = if ($toEnd) { $r.End - 1 } else { $r.Start }
    $s.SetRange($at, $at); $from = Where-Now; & $move | Out-Null; "$name : $from -> $(Where-Now)"
  }
  Go "Right from the end of the merged cell" $t.Cell(1,1) $true { $s.MoveRight(1, 1) }
  Go "Right twice from the end of r1 c3" $t.Cell(1,3) $true { $s.MoveRight(1, 1); $s.MoveRight(1, 1) }
  Go "Left from the start of r2 c2" $t.Cell(2,2) $false { $s.MoveLeft(1, 1) }
  Go "Tab from r1 c3" $t.Cell(1,3) $false { $s.MoveRight(12) }
  Go "Shift+Tab from r2 c2" $t.Cell(2,2) $false { $s.MoveLeft(12) }
  Go "Down from the merged cell" $t.Cell(1,1) $false { $s.MoveDown(5, 1) }
  Go "Up from r3 c1" $t.Cell(3,1) $false { $s.MoveUp(5, 1) }
  Go "Down from r1 c2" $t.Cell(1,2) $false { $s.MoveDown(5, 1) }
  $d.Close([ref]0)
} finally {
  $word.Quit([ref]0)
  [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
