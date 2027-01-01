# Choosing a table's size, selecting, deleting and moving a table in Word. Test text only, nothing saved.
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }
"pid $($new[0])"
function Fresh {
  $script:d = $word.Documents.Add()
  $d.Content.Text = "before`r`rafter`rlast"
  $script:t = $d.Tables.Add($d.Paragraphs(2).Range, 3, 3)
  foreach ($r in 1..3) { foreach ($c in 1..3) { $t.Cell($r, $c).Range.Text = "r${r}c$c" } }
}
function Text { ($d.Content.Text -replace "`a", '|' -replace "`r", '/') }
function State { "tables=$($d.Tables.Count) text=$(Text)" }
try {
  "--- Insert Table dialog defaults"
  Fresh
  try {
  $dlg = $word.Dialogs.Item(129)
  foreach ($n in 'NumColumns', 'NumRows', 'ColumnWidth') {
    try { "$n = $([__ComObject].InvokeMember($n, 'GetProperty', $null, $dlg, $null))" } catch { "$n : unreadable" }
  }
  } catch { "dialog: $($_.Exception.Message)" }
  $d.Close([ref]0)
  "--- a selection from inside one cell to inside another"
  Fresh
  foreach ($case in @(@(1,1,1,2), @(1,1,2,2), @(1,2,3,2), @(1,3,2,1))) {
    $a = $t.Cell($case[0], $case[1]).Range.Start + 1
    $b = $t.Cell($case[2], $case[3]).Range.Start + 2
    $d.Range($a, $b).Select()
    $cells = @($word.Selection.Cells | ForEach-Object { "$($_.RowIndex),$($_.ColumnIndex)" })
    "r$($case[0])c$($case[1]) to r$($case[2])c$($case[3]) : $($cells -join ' ')"
  }
  $d.Close([ref]0)
  "--- whole table selected"
  Fresh; $t.Select(); $word.Selection.Delete() | Out-Null; "Delete key      : $(State)"; $d.Close([ref]0)
  Fresh; $t.Select(); $word.Selection.TypeBackspace(); "Backspace       : $(State)"; $d.Close([ref]0)
  Fresh; $t.Delete(); "Delete Table    : $(State)"; $d.Close([ref]0)
  Fresh; $d.Range($t.Range.Start, $t.Range.End + 2).Select(); $word.Selection.Delete() | Out-Null; "table and text after, Delete : $(State)"; $d.Close([ref]0)
  Fresh; $t.Rows(2).Select(); $word.Selection.TypeBackspace(); "one row, Backspace : $(State) rows=$($t.Rows.Count)"; $d.Close([ref]0)
  "--- a block of four cells selected"
  # TypeBackspace on a block hangs a hidden Word (Word asks how to delete cells), so it is not run.
  function Block { $d.Range($t.Cell(1,1).Range.Start + 1, $t.Cell(2,2).Range.Start + 2).Select() }
  Fresh; Block; $word.Selection.TypeText("X"); "typing X   : $(State)"; $d.Close([ref]0)
  "--- moving"
  Fresh; try { $n = $t.Range.Relocate(0); "Move up ($n)    : $(State)" } catch { "Move up: $($_.Exception.Message)" }; $d.Close([ref]0)
  Fresh; try { $n = $t.Range.Relocate(1); "Move down ($n)  : $(State)" } catch { "Move down: $($_.Exception.Message)" }; $d.Close([ref]0)
  Fresh; $t.Rows.WrapAroundText = -1
  "floating: " + [regex]::Match($d.Content.WordOpenXML, '<w:tblpPr[^>]*>').Value
  $d.Close([ref]0)
} finally {
  foreach ($doc in @($word.Documents)) { $doc.Close([ref]0) }
  $word.Quit([ref]0)
}
