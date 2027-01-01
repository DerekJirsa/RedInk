# What Change Case, Clear Formatting, the format painter, Ctrl+Space and
# smart cut and paste actually do.
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }
try {
  $word.Visible = $true; $word.DisplayAlerts = 0
  $word.WindowState = 0; $word.Left = -2000; $word.Top = 0
  $d = $word.Documents.Add()
  $s = $word.Selection

  "--- change case (Range.Case): 0 lower, 1 upper, 2 title word, 4 sentence, 5 toggle"
  $text = "hELLO wORLD. second ONE, don't STOP-here (now) 2nd i"
  foreach ($k in 0, 1, 2, 4, 5) { $d.Content.Text = $text; $r = $d.Paragraphs.Item(1).Range; $r.Case = $k; "  $k [$($d.Paragraphs.Item(1).Range.Text.TrimEnd())]" }
  "--- Shift+F3 (next case) four times, from three starts"
  foreach ($start in 'hello world', 'HELLO WORLD', 'Hello world. again here') {
    $d.Content.Text = $start; $r = $d.Range(0, $start.Length); $seq = @()
    foreach ($i in 1..4) { $r.Case = -1; $seq += $r.Text }
    "  [$start] -> $($seq -join ' | ')"
  }
  "--- next case with a caret inside a word"
  $d.Content.Text = 'alpha beta gamma'; $s.SetRange(8, 8); $s.Range.Case = -1; "  [$($d.Content.Text.TrimEnd())] sel $($s.Start),$($s.End)"

  function Looks($r) { "style=$($r.Paragraphs.Item(1).Style.NameLocal) align=$($r.ParagraphFormat.Alignment) left=$($r.ParagraphFormat.LeftIndent) list=$($r.ListFormat.ListType) b=$($r.Font.Bold) size=$($r.Font.Size) color=$($r.Font.Color) hl=$($r.HighlightColorIndex)" }
  function Dress {
    $d.Content.Delete() | Out-Null
    $d.Content.Text = "first line here`rsecond line here"
    $p = $d.Paragraphs.Item(1).Range; $p.Style = 'Heading 1'; $p.ParagraphFormat.Alignment = 1; $p.ParagraphFormat.LeftIndent = 36
    $w = $d.Range(0, 5); $w.Font.Bold = 0; $w.Font.Italic = 1; $w.Font.Color = 255; $w.HighlightColorIndex = 7
  }
  foreach ($case in @(@('caret', 2, 2), @('part of a word', 1, 3), @('whole paragraph', 0, 16))) {
    Dress; $s.SetRange($case[1], $case[2]); $word.CommandBars.ExecuteMso('ClearFormatting'); Start-Sleep -Milliseconds 400
    "--- Clear All Formatting, $($case[0]):"
    "  word1: $(Looks $d.Range(0,5))"
    "  rest:  $(Looks $d.Range(6,10))"
  }
  Dress; $s.SetRange(0, 16); $s.Font.Reset(); "--- Ctrl+Space (Font.Reset), whole paragraph: $(Looks $d.Range(0,5))"

  "--- format painter"
  foreach ($from in @(@('caret in the dressed word', 2, 2), @('dressed word only', 0, 5), @('whole first paragraph', 0, 16))) {
    foreach ($to in @(@('caret in a word', 19, 19), @('part of a word', 17, 20), @('whole paragraph', 16, 33))) {
      Dress; $s.SetRange($from[1], $from[2]); $s.CopyFormat(); $s.SetRange($to[1], $to[2]); $s.PasteFormat()
      "  from $($from[0]) onto $($to[0]):"
      "    'se': $(Looks $d.Range(17,19))"
      "    'line': $(Looks $d.Range(23,27))"
    }
  }

  "--- smart cut: delete a selected word"
  $d.Content.Delete() | Out-Null; $d.Content.Text = 'one two three, four'; $d.Content.Style = 'Normal'
  $s.SetRange(4, 7); $s.Delete() | Out-Null; "  'two' -> [$($d.Content.Text.TrimEnd())]"
  $d.Content.Text = 'one two three, four'; $s.SetRange(8, 13); $s.Delete() | Out-Null; "  'three' before a comma -> [$($d.Content.Text.TrimEnd())]"
  "--- units"
  $d.Content.Text = "One two. Three four! Five? e.g. six."
  "  words(2) [$($d.Words.Item(2).Text)]"
  "  sentences: $(($d.Sentences | ForEach-Object { '[' + $_.Text.TrimEnd("`r") + ']' }) -join '')"

  $d.Close([ref]0)
} finally { $word.Quit([ref]0); [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null }
