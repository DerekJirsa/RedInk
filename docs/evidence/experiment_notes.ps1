# How Word numbers and places footnotes, endnotes and comments, and what edits do to them. Starts its own Word.
param([Parameter(Mandatory)][string]$Out)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $Out | Out-Null
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
if (@(Get-Process WINWORD | ForEach-Object Id | Where-Object { $before -notcontains $_ }).Count -ne 1) { throw "not exactly one new Word" }
$line = 'Words that fill a line and then another one, so that notes can be measured here. '
function Y($r) { "p$($r.Information(3)) y$($r.Information(6)) x$($r.Information(5))" }
function State($d, $what) {
  $d.Repaginate()
  "-- $what  (footnotes $($d.Footnotes.Count) endnotes $($d.Endnotes.Count) comments $($d.Comments.Count) pages $($d.ComputeStatistics(2)))"
  $i = 0
  foreach ($p in $d.Paragraphs) { $i++; $t = $p.Range.Text.Replace("`r", '').Replace("$([char]2)", '^').Replace("$([char]5)", '!'); if ($t.Length -gt 40) { $t = $t.Substring(0, 40) }; "  $i [$t] $(Y $p.Range)" }
  foreach ($n in $d.Footnotes) { "  footnote $($n.Index): ref $(Y $n.Reference) text $(Y $n.Range) [$($n.Range.Text)]" }
  foreach ($n in $d.Endnotes) { "  endnote $($n.Index): ref $(Y $n.Reference) text $(Y $n.Range) [$($n.Range.Text)]" }
  foreach ($c in $d.Comments) { "  comment $($c.Index): scope [$($c.Scope.Text)] $(Y $c.Scope) [$($c.Range.Text)]" }
}
function New-Doc($paras) {
  $d = $word.Documents.Add()
  $d.Content.Text = ($paras -join "`r")
  $d
}
function At($d, $n, $off) { $p = $d.Paragraphs.Item($n).Range; $d.Range($p.Start + $off, $p.Start + $off) }
function Done($d, $name) {
  $d.SaveAs2("$Out\$name.docx", 16)
  $d.ExportAsFixedFormat("$Out\$name.pdf", 17, $false, 0, 0, 1, 1, $(if ($d.Comments.Count) { 7 } else { 0 }))
  $d.Close([ref]0)
}
try {
  $word.Visible = $false; $word.DisplayAlerts = 0

  $d = New-Doc @('First paragraph here.', 'Second paragraph here.', 'Third paragraph here.')
  $null = $d.Footnotes.Add((At $d 2 6), [Type]::Missing, 'Note on the second.')
  $null = $d.Footnotes.Add((At $d 1 5), [Type]::Missing, 'Note on the first.')
  $null = $d.Endnotes.Add((At $d 1 15), [Type]::Missing, 'An endnote.')
  $null = $d.Endnotes.Add((At $d 3 5), [Type]::Missing, 'Another endnote.')
  State $d 'two footnotes added last first, two endnotes'
  $s = $d.Styles.Item('Footnote Text'); "  footnote text size $($s.Font.Size) after $($s.ParagraphFormat.SpaceAfter) line $($s.ParagraphFormat.LineSpacing)"
  "  footnote separator chars: $($d.Footnotes.Separator.Text.Length); options location $($d.Footnotes.Location) style $($d.Footnotes.NumberStyle) / end location $($d.Endnotes.Location) style $($d.Endnotes.NumberStyle)"
  Done $d 'basic'

  $d = New-Doc @((1..60 | ForEach-Object { "Line $_." }))
  State $d 'sixty short lines, no note' | Where-Object { $_ -match '^--|^  (1|2|25|26|27|28|29|30|31|32) \[' }
  $null = $d.Footnotes.Add((At $d 2 4), [Type]::Missing, 'Short note.')
  State $d 'a note near the top' | Where-Object { $_ -match '^--|foot|^  (26|27|28|29|30|31) \[' }
  $null = $d.Footnotes.Add((At $d 3 4), [Type]::Missing, ($line * 4))
  State $d 'and a four-line note' | Where-Object { $_ -match '^--|foot|^  (22|23|24|25|26|27|28|29) \[' }
  Done $d 'tall'

  $d = New-Doc @((1..40 | ForEach-Object { "Line $_." }))
  $d.Repaginate()
  $last = 1; foreach ($i in 1..40) { if ($d.Paragraphs.Item($i).Range.Information(3) -eq 1) { $last = $i } }
  "last line on page 1: $last"
  $null = $d.Footnotes.Add((At $d $last 4), [Type]::Missing, ($line * 3))
  State $d 'a note on the last line of the page' | Where-Object { $_ -match '^--|foot|^  (2\d|3\d) \[' }
  Done $d 'pushed'

  $d = New-Doc @('First paragraph here.', 'Second paragraph here.', 'Third paragraph here.')
  $null = $d.Footnotes.Add((At $d 2 6), [Type]::Missing, 'Note one.')
  $null = $d.Footnotes.Add((At $d 3 5), [Type]::Missing, 'Note two.')
  $r = At $d 2 7; $r.InsertBefore('X'); "typed after the mark: superscript $($r.Characters.Item(1).Font.Superscript), mark $($d.Footnotes.Item(1).Reference.Font.Superscript)"
  $r.Delete() | Out-Null
  $p = $d.Paragraphs.Item(2).Range; $d.Range($p.Start + 6, $p.Start + 7).Delete() | Out-Null
  State $d 'the first mark deleted'
  $d.Undo() | Out-Null
  $d.Paragraphs.Item(2).Range.Copy(); (At $d 1 0).Paste()
  State $d 'the paragraph with a note copied to the start'
  $d.Undo() | Out-Null
  $d.Paragraphs.Item(2).Range.Delete() | Out-Null
  State $d 'the paragraph deleted'
  Done $d 'edits'

  $d = New-Doc @('First paragraph with several words in it.', 'Second paragraph here.')
  $p = $d.Paragraphs.Item(1).Range
  $null = $d.Comments.Add($d.Range($p.Start + 6, $p.Start + 15), 'A comment on one word.')
  $null = $d.Comments.Add($d.Paragraphs.Item(2).Range.Words.Item(1), 'Another, longer comment, which goes on for long enough to need more than one line in the margin.')
  (At $d 1 6).InsertBefore('A'); (At $d 1 16).InsertAfter('Z')
  State $d 'comments; typed at both ends of the first'
  $c = $d.Comments.Item(1).Scope; $c.Delete() | Out-Null
  State $d 'the commented text deleted'
  $d.Undo() | Out-Null
  $d.Paragraphs.Item(1).Range.Copy(); $e = $d.Content; $e.Collapse(0); $e.Paste()
  State $d 'the commented paragraph copied'
  $d.Undo() | Out-Null
  "  page width $($d.PageSetup.PageWidth) margin $($d.PageSetup.RightMargin) balloon width $($word.ActiveWindow.View.RevisionsBalloonWidth) type $($word.ActiveWindow.View.RevisionsBalloonWidthType)"
  Done $d 'comments'
} finally { $word.Quit([ref]0); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
