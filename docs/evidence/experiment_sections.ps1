# How Word saves, paginates and edits section breaks. Starts its own Word.
param([Parameter(Mandatory)][string]$Out)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $Out | Out-Null
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$mine = @(Get-Process WINWORD | ForEach-Object Id | Where-Object { $before -notcontains $_ })
if ($mine.Count -ne 1) { throw "not exactly one new Word" }

function State($d, $what) {
  $d.Repaginate()
  "-- $what  (sections $($d.Sections.Count), pages $($d.ComputeStatistics(2)))"
  $i = 0
  foreach ($p in $d.Paragraphs) {
    $i++
    $t = $p.Range.Text.Replace("`r", '\r').Replace("$([char]12)", '\f')
    "  $i [$t] section $($p.Range.Information(2)) page $($p.Range.Information(3)) at $($p.Range.Information(6)) before $($p.SpaceBefore) align $($p.Alignment)"
  }
  $n = 0
  foreach ($s in $d.Sections) { $n++; "  section $n start $($s.PageSetup.SectionStart) left $($s.PageSetup.LeftMargin) width $($s.PageSetup.PageWidth)" }
}
# Two sections: "one", "two" | "three", "four". The first has a left margin of 144, the second of 36.
function Fresh($kind) {
  $d = $word.Documents.Add()
  $d.Content.Text = "one`rtwo`rthree`rfour"
  $r = $d.Paragraphs.Item(3).Range; $r.Collapse(1); $r.InsertBreak($kind)
  $d.Sections.Item(1).PageSetup.LeftMargin = 144
  $d.Sections.Item(2).PageSetup.LeftMargin = 36
  $d
}
# The paragraph holding the break, and where its mark is.
function BreakAt($d) { $d.Sections.Item(1).Range.End - 1 }

try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  foreach ($k in @(@(2, 'next'), @(3, 'continuous'), @(4, 'even'), @(5, 'odd'))) {
    $d = Fresh $k[0]
    State $d $k[1]
    $d.SaveAs2("$Out\$($k[1]).docx", 16); $d.Close([ref]0)
  }
  $s = $null
  # Space before at the top of the new page, after each way of getting there.
  $d = Fresh 2; $d.Paragraphs.Item(4).SpaceBefore = 36; $d.Paragraphs.Item(1).SpaceBefore = 36; State $d 'space before after a section break'; $d.Close([ref]0)
  # The same kind of break after a paragraph that has text.
  $d = $word.Documents.Add(); $d.Content.Text = "one two`rthree"
  $d.Range(3, 3).InsertBreak(2); State $d 'break inside a paragraph'; $d.SaveAs2("$Out\inside.docx", 16); $d.Close([ref]0)

  $edits = [ordered]@{
    'Enter before the break'        = { param($d, $s) $s.SetRange((BreakAt $d), (BreakAt $d)); $s.TypeParagraph() }
    'type before the break'         = { param($d, $s) $s.SetRange((BreakAt $d), (BreakAt $d)); $s.TypeText('X') }
    'type at start of section 2'    = { param($d, $s) $a = $d.Sections.Item(2).Range.Start; $s.SetRange($a, $a); $s.TypeText('X') }
    'Backspace at start of section 2' = { param($d, $s) $a = $d.Sections.Item(2).Range.Start; $s.SetRange($a, $a); $null = $s.TypeBackspace() }
    'Delete before the break'       = { param($d, $s) $s.SetRange((BreakAt $d), (BreakAt $d)); $null = $s.Delete() }
    'delete a selection across it'  = { param($d, $s) $a = BreakAt $d; $s.SetRange($a - 1, $a + 3); $null = $s.Delete() }
    'Backspace at end of para before' = { param($d, $s) $a = $d.Paragraphs.Item(2).Range.End - 1; $s.SetRange($a, $a); $null = $s.TypeBackspace() }
  }
  foreach ($name in $edits.Keys) {
    $d = Fresh 2
    $d.Paragraphs.Item(2).Alignment = 2
    $d.Paragraphs.Item(4).Alignment = 1
    & $edits[$name] $d $word.Selection
    State $d $name
    $d.SaveAs2("$Out\$($name -replace '\W', '_').docx", 16); $d.Close([ref]0)
  }
  # Space before at the top of a new section, against the space after the paragraph before it.
  foreach ($pair in @(@(0, 36), @(8, 36), @(20, 36), @(8, 6), @(36, 8))) {
    $d = Fresh 2; $d.Paragraphs.Item(3).SpaceAfter = $pair[0]; $d.Paragraphs.Item(4).SpaceBefore = $pair[1]; $d.Repaginate()
    "space after $($pair[0]), before $($pair[1]): new page text at $($d.Paragraphs.Item(4).Range.Information(6))"
    $d.Close([ref]0)
  }
  # A break paragraph that has text: "one", "two\f" | "three", "four".
  function Full { $d = Fresh 2; $a = $d.Paragraphs.Item(2).Range.End - 1; $d.Range($a, $a + 1).Delete() | Out-Null; $d.Paragraphs.Item(2).Alignment = 2; $d.Paragraphs.Item(3).Alignment = 1; $d }
  $d = Full; State $d 'text before the break'; $d.Close([ref]0)
  $more = [ordered]@{
    'text: Backspace at start of section 2' = { param($d, $s) $a = $d.Sections.Item(2).Range.Start; $s.SetRange($a, $a); $null = $s.TypeBackspace() }
    'text: Delete before the break'         = { param($d, $s) $s.SetRange((BreakAt $d), (BreakAt $d)); $null = $s.Delete() }
    'text: Enter before the break'          = { param($d, $s) $s.SetRange((BreakAt $d), (BreakAt $d)); $s.TypeParagraph() }
    'text: Enter inside'                    = { param($d, $s) $a = (BreakAt $d) - 2; $s.SetRange($a, $a); $s.TypeParagraph() }
    'text: Enter at start of section 2'     = { param($d, $s) $a = $d.Sections.Item(2).Range.Start; $s.SetRange($a, $a); $s.TypeParagraph() }
    'text: select a whole break paragraph and type' = { param($d, $s) $r = $d.Paragraphs.Item(2).Range; $s.SetRange($r.Start, $r.End); $s.TypeText('Z') }
    'text: select only its text and Delete' = { param($d, $s) $r = $d.Paragraphs.Item(2).Range; $s.SetRange($r.Start, $r.End - 1); $null = $s.Delete() }
    'text: select from para 1 into section 2 and type' = { param($d, $s) $s.SetRange(1, $d.Sections.Item(2).Range.Start + 1); $s.TypeText('Z') }
    'text: copy the break paragraph to the end' = { param($d, $s) $d.Paragraphs.Item(2).Range.Copy(); $a = $d.Content.End - 1; $s.SetRange($a, $a); $s.Paste() }
  }
  foreach ($name in $more.Keys) { $d = Full; & $more[$name] $d $word.Selection; State $d $name; $d.Close([ref]0) }
} finally { $word.Quit([ref]0); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
