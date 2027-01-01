# Has Word lay out each character and paragraph format on a line of its own and export a PDF,
# from which pdf_ops.py reads where the text and the rules went. Starts its own Word.
param([Parameter(Mandatory)][string]$Out)
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$mine = @(Get-Process WINWORD | ForEach-Object Id | Where-Object { $before -notcontains $_ })
if ($mine.Count -ne 1) { throw "not exactly one new Word" }
function Fresh {
  $d = $word.Documents.Add()
  $s = $d.Styles.Item(-1)
  $s.Font.Name = 'Arial'; $s.Font.Size = 20
  $s.ParagraphFormat.SpaceAfter = 24; $s.ParagraphFormat.SpaceBefore = 0; $s.ParagraphFormat.LineSpacingRule = 0
  $d
}
function Save($d, $name) {
  $d.ExportAsFixedFormat("$Out\$name.pdf", 17)
  $d.SaveAs2("$Out\$name.docx", 16)
  $d.Close([ref]0)
}
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  # Characters: every line is "Hxp" plain, then "Hxp" formatted, then plain again.
  $set = @(
    { param($f) }, { param($f) $f.StrikeThrough = -1 }, { param($f) $f.DoubleStrikeThrough = -1 },
    { param($f) $f.Superscript = -1 }, { param($f) $f.Subscript = -1 }, { param($f) $f.SmallCaps = -1 },
    { param($f) $f.AllCaps = -1 }, { param($f) $f.Spacing = 3 }, { param($f) $f.Spacing = -1 },
    { param($f) $f.Position = 6 }, { param($f) $f.Shading.BackgroundPatternColor = 65535 },
    { param($f) $f.Underline = 1 }, { param($f) $f.Underline = 3 }, { param($f) $f.Underline = 4 },
    { param($f) $f.Underline = 7 }, { param($f) $f.Underline = 6 }, { param($f) $f.Underline = 11 },
    { param($f) $f.Underline = 2 })
  $d = Fresh
  $d.Content.Text = (($set | ForEach-Object { 'Hxp Hxp Hxp' }) -join "`r")
  for ($i = 0; $i -lt $set.Count; $i++) {
    $r = $d.Paragraphs.Item($i + 1).Range
    & $set[$i] $d.Range($r.Start + 4, $r.Start + 7).Font
  }
  Save $d 'characters'
  # Paragraphs: borders alone, a pair that shares them, shading, both, and an indented one.
  $d = Fresh
  $d.Content.Text = (1..9 | ForEach-Object { "Paragraph $_ Hxp" }) -join "`r"
  $d.Paragraphs.Item(2).Borders.Enable = 1
  foreach ($i in 4, 5) { $d.Paragraphs.Item($i).Borders.Enable = 1 }
  $d.Paragraphs.Item(7).Shading.BackgroundPatternColor = 14277081
  $d.Paragraphs.Item(9).Borders.Enable = 1; $d.Paragraphs.Item(9).Shading.BackgroundPatternColor = 14277081
  $d.Paragraphs.Item(9).LeftIndent = 36; $d.Paragraphs.Item(9).RightIndent = 36
  Save $d 'paragraphs'
  # Two shaded paragraphs in a row, a border between two others, and raised text at 11 pt.
  $d = Fresh
  $d.Content.Text = (1..7 | ForEach-Object { "Paragraph $_ Hxp" }) -join "`r"
  foreach ($i in 2, 3) { $d.Paragraphs.Item($i).Shading.BackgroundPatternColor = 14277081 }
  $two = $d.Range($d.Paragraphs.Item(5).Range.Start, $d.Paragraphs.Item(6).Range.End)
  $two.ParagraphFormat.Borders.Enable = 1; $two.ParagraphFormat.Borders.Item(-5).LineStyle = 1
  foreach ($i in 1..7) { $d.Paragraphs.Item($i).Range.Font.Size = 11 }
  $r = $d.Paragraphs.Item(1).Range; $d.Range($r.Start, $r.Start + 9).Font.Superscript = -1
  $r = $d.Paragraphs.Item(7).Range; $d.Range($r.Start, $r.Start + 9).Font.Subscript = -1
  Save $d 'more'
} finally { $word.Quit([ref]0); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
