# How far apart Word sets table rows for each border width, and on which shading it turns
# automatic text white. Starts its own Word.
param([Parameter(Mandatory)][string]$Out)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $Out | Out-Null
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
if (@(Get-Process WINWORD | ForEach-Object Id | Where-Object { $before -notcontains $_ }).Count -ne 1) { throw "not exactly one new Word" }
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  $d = $word.Documents.Add()
  # Row pitch in points: borders of each style and width (eighths of a point), and none.
  foreach ($case in @(@(0,0), @(1,4), @(1,12), @(1,24), @(1,48), @(7,4), @(7,12))) {
    $d.Content.InsertParagraphAfter()
    $t = $d.Tables.Add($d.Paragraphs($d.Paragraphs.Count).Range, 3, 1)
    if ($case[0] -eq 0) { $t.Borders.Enable = 0 } else {
      foreach ($side in -1, -2, -3, -4, -5) { $b = $t.Borders.Item($side); $b.LineStyle = $case[0]; $b.LineWidth = $case[1] }
    }
    foreach ($r in 1..3) { $t.Cell($r,1).Range.Text = "x" }
    $y = foreach ($r in 1..3) { $t.Cell($r,1).Range.Characters(1).Information(6) }
    $after = $t.Range.Duplicate; $after.Collapse(0)
    $p = $t.Cell(1,1).Range.Paragraphs(1).Format
    "style $($case[0]) size $($case[1]) : y $($y -join ' ') next $($after.Information(6)) after $($p.SpaceAfter) line $($p.LineSpacing)"
  }
  $d.Close([ref]0)
  # Automatic text colour on shading.
  $d = $word.Documents.Add()
  $fills = '000000','1F1F1F','333333','404040','4D4D4D','595959','666666','737373','808080','000080','1F3864','2F5496','4472C4','0000FF','800000','C00000','FF0000','006400','00FF00','7030A0','FFFF00'
  $t = $d.Tables.Add($d.Paragraphs(1).Range, $fills.Count, 1)
  for ($i = 0; $i -lt $fills.Count; $i++) {
    $h = $fills[$i]; $c = $t.Cell($i+1,1)
    $c.Range.Text = "fill $h"
    $c.Shading.BackgroundPatternColor = [Convert]::ToInt32($h.Substring(4,2) + $h.Substring(2,2) + $h.Substring(0,2), 16)
  }
  $d.ExportAsFixedFormat("$Out\auto.pdf", 17)
  $d.Close([ref]0)
} finally { $word.Quit([ref]0); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
