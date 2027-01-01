# What Word writes for inserted shapes, and their defaults.
param([Parameter(Mandatory)][string]$Out)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $Out | Out-Null
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | ForEach-Object Id)
"new word pids: $new"
$word.DisplayAlerts = 0
try {
  $doc = $word.Documents.Add()
  $doc.Content.Text = "Shapes"
  # msoAutoShapeType numbers
  $types = @{ rect=1; parallelogram=2; trapezoid=3; diamond=4; roundRect=5; octagon=6; triangle=7; rtTriangle=8; ellipse=9; hexagon=10
    plus=11; pentagon=12; can=13; cube=14; donut=18; heart=21; bolt=22; sun=23; moon=24; rightArrow=33; leftArrow=34; upArrow=35; downArrow=36
    leftRightArrow=37; upDownArrow=38; chevron=52; homePlate=51; process=61; decision=63; data=64; document=67; terminator=69
    star4=91; star5=92; wedgeRect=105; wedgeEllipse=107; mathPlus=163; mathMinus=164; mathEqual=167 }
  $y = 20
  foreach ($k in $types.Keys) {
    try { $s = $doc.Shapes.AddShape($types[$k], 72, $y, 72, 72); $s.Name = $k } catch { "no $k : $_" }
    $y += 5
  }
  $l = $doc.Shapes.AddLine(72, 300, 216, 360); $l.Name = 'line'
  $a = $doc.Shapes.AddLine(216, 300, 72, 360); $a.Name = 'arrow'; $a.Line.EndArrowheadStyle = 2
  $s = $doc.Shapes.AddShape(1, 100, 400, 144, 72); $s.Name = 'styled'
  $s.Fill.ForeColor.RGB = 255; $s.Line.ForeColor.RGB = 65280; $s.Line.Weight = 3; $s.Rotation = 30
  $s.TextFrame.TextRange.Text = 'Inside'
  $n = $doc.Shapes.AddShape(1, 100, 500, 72, 72); $n.Name = 'bare'; $n.Fill.Visible = 0; $n.Line.Visible = 0
  $f = $doc.Shapes.Item('rect')
  "rect wrap=$($f.WrapFormat.Type) relH=$($f.RelativeHorizontalPosition) relV=$($f.RelativeVerticalPosition) weight=$($f.Line.Weight) fill=$($f.Fill.ForeColor.RGB) line=$($f.Line.ForeColor.RGB) zorder=$($f.ZOrderPosition)"
  "line weight=$($l.Line.Weight) color=$($l.Line.ForeColor.RGB)"
  try { $doc.SaveAs2([string](Join-Path $Out "shapes.docx"), 16); "saved" } catch { "save failed: $_" }
  $doc.Close([ref]0)
} finally { $word.Quit([ref]0) }
