# What Word writes for turned objects, text boxes, WordArt, icons, charts and SmartArt.
param([Parameter(Mandatory)][string]$Out)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $Out | Out-Null

# A drawing of our own stands in for one of Word's icons: a ring and a tick.
$svg = Join-Path $Out 'icon.svg'
@'
<svg xmlns="http://www.w3.org/2000/svg" width="96" height="96" viewBox="0 0 96 96">
  <path d="M48 6a42 42 0 1 0 0 84a42 42 0 1 0 0-84zm0 10a32 32 0 1 1 0 64a32 32 0 1 1 0-64z"/>
  <path d="M30 48l12 12l24-26l7 7l-31 33l-19-19z"/>
</svg>
'@ | Set-Content -Encoding ascii $svg

$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$excelBefore = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $before -notcontains $_.Id } | ForEach-Object Id)
"new word pids: $new"
if ($new.Count -ne 1) { throw "expected one new Word process" }
$word.DisplayAlerts = 0

function Save-Both($doc, $name) {
  try { $doc.SaveAs2([string](Join-Path $Out "$name.docx"), 16); "saved $name" } catch { "save failed: $_" }
  try { $doc.SaveAs2([string](Join-Path $Out "$name.pdf"), 17); "pdf $name" } catch { "pdf failed: $_" }
  $doc.Close([ref]0)
}

try {
  # Turned shape and picture, a text box, WordArt made two ways.
  $doc = $word.Documents.Add()
  $doc.Content.Text = "Objects"
  $s = $doc.Shapes.AddShape(1, 72, 90, 144, 72); $s.Name = 'turned'; $s.Rotation = 30
  $s.TextFrame.TextRange.Text = 'Turned words'
  $bmp = Join-Path $Out 'square.bmp'
  Add-Type -AssemblyName System.Drawing
  $b = New-Object System.Drawing.Bitmap 120, 80
  $g = [System.Drawing.Graphics]::FromImage($b); $g.Clear([System.Drawing.Color]::SteelBlue); $g.FillRectangle([System.Drawing.Brushes]::Gold, 0, 0, 40, 30); $g.Dispose()
  $b.Save($bmp, [System.Drawing.Imaging.ImageFormat]::Bmp); $b.Dispose()
  $p = $doc.Shapes.AddPicture($bmp, $false, $true, 300, 90, 90, 60); $p.Name = 'picture'; $p.Rotation = 45
  "turned: left=$($s.Left) top=$($s.Top) w=$($s.Width) h=$($s.Height)"
  $t = $doc.Shapes.AddTextbox(1, 72, 220, 180, 80); $t.Name = 'box'
  $t.TextFrame.TextRange.Text = "First line of a text box.`rSecond paragraph."
  "box: fill=$($t.Fill.Visible) color=$($t.Fill.ForeColor.RGB) line=$($t.Line.Visible) weight=$($t.Line.Weight) wrap=$($t.WrapFormat.Type) margins=$($t.TextFrame.MarginLeft),$($t.TextFrame.MarginTop) autosize=$($t.TextFrame.AutoSize)"
  $w = $doc.Shapes.AddTextEffect(0, 'Word Art', 'Calibri', 36, 0, 0, 72, 340); $w.Name = 'effect'
  "effect: type=$($w.Type) w=$($w.Width) h=$($w.Height)"
  $m = $doc.Shapes.AddTextbox(1, 72, 440, 300, 70); $m.Name = 'modern'
  $m.Line.Visible = 0; $m.Fill.Visible = 0
  $r = $m.TextFrame.TextRange; $r.Text = 'Your text here'; $r.Font.Size = 36; $r.Font.Bold = 1
  try {
    $f = $m.TextFrame.TextRange.Font
    $f.Fill.ForeColor.RGB = 0xC47244; $f.Line.Visible = -1; $f.Line.ForeColor.RGB = 0x512C17; $f.TextShadow.Visible = -1
  } catch { "text effects: $_" }
  Save-Both $doc 'objects'

  # An icon is a picture with a drawing beside it.
  $doc = $word.Documents.Add()
  $doc.Content.Text = "Icon "
  $end = $doc.Range(5, 5)
  try { $i = $doc.InlineShapes.AddPicture($svg, $false, $true, $end); "icon: type=$($i.Type) w=$($i.Width) h=$($i.Height)" } catch { "no svg: $_" }
  Save-Both $doc 'icon'

  # Charts: a column, a line and a pie, with the data Word starts from.
  foreach ($c in @(@{ n = 'column'; t = 51 }, @{ n = 'bar'; t = 57 }, @{ n = 'line'; t = 4 }, @{ n = 'pie'; t = 5 })) {
    $doc = $word.Documents.Add()
    try {
      $i = $doc.InlineShapes.AddChart2(-1, $c.t)
      "chart $($c.n): w=$($i.Width) h=$($i.Height)"
      try { $i.Chart.ChartData.Workbook.Close() } catch {}
    } catch { "no chart $($c.n): $_" }
    Save-Both $doc "chart-$($c.n)"
  }

  # SmartArt: a list, a process, a cycle and a hierarchy.
  # The list of layouts is empty until a document has been open.
  $null = $word.Documents.Add()
  "smartart layouts: $($word.SmartArtLayouts.Count)"
  $wanted = @('default', 'process1', 'cycle2', 'hierarchy1', 'vList2')
  foreach ($k in $wanted) {
    try { $layout = $word.SmartArtLayouts.Item("urn:microsoft.com/office/officeart/2005/8/layout/$k") } catch { $layout = $null }
    if ($null -eq $layout) { "no layout $k"; continue }
    $doc = $word.Documents.Add()
    try {
      $i = $doc.InlineShapes.AddSmartArt($layout)
      "smartart $k ($($layout.Name)): w=$($i.Width) h=$($i.Height) nodes=$($i.SmartArt.AllNodes.Count)"
      $n = 1
      foreach ($node in @($i.SmartArt.AllNodes)) { $node.TextFrame2.TextRange.Text = "Item $n"; $n++ }
    } catch { "no smartart $k : $_" }
    Save-Both $doc "smartart-$k"
  }
} finally {
  $word.Quit([ref]0)
  Start-Sleep 3
  $left = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $excelBefore -notcontains $_.Id } | ForEach-Object Id)
  "new excel processes left: $left"
}
