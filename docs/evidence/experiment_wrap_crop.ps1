# What Word writes when a picture's wrapping changes, and when it is cropped or rotated.
# Generated pictures only, nothing saved. Starts its own hidden Word.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$path = Join-Path $env:TEMP 'redink-wrap.png'
$b = New-Object Drawing.Bitmap 200, 100; $b.SetResolution(96, 96); $b.Save($path, [Drawing.Imaging.ImageFormat]::Png); $b.Dispose()
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }
"word pid $($new[0])"
function Drawing($d) {
  $flat = [xml]$d.Content.WordOpenXML
  $x = ($flat.package.part | Where-Object { $_.name -eq '/word/document.xml' }).xmlData.InnerXml -replace ' xmlns(:\w+)?="[^"]*"', '' -replace ' w(p)?14:\w+="[^"]*"', ''
  [regex]::Match($x, '<w:drawing>.*?</w:drawing>').Value -replace '<a:graphic>.*?<pic:blipFill', '<a:graphic>...<pic:blipFill' -replace '<a:blip [^>]*?(/>|>.*?</a:blip>)', '<a:blip/>'
}
# A document with the picture inline in the middle of its second paragraph.
function Fresh {
  $d = $word.Documents.Add()
  $d.PageSetup.PageWidth = 612; $d.PageSetup.LeftMargin = 72; $d.PageSetup.RightMargin = 72
  $long = 'Words that fill a line and then another one, so that the wrapping of text can be seen. ' * 3
  $d.Content.Text = "Heading`r$long`r$long"
  $at = $d.Paragraphs.Item(2).Range.Start + 40
  $null = $d.InlineShapes.AddPicture($path, $false, $true, $d.Range($at, $at))
  $d
}
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  foreach ($k in @(@(0, 'square'), @(1, 'tight'), @(4, 'top and bottom'), @(3, 'in front'), @(5, 'behind'))) {
    $d = Fresh; $s = $d.InlineShapes.Item(1).ConvertToShape()
    "=== inline made floating, as converted: wrap $($s.WrapFormat.Type) left $($s.Left) top $($s.Top) rel $($s.RelativeHorizontalPosition)/$($s.RelativeVerticalPosition)"
    $s.WrapFormat.Type = $k[0]
    "=== $($k[1]): left $($s.Left) top $($s.Top) L/R $($s.WrapFormat.DistanceLeft)/$($s.WrapFormat.DistanceRight) T/B $($s.WrapFormat.DistanceTop)/$($s.WrapFormat.DistanceBottom)"; Drawing $d
    if ($k[0] -eq 0) { $null = $s.ConvertToInlineShape(); "=== back in line"; Drawing $d }
    $d.Close([ref]0)
  }
  $d = Fresh; $p = $d.InlineShapes.Item(1)
  $p.PictureFormat.CropLeft = 15
  "=== crop left 15 pt of 150: $($p.Width) x $($p.Height)"; Drawing $d
  $p.PictureFormat.CropTop = 7.5; $p.PictureFormat.CropRight = 30
  "=== and top 7.5, right 30: $($p.Width) x $($p.Height)"; Drawing $d
  $p.Width = 210
  "=== then width 210: $($p.Width) x $($p.Height), crop $($p.PictureFormat.CropLeft) $($p.PictureFormat.CropTop) $($p.PictureFormat.CropRight)"; Drawing $d
  $d.Close([ref]0)
  foreach ($turn in 90, 30, 180) {
    $d = Fresh; $s = $d.InlineShapes.Item(1).ConvertToShape(); $s.Rotation = $turn
    "=== floating turned $turn : $($s.Width) x $($s.Height) left $($s.Left) top $($s.Top)"; Drawing $d
    $null = $s.ConvertToInlineShape()
    "=== then in line: $($d.InlineShapes.Item(1).Width) x $($d.InlineShapes.Item(1).Height)"; Drawing $d
    $d.Close([ref]0)
  }
  $d = Fresh; $s = $d.InlineShapes.Item(1).ConvertToShape(); $s.Flip(0)
  "=== flipped across"; Drawing $d
  $d.Close([ref]0)
} finally { $word.Quit([ref]0); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word); Remove-Item $path -ErrorAction SilentlyContinue }
