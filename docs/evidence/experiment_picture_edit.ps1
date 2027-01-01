# What Word writes when a picture is resized or moved. Generated pictures only, nothing saved.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$path = Join-Path $env:TEMP 'redink-edit.png'
$b = New-Object Drawing.Bitmap 200, 100; $b.SetResolution(96, 96); $b.Save($path, [Drawing.Imaging.ImageFormat]::Png); $b.Dispose()
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }
function Drawing($d) {
  $flat = [xml]$d.Content.WordOpenXML
  $x = ($flat.package.part | Where-Object { $_.name -eq '/word/document.xml' }).xmlData.InnerXml -replace ' xmlns(:\w+)?="[^"]*"', '' -replace ' w(p)?14:\w+="[^"]*"', ''
  [regex]::Match($x, '<w:drawing>.*?</w:drawing>').Value -replace '<a:graphic>.*?<pic:spPr', '<a:graphic>...<pic:spPr'
}
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  $d = $word.Documents.Add()
  $d.PageSetup.PageWidth = 612; $d.PageSetup.LeftMargin = 72; $d.PageSetup.RightMargin = 72
  $p = $d.InlineShapes.AddPicture($path, $false, $true, $d.Range(0, 0))
  "=== inline as inserted (150 x 75 pt), lock aspect $($p.LockAspectRatio)"; Drawing $d
  $p.Width = 300
  "=== width set to 300: $($p.Width) x $($p.Height)"; Drawing $d
  $p.LockAspectRatio = 0; $p.Height = 40
  "=== unlocked, height 40: $($p.Width) x $($p.Height)"; Drawing $d
  $p.Width = 900
  "=== width 900 on a 468 pt text area: $($p.Width) x $($p.Height)"
  $p.Width = 100; $p.Height = 50
  $s = $p.ConvertToShape()
  $s.WrapFormat.Type = 0
  "=== floating, square wrap: left $($s.Left) top $($s.Top) relH $($s.RelativeHorizontalPosition) relV $($s.RelativeVerticalPosition)"; Drawing $d
  $s.Left = 200; $s.Top = 36
  "=== moved to 200, 36"; Drawing $d
  $s.Left = -999995
  "=== aligned center"; Drawing $d
  $d.Close([ref]0)
} finally { $word.Quit([ref]0); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word); Remove-Item $path -ErrorAction SilentlyContinue }
