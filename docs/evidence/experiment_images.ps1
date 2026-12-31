# How Word sizes and lays out inline pictures, and what it writes. Generated pictures only,
# nothing saved.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
function Picture($name, $w, $h, $dpi, $format) {
  $path = Join-Path $env:TEMP "redink-$name"
  $b = New-Object Drawing.Bitmap $w, $h
  $b.SetResolution($dpi, $dpi)
  $g = [Drawing.Graphics]::FromImage($b); $g.Clear([Drawing.Color]::SteelBlue); $g.Dispose()
  $b.Save($path, [Drawing.Imaging.ImageFormat]::$format); $b.Dispose()
  $path
}
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }
function Part($d, $name) {
  $flat = [xml]$d.Content.WordOpenXML
  ($flat.package.part | Where-Object { $_.name -eq $name }).xmlData.InnerXml -replace ' xmlns:\w+="[^"]*"', '' -replace ' w(14|15|16\w*)?:(rsid\w*|paraId|textId)="[^"]*"', ''
}
function At($d, $pos) {
  $d.Range($pos, $pos).Select()
  "x=$($word.Selection.Information(5)) y=$($word.Selection.Information(6)) page=$($word.Selection.Information(3))"
}
function Plain() {
  $d = $word.Documents.Add()
  $d.PageSetup.PageWidth = 612; $d.PageSetup.PageHeight = 792
  $d.PageSetup.LeftMargin = 72; $d.PageSetup.RightMargin = 72; $d.PageSetup.TopMargin = 72; $d.PageSetup.BottomMargin = 72
  $d.Content.Font.Name = 'Arial'; $d.Content.Font.Size = 11
  $pf = $d.Content.ParagraphFormat; $pf.SpaceAfter = 0; $pf.LineSpacingRule = 0
  $word.ActiveWindow.View.Type = 3
  $d
}
$made = @()
try {
  $word.Visible = $true; $word.DisplayAlerts = 0

  "=== 1. Natural size from pixels and resolution"
  foreach ($case in @(@(200,100,96,'Png'), @(200,100,72,'Png'), @(600,300,300,'Png'), @(200,100,96,'Jpeg'),
                      @(2000,1000,96,'Png'), @(400,2000,96,'Png'), @(2000,4000,96,'Png'))) {
    $path = Picture "a.$($case[3])" $case[0] $case[1] $case[2] $case[3]
    $made += $path
    $d = Plain
    $p = $d.InlineShapes.AddPicture($path, $false, $true, $d.Range(0, 0))
    "$($case[0])x$($case[1]) px at $($case[2]) dpi $($case[3]): $($p.Width) x $($p.Height) pt, scale $($p.ScaleWidth)/$($p.ScaleHeight)"
    $d.Close([ref]0)
  }

  "=== 2. Where the lines go: picture alone, with text, and with other line spacing"
  $path = Picture "b.png" 200 100 96 'Png'; $made += $path
  foreach ($spacing in @(@(0, 12), @(1, 18), @(5, 24))) {
    $d = Plain; $s = $word.Selection
    $s.TypeText("before"); $s.TypeParagraph()
    $s.InlineShapes.AddPicture($path) | Out-Null; $s.TypeParagraph()
    $s.TypeText("left ")
    $s.InlineShapes.AddPicture($path) | Out-Null
    $s.TypeText(" right"); $s.TypeParagraph()
    $s.TypeText("after")
    $pf = $d.Content.ParagraphFormat; $pf.LineSpacingRule = $spacing[0]; if ($spacing[0] -eq 5) { $pf.LineSpacing = $spacing[1] }
    $d.Repaginate()
    "-- line spacing rule $($spacing[0]) value $($d.Paragraphs(1).LineSpacing)"
    foreach ($i in 1..4) { $r = $d.Paragraphs($i).Range; "para $i start: $(At $d $r.Start)  end: $(At $d ($r.End - 1))" }
    "after the picture in para 3: $(At $d ($d.Paragraphs(3).Range.Start + 6))"
    if ($spacing[0] -eq 0) {
      $x = Part $d '/word/document.xml'; $x.Substring($x.IndexOf('<w:body'))
      Part $d '/word/_rels/document.xml.rels'
    }
    $d.Close([ref]0)
  }

  "=== 3. In a table cell, and at a page end"
  $d = Plain; $s = $word.Selection
  $t = $d.Tables.Add($s.Range, 1, 3, 1, 0)
  $wide = Picture "c.png" 800 400 96 'Png'; $made += $wide
  $p = $t.Cell(1,2).Range.InlineShapes.AddPicture($wide)
  $d.Repaginate()
  "800x400 px in a cell of $($t.Columns(2).Width) pt: $($p.Width) x $($p.Height) pt; columns now $(($t.Columns | ForEach-Object Width) -join ', ')"
  "cell 1 $(At $d $t.Cell(1,1).Range.Start) | after table $(At $d $t.Range.End)"
  $d.Close([ref]0)

  $d = Plain; $s = $word.Selection
  foreach ($i in 1..45) { $s.TypeText("line $i"); $s.TypeParagraph() }
  $s.InlineShapes.AddPicture($path) | Out-Null; $s.TypeParagraph(); $s.TypeText("after")
  $d.Repaginate()
  "picture paragraph: $(At $d $d.Paragraphs(46).Range.Start) | after: $(At $d $d.Paragraphs(47).Range.Start)"
  $d.Close([ref]0)
} finally {
  $word.Quit([ref]0)
  [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
  $made | Sort-Object -Unique | ForEach-Object { Remove-Item -LiteralPath $_ -Confirm:$false -ErrorAction SilentlyContinue }
}
