# How Word places floating objects, wraps text around them and moves their anchors. Starts its own Word.
param([Parameter(Mandatory)][string]$Out)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $Out | Out-Null
Add-Type -AssemblyName System.Drawing
$png = "$Out\square.png"
$bmp = New-Object Drawing.Bitmap 200, 100; $g = [Drawing.Graphics]::FromImage($bmp); $g.Clear([Drawing.Color]::SteelBlue); $g.Dispose()
$bmp.Save($png); $bmp.Dispose()
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$mine = @(Get-Process WINWORD | ForEach-Object Id | Where-Object { $before -notcontains $_ })
if ($mine.Count -ne 1) { throw "not exactly one new Word" }
$long = 'Words that fill a line and then another one, so that the wrapping of text can be measured here. ' * 3
# A 100 x 50 picture hung from paragraph $n, made inline first: AddPicture ignores the anchor it is given.
function Float($d, $n, $left, $top, $wrap) {
  $r = $d.Paragraphs.Item($n).Range; $r.Collapse(1)
  $s = $d.InlineShapes.AddPicture($png, $false, $true, $r).ConvertToShape()
  $s.WrapFormat.Type = $wrap; $s.LockAspectRatio = 0; $s.Width = 100; $s.Height = 50
  $s.RelativeHorizontalPosition = 2; $s.RelativeVerticalPosition = 2; $s.Left = $left; $s.Top = $top
  $s
}
function State($d, $what) {
  $d.Repaginate()
  "-- $what  (shapes $($d.Shapes.Count), pages $($d.ComputeStatistics(2)))"
  $i = 0
  foreach ($p in $d.Paragraphs) { $i++; $t = $p.Range.Text.Replace("`r", ''); if ($t.Length -gt 30) { $t = $t.Substring(0, 30) }; "  $i [$t] at $($p.Range.Information(6))" }
  foreach ($s in $d.Shapes) { "  shape: anchor [$($s.Anchor.Paragraphs.Item(1).Range.Text.Trim() -replace '^(.{0,24}).*', '$1')] left $($s.Left) top $($s.Top) rel $($s.RelativeHorizontalPosition)/$($s.RelativeVerticalPosition) wrap $($s.WrapFormat.Type)" }
}
# Where each line of paragraph $n begins: its height on the page and from the left.
function Lines($d, $n) {
  $r = $d.Paragraphs.Item($n).Range; $last = -1
  for ($c = $r.Start; $c -lt $r.End - 1; $c++) {
    $at = $d.Range($c, $c); $y = $at.Information(6); $x = $at.Information(5)
    if ($y -ne $last) { "    line from char $($c - $r.Start): x $x y $y"; $last = $y }
  }
}
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  # Each kind of wrapping, a 100 x 50 picture 150 from the column's left and 10 below its paragraph.
  foreach ($k in @(@(0, 'square'), @(4, 'topbottom'), @(3, 'none'), @(1, 'tight'))) {
    $d = $word.Documents.Add(); $d.Content.Text = "Heading`r$long`r$long`rlast"
    $s = Float $d 2 150 10 $k[0]
    State $d $k[1]; Lines $d 2; "    distances L $($s.WrapFormat.DistanceLeft) R $($s.WrapFormat.DistanceRight) T $($s.WrapFormat.DistanceTop) B $($s.WrapFormat.DistanceBottom)"
    $d.SaveAs2("$Out\$($k[1]).docx", 16); $d.Close([ref]0)
  }
  # A picture at the left edge and one near the right edge.
  foreach ($k in @(@(0, 'atleft'), @(368, 'atright'))) {
    $d = $word.Documents.Add(); $d.Content.Text = "Heading`r$long`rlast"
    $s = Float $d 2 $k[0] 10 0
    State $d $k[1]; Lines $d 2; $d.SaveAs2("$Out\$($k[1]).docx", 16); $d.Close([ref]0)
  }
  # Wide enough that no text fits beside it, and one placed against the page.
  $d = $word.Documents.Add(); $d.Content.Text = "Heading`r$long`rlast"; $s = Float $d 2 0 10 0; $s.Width = 460; State $d 'too wide to stand beside'; Lines $d 2; $d.Close([ref]0)
  $d = $word.Documents.Add(); $d.Content.Text = "Heading`r$long`rlast"; $s = Float $d 2 0 0 3; $s.RelativeHorizontalPosition = 1; $s.RelativeVerticalPosition = 1; $s.Left = 30; $s.Top = 40; State $d 'against the page'; $d.SaveAs2("$Out\page.docx", 16); $d.Close([ref]0)
  $d = $word.Documents.Add(); $d.Content.Text = "Heading`r$long`rlast"; $s = Float $d 2 150 30 0; State $d 'square, 30 below'; Lines $d 2; $d.Close([ref]0)
  # "one", "two words" (anchor), "three": what happens to the anchor.
  function Fresh {
    $d = $word.Documents.Add(); $d.Content.Text = "one`rtwo words`rthree"
    $null = Float $d 2 250 10 3
    $d
  }
  function P($d, $n) { $d.Paragraphs.Item($n).Range }
  $edits = [ordered]@{
    'type at its start'            = { param($d, $s) $a = (P $d 2).Start; $s.SetRange($a, $a); $s.TypeText('X') }
    'Enter at its start'           = { param($d, $s) $a = (P $d 2).Start; $s.SetRange($a, $a); $s.TypeParagraph() }
    'Enter in it'                  = { param($d, $s) $a = (P $d 2).Start + 3; $s.SetRange($a, $a); $s.TypeParagraph() }
    'Enter at its end'             = { param($d, $s) $a = (P $d 2).End - 1; $s.SetRange($a, $a); $s.TypeParagraph() }
    'Backspace at its start'       = { param($d, $s) $a = (P $d 2).Start; $s.SetRange($a, $a); $null = $s.TypeBackspace() }
    'Backspace after it'           = { param($d, $s) $a = (P $d 3).Start; $s.SetRange($a, $a); $null = $s.TypeBackspace() }
    'Delete its text'              = { param($d, $s) $r = P $d 2; $s.SetRange($r.Start, $r.End - 1); $null = $s.Delete() }
    'Delete the whole paragraph'   = { param($d, $s) $r = P $d 2; $s.SetRange($r.Start, $r.End); $null = $s.Delete() }
    'type over the whole paragraph' = { param($d, $s) $r = P $d 2; $s.SetRange($r.Start, $r.End); $s.TypeText('Z') }
    'delete from one into three'   = { param($d, $s) $s.SetRange(1, (P $d 3).Start + 1); $null = $s.Delete() }
    'copy it to the end'           = { param($d, $s) (P $d 2).Copy(); $a = $d.Content.End - 1; $s.SetRange($a, $a); $s.Paste() }
  }
  foreach ($name in $edits.Keys) { $d = Fresh; & $edits[$name] $d $word.Selection; State $d $name; $d.Close([ref]0) }
} finally { $word.Quit([ref]0); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
