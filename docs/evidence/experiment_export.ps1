# What Word writes as plain text, filtered web page, rich text and template, from one sample.
# Starts its own hidden Word and writes only into the folder given.
param([Parameter(Mandatory)][string]$Out)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$png = "$Out\square.png"
$b = New-Object Drawing.Bitmap 60, 30; $b.SetResolution(96, 96); $b.Save($png, [Drawing.Imaging.ImageFormat]::Png); $b.Dispose()
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "no separate Word" }
"word pid $($new[0])"
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  $d = $word.Documents.Add()
  $d.Content.Text = "Title`rBold italic under, caf$([char]0xE9) $([char]0x20AC) $([char]0x201C)q$([char]0x201D) {a\b}`rone`rtwo`rfirst`rsecond`r`ra`tb $([char]11)broken`rlink here`rnoted`rlast"
  $d.Paragraphs.Item(1).Style = 'Heading 1'
  $r = $d.Paragraphs.Item(2).Range
  $d.Range($r.Start, $r.Start + 4).Bold = 1; $d.Range($r.Start + 5, $r.Start + 11).Italic = 1; $d.Range($r.Start + 12, $r.Start + 17).Underline = 1
  $d.Range($d.Paragraphs.Item(3).Range.Start, $d.Paragraphs.Item(4).Range.End).ListFormat.ApplyBulletDefault()
  $d.Range($d.Paragraphs.Item(5).Range.Start, $d.Paragraphs.Item(6).Range.End).ListFormat.ApplyNumberDefault()
  $at = $d.Paragraphs.Item(7).Range; $at.Collapse(1)
  $t = $d.Tables.Add($at, 2, 2); $t.Borders.Enable = 1
  $t.Cell(1,1).Range.Text = 'A1'; $t.Cell(1,2).Range.Text = 'B1'; $t.Cell(2,1).Range.Text = 'A2'; $t.Cell(2,2).Range.Text = 'B2'
  function Para($text) { foreach ($p in $d.Paragraphs) { if ($p.Range.Text.StartsWith($text)) { return $p.Range } } }
  $l = Para 'link here'; $null = $d.Hyperlinks.Add($d.Range($l.Start, $l.Start + 4), 'https://example.com/')
  $n = Para 'noted'; $null = $d.Footnotes.Add($d.Range($n.Start + 5, $n.Start + 5), '', 'The note.')
  $e = Para 'last'; $e.Collapse(1); $null = $d.InlineShapes.AddPicture($png, $false, $true, $e)
  $d.Sections.Item(1).Headers.Item(1).Range.Text = 'Header text'
  $d.SaveAs2("$Out\word.docx", 16)
  foreach ($f in @(@(2, 'ansi.txt'), @(7, 'unicode.txt'), @(6, 'word.rtf'), @(10, 'word.htm'), @(14, 'word.dotx'))) {
    $c = $word.Documents.Open("$Out\word.docx", $false, $false)
    $c.SaveAs2("$Out\$($f[1])", $f[0]); $c.Close([ref]0)
  }
  "text encoding asked for by default: $($d.TextEncoding), line ending $($d.TextLineEnding)"
  $d.Close([ref]0)
} finally { $word.Quit([ref]0); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
