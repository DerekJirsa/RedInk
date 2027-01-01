# What Word does with tab stops (second run): the XML it writes and where the text lands. Test text only, nothing saved.
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }
function Xml($d, $part) {
  $flat = [xml]$d.Content.WordOpenXML
  $x = ($flat.package.part | Where-Object { $_.name -eq $part }).xmlData.InnerXml
  $x -replace ' xmlns:\w+="[^"]*"', '' -replace ' w(14)?:(rsid\w*|paraId|textId)="[^"]*"', ''
}
function Body($d) { $x = Xml $d '/word/document.xml'; $x.Substring($x.IndexOf('<w:body'), $x.IndexOf('<w:sectPr') - $x.IndexOf('<w:body')) }
function Plain() {
  $d = $word.Documents.Add()
  $d.PageSetup.PageWidth = 612; $d.PageSetup.LeftMargin = 72; $d.PageSetup.RightMargin = 72
  $d.Content.Font.Name = 'Arial'; $d.Content.Font.Size = 11
  $pf = $d.Content.ParagraphFormat; $pf.SpaceAfter = 0; $pf.LineSpacingRule = 0
  $d
}
# x (points from the text margin) of each character, and a + where a new line starts.
function Places($d, $n) {
  $p = $d.Paragraphs($n).Range; $y = $null; $out = @()
  $d.Repaginate()
  for ($i = $p.Start; $i -lt $p.End - 1; $i++) {
    $t = $d.Range($i, $i + 1).Text -replace "`t", 'T'
    $r = $d.Range($i, $i)
    $x = $r.Information(5) - 72; $cy = $r.Information(6)
    if ($y -ne $null -and $cy -ne $y) { $out += '+' }
    $y = $cy; $out += "$t$([math]::Round($x, 1))"
  }
  $out -join ' '
}
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  $word.Documents.Add() | Out-Null
  function At($d, $i) { $r = $d.Range($i, $i); "{0}/{1}" -f [math]::Round($r.Information(5), 1), [math]::Round($r.Information(7), 1) }
  "=== 9. Raw positions (page / text boundary) of each character, margin 72, indent 54, stop 100"
  $d = Plain
  $d.Content.Text = "`tx`rx"
  $p = $d.Paragraphs(1); $p.LeftIndent = 54; [void]$p.TabStops.Add(100, 0)
  $d.Repaginate()
  "tab $(At $d 0)  x $(At $d 1)  next line $(At $d 3)"
  $d.Close([ref]0)
  "=== 10. Decimal: which period, and commas"
  $d = Plain
  $d.Content.Text = "`ta.b`r`tMr. 5.5`r`t12,5`r`t5. x`r`t12 a.m."
  $d.Content.ParagraphFormat.TabStops.Add(200, 3) | Out-Null
  foreach ($n in 1..5) { Places $d $n }
  $d.Close([ref]0)
  "=== 11. Clearing a style's stop"
  $d = Plain
  $s = $d.Styles.Add('Tabbed', 1); [void]$s.ParagraphFormat.TabStops.Add(100, 0); [void]$s.ParagraphFormat.TabStops.Add(200, 0)
  $d.Content.Text = "`ta`tb"
  $d.Paragraphs(1).Style = 'Tabbed'
  $stops = $d.Paragraphs(1).TabStops
  try { $one = $stops.Item(1); [void]$one.GetType().InvokeMember('Clear', 'InvokeMethod', $null, $one, $null) } catch { "clear: $_" }
  Places $d 1; Body $d
  $d.Close([ref]0)
  "=== 12. Justified line with a tab; right stop beyond the margin, center beyond it"
  $d = Plain
  $d.Content.Text = "a`tbb cc " + ('word ' * 20) + "`r`tfar`r`tfar"
  $d.Paragraphs(1).Alignment = 3; [void]$d.Paragraphs(1).TabStops.Add(100, 0)
  [void]$d.Paragraphs(2).TabStops.Add(520, 1)
  [void]$d.Paragraphs(3).TabStops.Add(520, 0)
  foreach ($n in 1..3) { Places $d $n }
  $d.Close([ref]0)
  "=== 13. A table cell with a stop at 60"
  $d = Plain
  $tb = $d.Tables.Add($d.Range(0, 0), 1, 2)
  $tb.Cell(1, 2).Range.Text = "a`tb"
  $tb.Cell(1, 2).Range.ParagraphFormat.TabStops.Add(60, 0) | Out-Null
  $i = $tb.Cell(1, 2).Range.Start
  "a $(At $d $i)  b $(At $d ($i + 2))"
  $d.Close([ref]0)
} finally { $word.Quit([ref]0); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
