# What Word does with tab stops: the XML it writes and where the text lands. Test text only, nothing saved.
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

  "=== 1. Left, center, right, decimal and bar stops; XML"
  $d = Plain
  $d.Content.Text = "`tab`tcd`tef`t12.5"
  $t = $d.Paragraphs(1).TabStops
  [void]$t.Add(72, 0); [void]$t.Add(180, 1); [void]$t.Add(288, 2); [void]$t.Add(360, 3); [void]$t.Add(400, 4)
  Places $d 1; Body $d
  $d.Close([ref]0)

  "=== 2. Leaders: none, dots, hyphens, underscore, heavy, middle dot"
  $d = Plain
  $d.Content.Text = "a`tb"
  foreach ($k in 0..5) { $d.Paragraphs(1).TabStops.ClearAll(); [void]$d.Paragraphs(1).TabStops.Add(200, 0, $k); "leader $k : " + [regex]::Match((Body $d), '<w:tabs>.*?</w:tabs>').Value }
  $d.Close([ref]0)

  "=== 3. Decimal stop at 200 with different texts"
  $d = Plain
  $d.Content.Text = "`t12.5`r`t100`r`t1,234.50`r`t.5`r`tabc`r`tv1.2.3`r`t`$12.00 each`r`t(12.5)"
  $d.Content.ParagraphFormat.TabStops.Add(200, 3) | Out-Null
  foreach ($n in 1..8) { Places $d $n }
  $d.Close([ref]0)

  "=== 4. Default stops around a custom one at 100: four tabs"
  $d = Plain
  $d.Content.Text = "a`tb`tc`td`te"
  [void]$d.Paragraphs(1).TabStops.Add(100, 0)
  Places $d 1
  "default stop: $($d.DefaultTabStop)"
  $d.DefaultTabStop = 54; Places $d 1
  [regex]::Match((Xml $d '/word/settings.xml'), '<w:defaultTabStop[^>]*>').Value
  $d.Close([ref]0)

  "=== 5. Right stop: text wider than the room; stop past the right margin (468); tab past the last stop"
  $d = Plain
  $d.Content.Text = "aaaaaaaaaa`tbbbbbbbbbbbbbbbb`r`tright`r`tfar`r$('word ' * 16)`tz`r`tcentred text"
  [void]$d.Paragraphs(1).TabStops.Add(150, 2)
  [void]$d.Paragraphs(2).TabStops.Add(468, 2)
  [void]$d.Paragraphs(3).TabStops.Add(520, 2)
  [void]$d.Paragraphs(5).TabStops.Add(20, 1)
  foreach ($n in 1..5) { "$n : " + (Places $d $n) }
  $d.Close([ref]0)

  "=== 6. With indents, alignment and hanging indent"
  $d = Plain
  $d.Content.Text = "`tx`r`ty`ty2`r1.`titem`ttwo`r`tmid`tend`ra`tb"
  $p = $d.Paragraphs(1); $p.LeftIndent = 54; [void]$p.TabStops.Add(100, 0)
  $p = $d.Paragraphs(2); $p.LeftIndent = 54; [void]$p.TabStops.Add(36, 0)
  $p = $d.Paragraphs(3); $p.LeftIndent = 54; $p.FirstLineIndent = -36; [void]$p.TabStops.Add(200, 0)
  $p = $d.Paragraphs(4); $p.Alignment = 1; [void]$p.TabStops.Add(100, 0)
  $p = $d.Paragraphs(5); $p.Alignment = 2; [void]$p.TabStops.Add(100, 0)
  foreach ($n in 1..5) { "$n : " + (Places $d $n) }
  $d.Close([ref]0)

  "=== 7. A style's stops, and a paragraph that clears one"
  $d = Plain
  $s = $d.Styles.Add('Tabbed', 1); [void]$s.ParagraphFormat.TabStops.Add(100, 0); [void]$s.ParagraphFormat.TabStops.Add(200, 0)
  $d.Content.Text = "`ta`tb"
  $d.Paragraphs(1).Style = 'Tabbed'
  Places $d 1
  $d.Paragraphs(1).TabStops.Item(1).Clear()
  Places $d 1; Body $d
  [void]$d.Paragraphs(1).TabStops.Add(300, 0); Body $d
  $d.Close([ref]0)

  "=== 8. Enter keeps the stops; a table cell"
  $d = Plain
  $d.Content.Text = "a`tb"
  [void]$d.Paragraphs(1).TabStops.Add(100, 0)
  $r = $d.Range($d.Content.End - 1, $d.Content.End - 1); $r.InsertParagraphAfter()
  "stops in paragraph 2: $($d.Paragraphs(2).TabStops.Count)"
  $d.Close([ref]0)
  $d = Plain
  $tb = $d.Tables.Add($d.Range(0, 0), 1, 2)
  $tb.Cell(1, 2).Range.Text = "a`tb"
  [void]$tb.Cell(1, 2).Range.ParagraphFormat.TabStops.Add(60, 0)
  $c = $tb.Cell(1, 2).Range
  "cell text starts {0}; a {1}; b {2}" -f ($c.Information(5) - 72), ($d.Range($c.Start, $c.Start).Information(5) - 72), ($d.Range($c.Start + 2, $c.Start + 2).Information(5) - 72)
  $d.Close([ref]0)
} finally { $word.Quit([ref]0); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
