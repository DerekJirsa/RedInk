# How Word makes and numbers lists, and what it writes. Test text only, nothing saved.
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }
function Part($d, $name) {
  $flat = [xml]$d.Content.WordOpenXML
  ($flat.package.part | Where-Object { $_.name -eq $name }).xmlData.InnerXml -replace ' xmlns:\w+="[^"]*"', '' -replace ' w(14|15|16\w*)?:(rsid\w*|paraId|textId|durableId|restartNumberingAfterBreak|tplc|tentative)="[^"]*"', ''
}
function Body($d) { $x = Part $d '/word/document.xml'; $x.Substring($x.IndexOf('<w:body')) }
function Show($d) {
  $word.ActiveWindow.View.Type = 3; $d.Repaginate()
  $i = 0
  foreach ($p in $d.Paragraphs) {
    $i++; $r = $p.Range; $lf = $r.ListFormat
    $d.Range($r.Start, $r.Start).Select(); $tx = $word.Selection.Information(5)
    $mark = if ($lf.ListString) { ($lf.ListString.ToCharArray() | ForEach-Object { if ([int]$_ -lt 128) { "$_" } else { 'U+{0:X4}' -f [int]$_ } }) -join '' } else { '' }
    "$i : mark=[$mark] type=$($lf.ListType) level=$(if ($lf.ListType) { $lf.ListLevelNumber }) left=$($p.LeftIndent) first=$($p.FirstLineIndent) textX=$tx style=$($p.Style.NameLocal) [$($r.Text.TrimEnd("`r"))]"
  }
}
function Plain() {
  $d = $word.Documents.Add()
  $d.PageSetup.LeftMargin = 72
  $d.Content.Font.Name = 'Arial'; $d.Content.Font.Size = 11
  $pf = $d.Content.ParagraphFormat; $pf.SpaceAfter = 0; $pf.LineSpacingRule = 0
  $d
}
try {
  $word.Visible = $true; $word.DisplayAlerts = 0

  "=== 1. Bullets button, then typing and Enter"
  $d = Plain; $s = $word.Selection
  $s.Range.ListFormat.ApplyBulletDefault()
  $s.TypeText("one"); $s.TypeParagraph(); $s.TypeText("two"); $s.TypeParagraph()
  "-- after Enter on a filled item"; Show $d
  $s.Range.ListFormat.ListIndent(); $s.TypeText("deeper"); $s.TypeParagraph(); $s.Range.ListFormat.ListIndent(); $s.TypeText("deepest")
  "-- two levels in"; Show $d
  Body $d
  "-- numbering part"
  Part $d '/word/numbering.xml'
  "-- List Paragraph style"
  [regex]::Match((Part $d '/word/styles.xml'), '<w:style [^>]*w:styleId="ListParagraph".*?</w:style>').Value
  $d.Close([ref]0)

  "=== 2. Numbering: levels, continuing and restarting"
  $d = Plain; $s = $word.Selection
  $d.Content.Text = (@('a','b','c','d','e','plain','f','g') -join "`r")
  $d.Range($d.Paragraphs(1).Range.Start, $d.Paragraphs(5).Range.End).ListFormat.ApplyNumberDefault()
  $d.Paragraphs(2).Range.ListFormat.ListIndent(); $d.Paragraphs(3).Range.ListFormat.ListIndent()
  $d.Paragraphs(3).Range.ListFormat.ListIndent()
  "-- a, then b and c one level in, c two levels in"; Show $d
  $d.Range($d.Paragraphs(7).Range.Start, $d.Paragraphs(8).Range.End).ListFormat.ApplyNumberDefault()
  "-- a second stretch after a plain paragraph"; Show $d
  Body $d
  Part $d '/word/numbering.xml'
  $d.Close([ref]0)

  "=== 3. Enter and Backspace on an empty item, and the button again"
  $d = Plain; $s = $word.Selection
  $s.Range.ListFormat.ApplyNumberDefault()
  $s.TypeText("one"); $s.TypeParagraph(); $s.Range.ListFormat.ListIndent(); $s.TypeText("sub"); $s.TypeParagraph()
  "-- before"; Show $d
  $s.TypeParagraph(); "-- Enter on an empty level 2 item"; Show $d
  $s.TypeParagraph(); "-- Enter again on the empty item"; Show $d
  $s.Range.ListFormat.ApplyNumberDefault(); $s.TypeText("x"); $s.HomeKey(5) | Out-Null; $s.TypeBackspace()
  "-- Backspace at the start of an item"; Show $d
  $s.Range.ListFormat.ApplyNumberDefault(); "-- the number button on it"; Show $d
  $d.Paragraphs(1).Range.ListFormat.ApplyNumberDefault(); "-- the number button on a numbered item"; Show $d
  $d.Close([ref]0)

  "=== 4. Numbers of two digits, and a long item that wraps"
  $d = Plain
  $d.Content.Text = (@(1..11 | ForEach-Object { "item $_" }) -join "`r")
  $d.Content.ListFormat.ApplyNumberDefault()
  $d.Paragraphs(11).Range.InsertAfter((' word' * 30))
  "-- "; Show $d
  $r = $d.Paragraphs(11).Range
  $word.ActiveWindow.View.Type = 3
  $seen = @{}
  for ($i = $r.Start; $i -lt $r.End; $i += 4) { $d.Range($i, $i).Select(); $y = $word.Selection.Information(6); if (-not $seen[$y]) { $seen[$y] = 1; "line at y=$y starts near x=$($word.Selection.Information(5))" } }
  $d.Close([ref]0)
} finally {
  $word.Quit([ref]0)
  [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
