# How Word's paragraph styles and font sizes behave and what it writes. Test text only, nothing saved.
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }
function Part($d, $name) {
  $flat = [xml]$d.Content.WordOpenXML
  ($flat.package.part | Where-Object { $_.name -eq $name }).xmlData.InnerXml -replace ' xmlns:\w+="[^"]*"', '' -replace ' w(14)?:(rsid\w*|paraId|textId)="[^"]*"', ''
}
function Body($d) { $x = Part $d '/word/document.xml'; $x.Substring($x.IndexOf('<w:body')) }
function Show($d) {
  $i = 0
  foreach ($p in $d.Paragraphs) {
    $i++; $f = $p.Range.Font
    "$i : [$($p.Range.Text.TrimEnd("`r"))] style=$($p.Style.NameLocal) size=$($f.Size) bold=$($f.Bold)"
  }
}
try {
  $word.Visible = $true; $word.DisplayAlerts = 0

  "=== 1. Built-in styles of a new document"
  $d = $word.Documents.Add()
  foreach ($id in -1, -2, -3, -4, -63) {   # Normal, Heading 1-3, Title
    $st = $d.Styles.Item($id); $f = $st.Font; $p = $st.ParagraphFormat
    "{0}: font={1} size={2} bold={3} italic={4} before={5} after={6} line={7} rule={8} keepNext={9} next={10}" -f $st.NameLocal, $f.Name, $f.Size, $f.Bold, $f.Italic, $p.SpaceBefore, $p.SpaceAfter, $p.LineSpacing, $p.LineSpacingRule, $p.KeepWithNext, $st.NextParagraphStyle.NameLocal
  }
  $d.Close([ref]0)

  "=== 2. Enter and Backspace around a heading"
  $d = $word.Documents.Add(); $s = $word.Selection
  $s.Style = 'Heading 1'; $s.TypeText("Alpha Beta"); $s.TypeParagraph(); $s.TypeText("after end")
  $d.Range(6, 6).Select(); $s.TypeParagraph()
  "-- Enter at end, then Enter in the middle of the heading"; Show $d
  $d.Paragraphs(3).Range.Select(); $s.Collapse(1); $s.TypeBackspace()
  "-- Backspace at the start of the Normal paragraph"; Show $d
  $d.Range(0, 0).Select(); $s.TypeParagraph()
  "-- Enter at the start of a heading"; Show $d
  Body $d
  $sx = Part $d '/word/styles.xml'
  "-- styles.xml pieces"
  [regex]::Match($sx, '<w:docDefaults.*?</w:docDefaults>').Value
  foreach ($id in 'Normal', 'Heading1', 'Heading2', 'Title') { [regex]::Match($sx, "<w:style [^>]*w:styleId=`"$id`".*?</w:style>").Value }
  $d.Close([ref]0)

  "=== 3. Font size on part of a paragraph, and Grow/Shrink"
  $d = $word.Documents.Add(); $s = $word.Selection
  $s.TypeText("one two three")
  $d.Range(4, 7).Font.Size = 20
  Body $d
  $r = $d.Range(0, 3); $r.Font.Size = 8
  $up = for ($i = 0; $i -lt 16; $i++) { $r.Font.Grow(); $r.Font.Size }
  "Grow from 8: $($up -join ' ')"
  $d.Close([ref]0)

  "=== 4. Vertical positions (Arial, points from the top of the page)"
  $d = $word.Documents.Add()
  $d.Content.Font.Name = 'Arial'; $d.Content.Font.Size = 11
  $pf = $d.Content.ParagraphFormat; $pf.SpaceAfter = 0; $pf.SpaceBefore = 0; $pf.LineSpacingRule = 0
  $d.Content.Text = (@('a','b','c','d','e','f','g','h') -join "`r")
  $d.Paragraphs(2).Range.Font.Size = 24
  $d.Paragraphs(4).SpaceAfter = 10; $d.Paragraphs(5).SpaceBefore = 20
  $d.Paragraphs(7).LineSpacingRule = 5; $d.Paragraphs(7).LineSpacing = 24   # multiple of 2
  $i = 0; foreach ($p in $d.Paragraphs) { $i++; "$i : $($p.Range.Information(6))" }
  # space before at the top of a later page
  $d.Paragraphs(8).SpaceBefore = 30
  $d.Paragraphs(8).PageBreakBefore = -1
  "page $($d.Paragraphs(8).Range.Information(3)) starts its first line at $($d.Paragraphs(8).Range.Information(6)) (space before 30)"
  $d.Close([ref]0)
} finally {
  $word.Quit([ref]0)
  [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
