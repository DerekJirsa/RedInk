# How Word aligns and indents paragraphs, and what it writes. Test text only, nothing saved.
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }
function Body($d) {
  $flat = [xml]$d.Content.WordOpenXML
  $x = ($flat.package.part | Where-Object { $_.name -eq '/word/document.xml' }).xmlData.InnerXml -replace ' xmlns:\w+="[^"]*"', '' -replace ' w(14)?:(rsid\w*|paraId|textId)="[^"]*"', ''
  $x.Substring($x.IndexOf('<w:body'))
}
function Plain() {
  $d = $word.Documents.Add()
  $d.PageSetup.PageWidth = 612; $d.PageSetup.LeftMargin = 72; $d.PageSetup.RightMargin = 72
  $d.Content.Font.Name = 'Arial'; $d.Content.Font.Size = 11
  $pf = $d.Content.ParagraphFormat; $pf.SpaceAfter = 0; $pf.LineSpacingRule = 0
  $d
}
# Where each line of the paragraph starts and ends: x of its first and last character.
function Lines($d, $n) {
  $p = $d.Paragraphs($n).Range
  $out = @(); $y = $null; $first = 0; $lastX = 0; $text = ''
  # Positions are only right for a selected point in print layout.
  $word.ActiveWindow.View.Type = 3; $d.Repaginate()
  for ($i = $p.Start; $i -lt $p.End; $i++) {
    $t = $d.Range($i, $i + 1).Text
    $d.Range($i, $i).Select()
    $cx = $word.Selection.Information(5); $cy = $word.Selection.Information(6)
    if ($y -ne $null -and $cy -ne $y) { $out += "[$first..$lastX '$text']"; $text = '' ; $y = $null }
    if ($y -eq $null) { $y = $cy; $first = $cx }
    $lastX = $cx; $text += ($t -replace "`r", '{P}' -replace "`t", '{T}' -replace "`v", '{BR}')
  }
  $out += "[$first..$lastX '$text']"
  $out -join "`n   "
}
try {
  $word.Visible = $true; $word.DisplayAlerts = 0
  $long = ('alpha beta gamma delta epsilon ' * 6).Trim()

  "=== 1. Alignment (text from x=72 to 540): x of first and last character of each line"
  $d = Plain
  $d.Content.Text = (@($long, $long, $long, "short   ", "one two`vthree four five", $long) -join "`r")
  $d.Paragraphs(1).Alignment = 0; $d.Paragraphs(2).Alignment = 1; $d.Paragraphs(3).Alignment = 3
  $d.Paragraphs(4).Alignment = 2; $d.Paragraphs(5).Alignment = 3; $d.Paragraphs(6).Alignment = 2
  foreach ($n in 1..6) { "$n align=$($d.Paragraphs($n).Alignment):"; "   " + (Lines $d $n) }
  $d.Close([ref]0)

  "=== 2. Indents"
  $d = Plain
  $d.Content.Text = (@($long, $long, $long, "a`tb", "`tb", $long) -join "`r")
  $p = $d.Paragraphs(1); $p.LeftIndent = 36; $p.RightIndent = 72; $p.FirstLineIndent = 36
  $p = $d.Paragraphs(2); $p.LeftIndent = 72; $p.FirstLineIndent = -36
  $p = $d.Paragraphs(3); $p.LeftIndent = -36
  $p = $d.Paragraphs(4); $p.LeftIndent = 54; $p.FirstLineIndent = -36
  $p = $d.Paragraphs(5); $p.LeftIndent = 18
  $p = $d.Paragraphs(6); $p.Alignment = 1; $p.LeftIndent = 144
  foreach ($n in 1..6) { "$n :"; "   " + (Lines $d $n) }
  $d.Close([ref]0)

  "=== 3. Increase/Decrease Indent, and the keyboard commands"
  $d = Plain
  $d.Content.Text = $long
  function State() { $p = $d.Paragraphs(1); "left=$($p.LeftIndent) first=$($p.FirstLineIndent)" }
  $d.Range(0, 0).Select()
  foreach ($c in 'Indent','Indent','Outdent','Outdent','Outdent') { $d.Paragraphs(1).$c(); "$c : $(State)" }
  $d.Paragraphs(1).LeftIndent = 10; $d.Paragraphs(1).Indent(); "Indent from 10 : $(State)"
  $d.Paragraphs(1).LeftIndent = 50; $d.Paragraphs(1).Outdent(); "Outdent from 50 : $(State)"
  $d.Paragraphs(1).LeftIndent = 0
  foreach ($count in 1, 1, -1) {
    $pf = $d.Paragraphs(1).Range.ParagraphFormat
    try {
      [void][System.__ComObject].InvokeMember('TabHangingIndent', [Reflection.BindingFlags]::InvokeMethod, $null, $pf, @([int16]$count))
      "TabHangingIndent($count) : $(State)"
    } catch { "TabHangingIndent($count) could not be called from PowerShell" }
  }
  $d.Close([ref]0)

  "=== 4. What Enter, Tab and Backspace do"
  $d = Plain; $s = $word.Selection
  $s.ParagraphFormat.Alignment = 1; $s.ParagraphFormat.LeftIndent = 36; $s.ParagraphFormat.FirstLineIndent = 36
  $s.TypeText("first"); $s.TypeParagraph(); $s.TypeText("second")
  foreach ($p in $d.Paragraphs) { "align=$($p.Alignment) left=$($p.LeftIndent) first=$($p.FirstLineIndent)" }
  $s.HomeKey(5) | Out-Null
  "-- Backspace at the start of an indented paragraph"
  foreach ($i in 1..3) { $s.TypeBackspace(); "paragraphs=$($d.Paragraphs.Count) left=$($s.ParagraphFormat.LeftIndent) first=$($s.ParagraphFormat.FirstLineIndent) align=$($s.ParagraphFormat.Alignment)" }
  $d.Close([ref]0)
  "Options: TabIndentKey=$($word.Options.TabIndentKey) defaultTabStop=36"
} finally {
  $word.Quit([ref]0)
  [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
