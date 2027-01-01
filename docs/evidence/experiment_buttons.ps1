# What Word's Home tab buttons for strikethrough, subscript, superscript, shading and borders write,
# and what they do to a selection that already has some of it. Starts its own Word.
param([Parameter(Mandatory)][string]$Out)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $Out | Out-Null
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
if (@(Get-Process WINWORD | ForEach-Object Id | Where-Object { $before -notcontains $_ }).Count -ne 1) { throw "not exactly one new Word" }
# The paragraphs of the body as Word stores them, without ids.
function Body($d) {
  $x = [xml]$d.Content.WordOpenXML
  $ns = New-Object Xml.XmlNamespaceManager $x.NameTable
  $ns.AddNamespace('w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main')
  ($x.SelectNodes('//w:body/w:p', $ns) | ForEach-Object { $_.InnerXml -replace ' xmlns:\w+="[^"]*"', '' -replace ' w(14)?:(rsid\w*|paraId|textId)="[^"]*"', '' }) -join ' / '
}
function Fill($d, [string[]]$lines) { $d.Content.Text = $lines -join "`r" }
function Sel($d, $a, $b) { $d.Range($a, $b).Select() }
function Press($d, $name) {
  try { $word.CommandBars.ExecuteMso($name); "$name -> $(Body $d)" } catch { "$name FAILED $($_.Exception.Message)" }
}
function Pressed($name) { try { $word.CommandBars.GetPressedMso($name) } catch { "?" } }
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  $d = $word.Documents.Add()
  "--- character buttons on 'abcdef ghij'"
  foreach ($name in 'Strikethrough', 'Subscript', 'Superscript') {
    Fill $d 'abcdef ghij'; $d.Content.Font.Reset()
    Sel $d 1 3; Press $d $name
    # A selection that has it only in part.
    Sel $d 0 6; "pressed on mixed: $(Pressed $name)"; Press $d $name
    "pressed on all: $(Pressed $name)"; Press $d $name
  }
  "--- one script over the other"
  Fill $d 'abcdef'; $d.Content.Font.Reset(); Sel $d 1 3; Press $d 'Superscript'; Press $d 'Subscript'
  "--- strikethrough over double strikethrough"
  Fill $d 'abcdef'; $d.Content.Font.Reset(); Sel $d 1 3; $word.Selection.Font.DoubleStrikeThrough = -1; Press $d 'Strikethrough'
  "--- caret inside a word, then at its end"
  Fill $d 'abcdef ghij'; $d.Content.Font.Reset(); Sel $d 2 2; Press $d 'Strikethrough'
  Fill $d 'abcdef ghij'; $d.Content.Font.Reset(); Sel $d 6 6; Press $d 'Strikethrough'; $word.Selection.TypeText('Z'); "typed -> $(Body $d)"
  "--- shading and borders: part of a paragraph, a whole one, a caret, two paragraphs"
  foreach ($case in @(@(1,3), @(0,7), @(2,2), @(0,14))) {
    foreach ($name in 'ShadingColorPicker', 'BorderBottom', 'BorderOutside', 'BordersAll') {
      Fill $d 'abcdef', 'ghijkl', 'mnopqr'; $d.Content.Font.Reset(); $d.Content.ParagraphFormat.Reset()
      $d.Content.ParagraphFormat.Borders.Enable = 0; $d.Content.Font.Borders.Enable = 0
      $d.Content.ParagraphFormat.Shading.BackgroundPatternColor = -16777216; $d.Content.Font.Shading.BackgroundPatternColor = -16777216
      Sel $d $case[0] $case[1]; "range $($case[0])..$($case[1])"; Press $d $name
    }
  }
  "--- a border button pressed again, and No Border"
  Fill $d 'abcdef', 'ghijkl'; $d.Content.ParagraphFormat.Borders.Enable = 0
  Sel $d 0 7; Press $d 'BorderBottom'; "pressed: $(Pressed 'BorderBottom')"; Press $d 'BorderTop'; Press $d 'BorderBottom'; Press $d 'BorderNone'
  "--- keys"
  # Ctrl = 512, Shift = 256; '=' 187, 'D' 68, 'X' 88, '5' 53
  foreach ($k in @(@(512,187), @(768,187), @(768,68), @(768,88), @(512,53))) { "$($k[0]) $($k[1]) $($word.FindKey($k[0] + $k[1]).Command)" }
  $d.Close([ref]0)
} finally { $word.Quit([ref]0); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
