# Where Word breaks pages, and what it writes for a manual page break. Test text only, nothing saved.
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }
function Body($d) {
  $flat = [xml]$d.Content.WordOpenXML
  $x = ($flat.package.part | Where-Object { $_.name -eq '/word/document.xml' }).xmlData.document.OuterXml
  $x.Substring($x.IndexOf('<w:body')) -replace ' w(14)?:(rsid\w*|paraId|textId)="[^"]*"', ''
}
function Page($d, $at) { $d.Range($at, $at).Information(3) }   # wdActiveEndPageNumber
try {
  $word.Visible = $true; $word.DisplayAlerts = 0

  "=== 1. Ctrl+Enter in the middle of a paragraph"
  $d = $word.Documents.Add(); $s = $word.Selection
  $s.TypeText("beforeafter"); $d.Range(6, 6).Select(); $s.InsertBreak(7)   # wdPageBreak
  "paragraphs: $($d.Paragraphs.Count)"
  $i = 0; foreach ($p in $d.Paragraphs) { $i++; "$i : [$(($p.Range.Text -replace "`r",'\r') -replace "`f",'\f')] page $($p.Range.Information(3))" }
  Body $d
  $d.Close([ref]0)

  "=== 2. Defaults of a new document"
  $d = $word.Documents.Add()
  $f = $d.Paragraphs(1).Format
  "widow control = $($f.WidowControl), keep with next = $($f.KeepWithNext)"
  $ps = $d.PageSetup
  "page $($ps.PageWidth) x $($ps.PageHeight) pt, margins L $($ps.LeftMargin) T $($ps.TopMargin) R $($ps.RightMargin) B $($ps.BottomMargin)"
  $d.Close([ref]0)

  "=== 3. A paragraph that crosses the page end"
  # A4, one-line paragraphs, then one paragraph of `lines` lines with `room` of them left on page 1.
  foreach ($widow in -1, 0) {
    foreach ($case in @(@(2,1), @(3,1), @(3,2), @(4,2), @(4,3), @(5,3))) {
      $lines, $room = $case
      $d = $word.Documents.Add()
      $d.PageSetup.PaperSize = 7   # wdPaperA4
      $d.Content.Font.Name = 'Arial'; $d.Content.Font.Size = 11
      $pf = $d.Content.ParagraphFormat
      $pf.SpaceAfter = 0; $pf.SpaceBefore = 0; $pf.LineSpacingRule = 0; $pf.WidowControl = $widow
      $d.Content.Text = (@('x') * 80) -join "`r"
      $fit = 0
      for ($k = 1; $k -le 80; $k++) { if ($d.Paragraphs($k).Range.Information(3) -eq 1) { $fit = $k } }
      $d.Content.Text = ((@('x') * ($fit - $room)) + ((@('y') * $lines) -join "`v")) -join "`r"
      $start = $d.Paragraphs($d.Paragraphs.Count).Range.Start
      $pages = for ($n = 0; $n -lt $lines; $n++) { Page $d ($start + 2 * $n) }
      "widow control $widow : page holds $fit lines; $lines-line paragraph with room for $room -> pages $($pages -join ',')"
      $d.Close([ref]0)
    }
  }
} finally {
  $word.Quit([ref]0)
  [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
