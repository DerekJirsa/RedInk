# What Word does with headers and footers when a document has several sections. Test text only.
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }

# $n sections, each one page, parted by breaks of kind $kind (2 next page, 3 continuous).
function Make($n = 3, $kind = 2) {
  $d = $word.Documents.Add()
  $d.Content.Text = (1..$n | ForEach-Object { "body of section $_" }) -join "`r"
  for ($i = $n; $i -ge 2; $i--) { $at = $d.Paragraphs.Item($i).Range.Start; $d.Range($at, $at).InsertBreak($kind) }
  $word.ActiveWindow.View.Type = 3
  $d
}
function Head($d, $s, $kind = 1) { $d.Sections.Item($s).Headers.Item($kind) }
function Text($r) { ($r.Range.Text -replace "`r", '|').TrimEnd('|') }
function Links($d, $label) {
  "  ${label}:"
  foreach ($i in 1..$d.Sections.Count) {
    $s = $d.Sections.Item($i)
    $all = foreach ($k in 1, 2, 3) { "$(('main','first','even')[$k-1])=[$(Text $s.Headers.Item($k))] linked=$($s.Headers.Item($k).LinkToPrevious)" }
    "    section ${i}: $($all -join '  ')  titlePg=$($s.PageSetup.DifferentFirstPageHeaderFooter)"
  }
}
function Package($d) {
  $flat = [xml]$d.Content.WordOpenXML
  $body = ($flat.package.part | Where-Object { $_.name -eq '/word/document.xml' }).xmlData.InnerXml
  $body = $body -replace ' xmlns:\w+="[^"]*"', '' -replace ' w(14)?:(rsid\w*|paraId|textId)="[^"]*"', ''
  $i = 0
  [regex]::Matches($body, '<w:sectPr.*?</w:sectPr>') | ForEach-Object { $i++; "    sectPr ${i}: " + ($_.Value -replace '<w:(pgSz|pgMar|cols|docGrid)\b[^>]*/>', '' -replace 'w:', '') }
  $parts = $flat.package.part | Where-Object { $_.name -match '/word/header\d' }
  "    header parts: " + (($parts | ForEach-Object { "$($_.name.Substring(6))=[$($_.xmlData.InnerText)]" }) -join ' ')
}
# What each page really shows, from the laid out page.
function Pages($d) {
  $d.Repaginate()
  $pages = $word.ActiveWindow.Panes.Item(1).Pages
  foreach ($n in 1..$pages.Count) {
    $texts = foreach ($r in $pages.Item($n).Rectangles) {
      try { if ($r.RectangleType -eq 0) { "$($r.Range.StoryType):$($r.Range.Text.Trim() -replace "`r", '|')" } } catch {}
    }
    "    page ${n}: $($texts -join '  /  ')"
  }
}

try {
  $word.Visible = $true; $word.DisplayAlerts = 0
  "=== three sections, header typed in the first"
  $d = Make; (Head $d 1).Range.Text = 'one'; Links $d 'as typed'; Package $d
  "=== typing in the linked header of section 3"
  (Head $d 3).Range.Text = 'changed from three'; Links $d 'after'
  "=== section 2 unlinked, then changed"
  (Head $d 2).LinkToPrevious = $false; Links $d 'unlinked'; Package $d
  (Head $d 2).Range.Text = 'two'; Links $d 'two typed'; Pages $d
  "=== section 2 linked again"
  (Head $d 2).LinkToPrevious = $true; Links $d 'linked'; Package $d
  $d.Close([ref]0)

  "=== different first page in section 2 only"
  $d = Make; (Head $d 1).Range.Text = 'one'
  $d.Sections.Item(2).PageSetup.DifferentFirstPageHeaderFooter = -1
  Links $d 'switched'; Package $d; Pages $d
  "  first header of section 2 typed"
  (Head $d 2 2).Range.Text = 'first of two'; Links $d 'typed'; Pages $d
  $d.Close([ref]0)

  "=== different odd and even pages"
  $d = Make; $d.PageSetup.OddAndEvenPagesHeaderFooter = -1
  (Head $d 1).Range.Text = 'odd'; (Head $d 1 3).Range.Text = 'even'; Links $d 'typed'; Pages $d
  $d.Close([ref]0)

  "=== page numbers: section 2 starts again at 1"
  $d = Make
  $r = (Head $d 1).Range; $r.Text = ''; $null = $r.Fields.Add($r, 33)
  $f = $d.Sections.Item(2).Headers.Item(1).PageNumbers; $f.RestartNumberingAtSection = $true; $f.StartingNumber = 1
  $d.Fields.Update() | Out-Null; Pages $d; Package $d
  $d.Close([ref]0)

  "=== continuous break in the middle of a page: which header does the page show"
  $d = Make 2 3; (Head $d 1).Range.Text = 'one'; (Head $d 2).LinkToPrevious = $false; (Head $d 2).Range.Text = 'two'
  Pages $d
  "  with a page break inside section 2"
  $at = $d.Paragraphs.Item($d.Paragraphs.Count).Range.Start; $d.Range($at, $at).InsertBreak(7); Pages $d
  $d.Close([ref]0)

  "=== a break inserted into a section that has its own header"
  $d = Make 2; (Head $d 2).LinkToPrevious = $false; (Head $d 1).Range.Text = 'one'; (Head $d 2).Range.Text = 'two'
  $at = $d.Paragraphs.Item($d.Paragraphs.Count).Range.Start; $d.Range($at, $at).InsertBreak(2)
  Links $d 'after the break'; Package $d
  $d.Close([ref]0)

  "=== linking again, each way a section can differ"
  $d = Make; (Head $d 1).Range.Text = 'one'; (Head $d 2).LinkToPrevious = $false; (Head $d 2).Range.Text = 'two'
  Links $d 'section 2 on its own'; Package $d
  (Head $d 2).LinkToPrevious = $true; Links $d 'section 2 linked again'; Package $d
  $d.Close([ref]0)
  "=== page numbers, read from the body: section 2 starts again at 1"
  $d = Make 3; $f = $d.Sections.Item(2).Headers.Item(1).PageNumbers; $f.RestartNumberingAtSection = $true; $f.StartingNumber = 1
  $d.Repaginate()
  foreach ($p in $d.Paragraphs) { "    [$($p.Range.Text.Trim())] number=$($p.Range.Information(1)) sheet=$($p.Range.Information(3))" }
  $d.Close([ref]0)
} finally {
  $word.Quit([ref]0)
  [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
