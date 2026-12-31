# How Word behaves and what it writes for bold, italic and underline. Test text only.
# Uses its own Word process and leaves any other one alone.
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }
"own WINWORD pid $($new[0]), version $($word.Version)"
$toggle = 9999998   # wdToggle
try {
  $word.Visible = $true; $word.DisplayAlerts = 0
  $d = $word.Documents.Add()
  $s = $word.Selection
  function Get-Span($p, $from, $to) {
    $start = $d.Paragraphs($p).Range.Start
    $d.Range($start + $from, $start + $to)
  }

  # 1: one format on each word
  $s.TypeText("plain bold italic under all"); $s.TypeParagraph()
  (Get-Span 1 6 10).Font.Bold = -1
  (Get-Span 1 11 17).Font.Italic = -1
  (Get-Span 1 18 23).Font.Underline = 1
  $r = Get-Span 1 24 27; $r.Font.Bold = -1; $r.Font.Italic = -1; $r.Font.Underline = 1

  # 2: toggle over a range that is only partly bold
  $s.TypeText("one two three"); $s.TypeParagraph()
  (Get-Span 2 4 7).Font.Bold = -1
  $r = Get-Span 2 0 13; "mixed range reports Bold = $($r.Font.Bold)"
  $r.Font.Bold = $toggle; "after first toggle Bold = $($r.Font.Bold)"
  $r.Font.Bold = $toggle; "after second toggle Bold = $($r.Font.Bold)"

  # 3: which formatting typed text takes at a boundary
  $s.TypeText("aaa bbb ccc"); $s.TypeParagraph()
  (Get-Span 3 4 7).Font.Bold = -1
  $at = (Get-Span 3 7 7); $at.Select(); $s.TypeText("END")     # caret after the bold word
  $at = (Get-Span 3 4 4); $at.Select(); $s.TypeText("START")   # caret before the bold word
  $r = Get-Span 3 8 11; $r.Select(); $s.TypeText("REPL")       # replace a selection starting in bold

  # 4: toggle with nothing selected, then type
  $s.EndKey(6) | Out-Null
  $s.TypeText("off "); $s.Font.Bold = $toggle; $s.TypeText("on "); $s.Font.Bold = $toggle; $s.TypeText("off")
  # 5: formatting carried across Enter
  $s.TypeParagraph(); $s.Font.Italic = $toggle; $s.TypeText("italic line"); $s.TypeParagraph()
  $s.TypeText("next line")

  "--- paragraphs"
  $i = 0; foreach ($p in $d.Paragraphs) { $i++; "$i : $($p.Range.Text.TrimEnd("`r"))" }
  # Not saved: saving hung on this PC. The same markup is available from the open document.
  $flat = [xml]$d.Content.WordOpenXML
  $x = ($flat.package.part | Where-Object { $_.name -eq '/word/document.xml' }).xmlData.document.OuterXml
  $d.Close([ref]0)
} finally {
  $word.Quit([ref]0)
  [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
$body = $x.Substring($x.IndexOf('<w:body'))
$body -replace ' w(14)?:(rsid\w*|paraId|textId)="[^"]*"', '' -replace '<w:p[ >]', "`n`$0"