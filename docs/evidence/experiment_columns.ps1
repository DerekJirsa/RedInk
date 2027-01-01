# How Word saves columns and where it puts the lines.
param($keep)
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }
function Body($d) {
  $flat = [xml]$d.Content.WordOpenXML
  ($flat.package.part | Where-Object { $_.name -eq '/word/document.xml' }).xmlData.InnerXml -replace ' xmlns:\w+="[^"]*"', '' -replace ' w(14)?:(rsid\w*|paraId|textId)="[^"]*"', ''
}
function Sects($d) { [regex]::Matches((Body $d), '<w:sectPr.*?</w:sectPr>') | ForEach-Object Value }
function Where-Is($d, $i) { $r = $d.Paragraphs.Item($i).Range; "p$i col-x=$($r.Information(5)) y=$($r.Information(6)) page=$($r.Information(3))" }
try {
  $word.Visible = $true; $word.DisplayAlerts = 0
  $d = $word.Documents.Add()
  $d.PageSetup.PageWidth = 612; $d.PageSetup.PageHeight = 792
  $d.Content.Text = (1..120 | ForEach-Object { "line $_" }) -join "`r"
  $d.Content.ParagraphFormat.SpaceAfter = 0
  $word.ActiveWindow.View.Type = 3
  "left margin $($d.PageSetup.LeftMargin) text width $($d.PageSetup.PageWidth - $d.PageSetup.LeftMargin - $d.PageSetup.RightMargin)"
  foreach ($n in 2, 3) {
    $d.PageSetup.TextColumns.SetCount($n)
    "=== $n columns: width $($d.PageSetup.TextColumns.Width) spacing $($d.PageSetup.TextColumns.Spacing)"
    Sects $d
    foreach ($i in 1, 40, 45, 46, 47, 50, 95, 100) { Where-Is $d $i }
  }
  $d.PageSetup.TextColumns.SetCount(2); $d.PageSetup.TextColumns.LineBetween = -1
  "=== two with a line between"; Sects $d
  $r = $d.Paragraphs.Item(10).Range; $r.Collapse(1); $r.InsertBreak(8)
  "=== a column break before paragraph 10:"; [regex]::Matches((Body $d), '<w:p>(?:(?!</w:p>).)*?w:type="column"(?:(?!</w:p>).)*?</w:p>') | ForEach-Object Value
  foreach ($i in 9, 10, 11, 12) { Where-Is $d $i }
  if ($keep) { $d.SaveAs2([string]$keep) }
  $d.Close([ref]0)
  # Columns on a selection: Word puts continuous section breaks around it and balances.
  $d = $word.Documents.Add()
  $d.Content.Text = (1..11 | ForEach-Object { "item $_" }) -join "`r"
  $d.Content.ParagraphFormat.SpaceAfter = 0
  $d.Range($d.Paragraphs.Item(2).Range.Start, $d.Paragraphs.Item(9).Range.End).PageSetup.TextColumns.SetCount(2)
  "=== columns on paragraphs 2..9"; Sects $d
  for ($i = 1; $i -le $d.Paragraphs.Count; $i++) { "$(Where-Is $d $i) '$($d.Paragraphs.Item($i).Range.Text.Trim())'" }
  $d.Close([ref]0)
} finally { $word.Quit([ref]0); [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null }
