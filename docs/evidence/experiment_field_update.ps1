# What Word writes for an inserted date and time, when it shades fields, and what updating gives.
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }
function Body($d) {
  $flat = [xml]$d.Content.WordOpenXML
  ($flat.package.part | Where-Object { $_.name -eq '/word/document.xml' }).xmlData.InnerXml -replace ' xmlns:\w+="[^"]*"', '' -replace ' w(14)?:(rsid\w*|paraId|textId)="[^"]*"', ''
}
try {
  $word.Visible = $true; $word.DisplayAlerts = 0
  $d = $word.Documents.Add()
  "field shading (0 never, 1 always, 2 when selected): $($word.ActiveWindow.View.FieldShading)"
  "locale date: $((Get-Culture).Name)"
  $s = $word.Selection
  foreach ($format in 'M/d/yyyy', 'dddd, MMMM d, yyyy', 'MMMM d, yyyy', 'd-MMM-yy', 'h:mm am/pm', 'HH:mm:ss') {
    $s.InsertDateTime($format, $true)
    $s.TypeParagraph()
  }
  $s.InsertDateTime('M/d/yyyy', $false); $s.TypeParagraph()
  "--- body after InsertDateTime:"; [regex]::Matches((Body $d), '<w:p[ >].*?</w:p>') | Select-Object -First 2 | ForEach-Object Value
  "--- results"; $d.Paragraphs | ForEach-Object { "  $($_.Range.Text)" }
  $d.Close([ref]0)
  $d = $word.Documents.Add()
  $d.Content.Text = "Target heading text`r`r`r`r`r`r`r"
  $d.Bookmarks.Add('mark', $d.Range(0, 19)) | Out-Null
  $codes = 'DATE \@ "yy.MM.dd"', 'TIME', 'DATE', 'NUMPAGES', 'PAGE', 'NUMWORDS', 'FILENAME', 'PAGEREF mark \h', 'REF mark', 'PAGE \* roman', 'NUMPAGES \* ROMAN'
  $d.Content.Text = "Target heading text" + ("`r" * ($codes.Count + 1))
  $d.Bookmarks.Add('mark', $d.Range(0, 19)) | Out-Null
  for ($i = 0; $i -lt $codes.Count; $i++) {
    $r = $d.Paragraphs.Item($i + 2).Range; $r.Collapse(1)
    $d.Fields.Add($r, -1, $codes[$i], $false) | Out-Null
  }
  $null = $d.Fields.Update()
  "--- results by code"; foreach ($f in $d.Fields) { "  {$($f.Code.Text)} -> '$($f.Result.Text)'" }
  $d.Close([ref]0)
} finally { $word.Quit([ref]0); [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null }
