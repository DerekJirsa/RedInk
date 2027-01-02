# What Word writes and shows for watermarks, page borders, page colour, hyphenation and
# line numbers. Test text only; the Word it starts is hidden and closed.
param([string]$Out = $env:TEMP)
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }

function Clean($x) { $x -replace ' xmlns:\w+="[^"]*"', '' -replace ' w(14)?:(rsid\w*|paraId|textId)="[^"]*"', '' }
function Parts($d) { ([xml]$d.Content.WordOpenXML).package.part }
function Part($d, $like) { Parts $d | Where-Object { $_.name -like $like } | ForEach-Object { "    $($_.name): " + (Clean $_.xmlData.InnerXml) } }
function Doc($d) { (Parts $d | Where-Object { $_.name -eq '/word/document.xml' }).xmlData.InnerXml }
function Sect($d) { [regex]::Matches((Clean (Doc $d)), '<w:sectPr.*?</w:sectPr>') | ForEach-Object { "    " + ($_.Value -replace '<w:(pgSz|pgMar|cols|docGrid)\b[^>]*/>', '') } }
function Settings($d) {
  $s = Clean ((Parts $d | Where-Object { $_.name -eq '/word/settings.xml' }).xmlData.InnerXml)
  "    settings: " + (([regex]::Matches($s, '<w:(autoHyphenation|consecutiveHyphenLimit|hyphenationZone|doNotHyphenateCaps|displayBackgroundShape)[^>]*>') | ForEach-Object Value) -join '')
}
# Where Word breaks the lines of paragraph $p, told by each character's height on the page.
function Lines($d, $p) {
  $d.Repaginate()
  $r = $d.Paragraphs.Item($p).Range
  $out = ''; $last = $null
  for ($i = $r.Start; $i -lt $r.End - 1; $i++) {
    $c = $d.Range($i, $i + 1)
    $y = $c.Information(6)
    if ($null -ne $last -and $y -ne $last) { $out += '|' }
    $last = $y; $out += $c.Text
  }
  "    $out"
}

try {
  $word.Visible = $false; $word.DisplayAlerts = 0

  "=== a text watermark (as the gallery's CONFIDENTIAL, diagonal)"
  $d = $word.Documents.Add(); $d.Content.Text = "body"
  $h = $d.Sections.Item(1).Headers.Item(1)
  $s = $h.Shapes.AddTextEffect(0, 'CONFIDENTIAL', 'Calibri', 1, 0, 0, 0, 0)
  $s.Name = 'PowerPlusWaterMarkObject1'
  $s.TextEffect.NormalizedHeight = 0
  $s.Line.Visible = 0; $s.Fill.Visible = -1; $s.Fill.Solid(); $s.Fill.ForeColor.RGB = 12632256; $s.Fill.Transparency = 0.5
  $s.Rotation = 315; $s.LockAspectRatio = -1; $s.Height = 131; $s.Width = 523
  $s.WrapFormat.AllowOverlap = -1; $s.WrapFormat.Side = 3; $s.WrapFormat.Type = 3
  $s.RelativeHorizontalPosition = 0; $s.RelativeVerticalPosition = 0
  $s.Left = -999995; $s.Top = -999995
  Part $d '/word/header2.xml'
  $d.Close([ref]0)

  "=== page borders"
  $d = $word.Documents.Add(); $d.Content.Text = "body"
  $b = $d.Sections.Item(1).Borders
  "  defaults: from=$($b.DistanceFrom) top=$($b.DistanceFromTop) left=$($b.DistanceFromLeft) front=$($b.AlwaysInFront)"
  $b.Enable = $true; "  Box"; Sect $d
  $b.Item(-1).LineStyle = 7; $b.Item(-1).LineWidth = 12; $b.Item(-1).Color = 255; "  double, 1.5 pt, red on top only"; Sect $d
  $b.Shadow = $true; "  shadow"; Sect $d
  $b.Shadow = $false; $b.DistanceFrom = 0; "  measured from text"; Sect $d
  $b.EnableFirstPageInSection = $true; $b.EnableOtherPagesInSection = $false; "  first page only"; Sect $d
  $b.Enable = $false; "  none"; Sect $d
  $d.Close([ref]0)

  "=== page colour"
  $d = $word.Documents.Add(); $d.Content.Text = "body"
  $d.Background.Fill.Visible = -1; $d.Background.Fill.Solid(); $d.Background.Fill.ForeColor.RGB = 14348258
  $x = Clean (Doc $d); "    " + ([regex]::Match($x, '<w:background.*?<w:body>').Value)
  Settings $d
  "  theme colour"
  $d.Background.Fill.ForeColor.ObjectThemeColor = 4; $x = Clean (Doc $d); "    " + ([regex]::Match($x, '<w:background.*?<w:body>').Value)
  "  removed"
  $d.Background.Fill.Visible = 0; $x = Clean (Doc $d); "    " + ([regex]::Match($x, '<w:background.*?<w:body>').Value); Settings $d
  $d.Close([ref]0)

  "=== line numbers"
  $d = $word.Documents.Add(); $d.Content.Text = "one`rtwo`rthree"
  $ln = $d.Sections.Item(1).PageSetup.LineNumbering
  "  default restart=$($ln.RestartMode) by=$($ln.CountBy) start=$($ln.StartingNumber) distance=$($ln.DistanceFromText)"
  $ln.Active = -1; "  on"; Sect $d
  $ln.RestartMode = 0; "  continuous"; Sect $d
  $ln.RestartMode = 1; "  each section"; Sect $d
  $ln.RestartMode = 2; $ln.CountBy = 5; $ln.StartingNumber = 3; $ln.DistanceFromText = 18; "  each page, by 5, from 3, 18 pt"; Sect $d
  $d.Paragraphs.Item(2).Range.ParagraphFormat.NoLineNumber = -1
  "  suppressed paragraph: " + ([regex]::Match((Clean (Doc $d)), '<w:pPr><w:suppressLineNumbers.*?</w:pPr>').Value)
  $st = $d.Styles.Item(-41).Font
  "  Line Number style: $($st.Name) $($st.Size)"
  $d.Close([ref]0)

  "=== hyphenation"
  $d = $word.Documents.Add()
  $text = "Internationalization considerations demonstrate extraordinarily complicated representation requirements, particularly whenever organizations communicate internationally about administration responsibilities and environmental characteristics."
  $d.Content.Text = "$text`r$($text.ToUpper())"
  "  default auto=$($d.AutoHyphenation) zone=$($d.HyphenationZone) limit=$($d.ConsecutiveHyphensLimit) caps=$($d.HyphenateCaps)"
  "  off"; Lines $d 1
  $d.AutoHyphenation = $true
  "  on"; Lines $d 1
  "  capitals"; Lines $d 2
  Settings $d
  $d.HyphenateCaps = $false; $d.ConsecutiveHyphensLimit = 1; $d.HyphenationZone = 36
  "  no caps, limit 1, zone 36 pt"; Settings $d; Lines $d 1
  $d.Paragraphs.Item(1).Range.ParagraphFormat.Hyphenation = 0
  "  suppressed: " + ([regex]::Match((Clean (Doc $d)), '<w:pPr><w:suppressAutoHyphens.*?</w:pPr>').Value)
  # The settings as a saved file has them, and everything at once as Word prints it.
  $d.Close([ref]0)
  "=== a saved file with all of it, and its PDF"
  $d = $word.Documents.Add()
  $d.Content.Text = ((1..40 | ForEach-Object { "Line of body text number $_ for numbering and borders." }) -join "`r")
  $sec = $d.Sections.Item(1)
  $sec.Borders.Enable = $true
  $sec.PageSetup.LineNumbering.Active = -1
  $sec.PageSetup.LineNumbering.RestartMode = 0
  $d.Background.Fill.Visible = -1; $d.Background.Fill.Solid(); $d.Background.Fill.ForeColor.RGB = 14348258
  $d.AutoHyphenation = $true
  $s = $sec.Headers.Item(1).Shapes.AddTextEffect(0, 'DRAFT', 'Calibri', 1, 0, 0, 0, 0)
  $s.Name = 'PowerPlusWaterMarkObject1'; $s.Line.Visible = 0; $s.Fill.ForeColor.RGB = 12632256; $s.Fill.Transparency = 0.5
  $s.Rotation = 315; $s.Height = 156; $s.Width = 468; $s.WrapFormat.Type = 3
  $s.RelativeHorizontalPosition = 0; $s.RelativeVerticalPosition = 0; $s.Left = -999995; $s.Top = -999995
  $path = Join-Path $Out 'word-layout.docx'; $d.SaveAs2([string]$path, 16)
  # ExportAsFixedFormat hung here; SaveAs2 with format 17 writes the PDF.
  $d.SaveAs2([string](Join-Path $Out 'word-layout.pdf'), 17)
  $d.Close([ref]0)
} finally {
  $word.Quit([ref]0)
}
