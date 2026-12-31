# How Word 16 keeps text colour, highlight and hyperlinks. Own hidden Word instance;
# the test documents are saved to the folder given as the first argument.
param([Parameter(Mandatory = $true)][string]$Out)
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process; nothing touched." }
function Range-Of($d, $a, $b) { $d.Range([ref]$a, [ref]$b) }
function Save-As($d, $name) { $p = [object]"$Out\$name.docx"; $f = [object]16; $d.SaveAs2([ref]$p, [ref]$f) }
function Show-Links($d) { "links: $($d.Hyperlinks.Count) " + (($d.Hyperlinks | ForEach-Object { "[$($_.Range.Text)|$($_.Address)|$($_.SubAddress)]" }) -join ' ') }
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  '--- colour and highlight'
  $d = $word.Documents.Add()
  $d.Content.Text = (1..16 | ForEach-Object { "h$_" }) -join "`r"
  foreach ($i in 1..16) { $d.Paragraphs($i).Range.HighlightColorIndex = $i }
  Save-As $d 'highlight'
  $d.Close([ref]0)
  $d = $word.Documents.Add()
  $d.Content.Text = "red`rauto`rtheme`rtint"
  $d.Paragraphs(1).Range.Font.Color = 255
  $d.Paragraphs(2).Range.Font.Color = 255; $d.Paragraphs(2).Range.Font.Color = -16777216
  $d.Paragraphs(3).Range.Font.TextColor.ObjectThemeColor = 5
  $d.Paragraphs(4).Range.Font.TextColor.ObjectThemeColor = 5; $d.Paragraphs(4).Range.Font.TextColor.TintAndShade = 0.4
  Save-As $d 'colour'
  $d.Close([ref]0)

  '--- hyperlinks'
  $d = $word.Documents.Add()
  $d.Content.Text = "see the site here`rmail me`rgo to mark`rmarked place`rtip"
  $r = Range-Of $d 8 12; $null = $d.Hyperlinks.Add($r, 'https://example.com/a b?q=1&x=2#frag')
  $r = $d.Paragraphs(2).Range; $r.MoveEnd(1, -1) | Out-Null; $null = $d.Hyperlinks.Add($r, 'mailto:someone@example.com')
  $r = $d.Paragraphs(4).Range; $r.MoveEnd(1, -1) | Out-Null; $null = $d.Bookmarks.Add('Place', $r)
  $r = $d.Paragraphs(3).Range; $r.MoveEnd(1, -1) | Out-Null; $null = $d.Hyperlinks.Add($r, '', 'Place')
  $r = $d.Paragraphs(5).Range; $r.MoveEnd(1, -1) | Out-Null; $null = $d.Hyperlinks.Add($r, 'https://example.com/', '', 'A screen tip')
  Show-Links $d
  $s = $d.Styles.Item('Hyperlink')
  "Hyperlink style: type $($s.Type) colour $($s.Font.Color) underline $($s.Font.Underline)"
  Save-As $d 'links'
  $d.Close([ref]0)

  '--- typing at the edges of a link'
  foreach ($case in @(@('before', 3), @('inside', 5), @('after', 7))) {
    $d = $word.Documents.Add(); $d.Content.Text = 'ab link cd'
    $null = $d.Hyperlinks.Add((Range-Of $d 3 7), 'https://example.com/')
    $word.Selection.HomeKey(6) | Out-Null
    foreach ($i in 1..$case[1]) { $word.Selection.MoveRight(1, 1) | Out-Null }
    $word.Selection.TypeText('X')
    "$($case[0]) : [$($d.Content.Text.Trim())] $(Show-Links $d)"
    $d.Close([ref]0)
  }

  '--- what AutoFormat turns into a link'
  "as you type: $($word.Options.AutoFormatAsYouTypeReplaceHyperlinks)"
  $word.Options.AutoFormatReplaceHyperlinks = $true
  foreach ($t in 'https://example.com', 'www.example.com', 'someone@example.com', 'example.com', 'file://c:/x', 'ftp://x.org', '(https://example.com/a).', 'http://', 'see www.example.com, then', 'HTTP://EXAMPLE.COM') {
    $d = $word.Documents.Add(); $d.Content.Text = "$t"
    $d.Content.AutoFormat()
    "$t -> $(Show-Links $d)"
    $d.Close([ref]0)
  }
  'done'
} finally { $word.Quit([ref]0); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
