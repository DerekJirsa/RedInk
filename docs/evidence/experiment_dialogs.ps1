# What the settings of Word's Font and Paragraph dialogs write. Test text only, nothing saved.
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }
"pid $($new[0])"
function Part($tag) {
  $x = $d.Content.WordOpenXML
  $body = [regex]::Match($x, '<w:body>.*?</w:body>', 'Singleline').Value
  $p = [regex]::Match($body, '<w:p[ >].*?</w:p>', 'Singleline').Value
  if ($tag -eq 'p') { $m = [regex]::Match($p, '<w:pPr>(.*?)</w:pPr>', 'Singleline') } else { $m = [regex]::Matches($p, '<w:r[ >].*?</w:r>', 'Singleline')[0].Value; $m = [regex]::Match($m, '<w:rPr>(.*?)</w:rPr>', 'Singleline') }
  if ($m.Success) { $m.Groups[1].Value } else { '-' }
}
try {
  $d = $word.Documents.Add()
  $d.Content.Text = "Dialog test paragraph"
  "--- paragraph"
  $f = $d.Paragraphs(1).Range.ParagraphFormat
  $f.LineSpacingRule = 3; $f.LineSpacing = 18; "at least 18 : $(Part p)"
  $f.LineSpacingRule = 4; $f.LineSpacing = 18; "exactly 18  : $(Part p)"
  $f.Reset()
  $f.LeftIndent = 36; $f.RightIndent = 18; $f.FirstLineIndent = 36; "indents, first line : $(Part p)"
  $f.FirstLineIndent = -18; "hanging 18 : $(Part p)"
  $f.Reset()
  $f.KeepWithNext = -1; $f.KeepTogether = -1; $f.PageBreakBefore = -1; $f.WidowControl = 0; "breaks : $(Part p)"
  $f.Reset()
  $d.Paragraphs(1).Style.NoSpaceBetweenParagraphsOfSameStyle | Out-Null
  "--- font"
  $t = $d.Paragraphs(1).Range.Font
  $t.StrikeThrough = -1; "strike : $(Part r)"
  $t.DoubleStrikeThrough = -1; "double strike after strike : $(Part r)"
  $t.Reset()
  $t.Superscript = -1; "superscript : $(Part r)"
  $t.Subscript = -1; "subscript after super : $(Part r)"
  $t.Reset()
  $t.SmallCaps = -1; "small caps : $(Part r)"
  $t.AllCaps = -1; "all caps after small : $(Part r)"
  $t.Reset()
  foreach ($u in @(1,2,3,4,6,7,11)) { $t.Underline = $u; "underline $u : $(Part r)" }
  $t.Reset()
  $t.Bold = -1; $t.Italic = -1; $t.Size = 13.5; $t.Name = 'Arial'; "bold italic 13.5 Arial : $(Part r)"
  $t.Bold = 0; $t.Italic = 0; "then regular : $(Part r)"
} finally {
  foreach ($doc in @($word.Documents)) { $doc.Close([ref]0) }
  $word.Quit([ref]0)
}
