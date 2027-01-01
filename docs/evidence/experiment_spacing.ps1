# What Word's line and paragraph spacing commands write. Test text only, nothing saved.
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }
function Props($d) {
  $x = $d.Content.WordOpenXML
  $body = [regex]::Match($x, '<w:body>.*?</w:body>', 'Singleline').Value
  ([regex]::Matches($body, '<w:p[ >].*?</w:p>|<w:p/>', 'Singleline') | ForEach-Object {
    $pp = [regex]::Match($_.Value, '<w:pPr>(.*?)</w:pPr>', 'Singleline').Groups[1].Value
    if ($pp) { $pp } else { '-' } }) -join '  ||  '
}
function Doc($paras) {
  $d = $word.Documents.Add()
  $d.Content.Text = (1..$paras | ForEach-Object { "Paragraph $_" }) -join "`r"
  $d
}
function Do-It($name) { try { $word.Run($name) } catch { "  (cannot run $name)" } }
try {
  $d = Doc 1
  "Normal: before $($d.Paragraphs(1).SpaceBefore) after $($d.Paragraphs(1).SpaceAfter) rule $($d.Paragraphs(1).LineSpacingRule) line $($d.Paragraphs(1).LineSpacing)"
  foreach ($c in 'SpacePara1','SpacePara15','SpacePara2') { $d.Content.Select(); Do-It $c; "$c : $(Props $d)" }
  foreach ($m in 1.0, 1.15, 2.5, 3.0) { $d.Content.ParagraphFormat.LineSpacingRule = 5; $d.Content.ParagraphFormat.LineSpacing = 12 * $m; "multiple $m : $(Props $d)" }
  $d.Close([ref]0)
  foreach ($c in 'OpenUpPara','CloseUpPara','OpenOrCloseUpPara','OpenOrCloseUpPara') { if (-not $e) { $e = Doc 1 }; $e.Content.Select(); Do-It $c; "$c : $(Props $e)  (before $($e.Paragraphs(1).SpaceBefore))" }
  $e.Close([ref]0)
  # A mixed selection: one paragraph with space before, one without.
  $m = Doc 3; $m.Paragraphs(2).SpaceBefore = 6
  $m.Content.Select(); Do-It 'OpenOrCloseUpPara'; "mixed, once  : $(Props $m)"
  $m.Content.Select(); Do-It 'OpenOrCloseUpPara'; "mixed, twice : $(Props $m)"
  $m.Close([ref]0)
  # A heading, which has space of its own from its style.
  $h = Doc 1; $h.Paragraphs(1).Style = 'Heading 1'
  "Heading 1: before $($h.Paragraphs(1).SpaceBefore) after $($h.Paragraphs(1).SpaceAfter)"
  $h.Content.Select(); Do-It 'CloseUpPara'; "closed up : $(Props $h)"
  $h.Content.Select(); Do-It 'OpenUpPara'; "opened    : $(Props $h)"
  $h.Close([ref]0)
  "--- line pitch in points, Arial 11 and Cambria 11, no space between paragraphs"
  foreach ($font in 'Arial','Cambria','Calibri') {
    foreach ($mult in 1.0, 1.15, 1.5, 2.0) {
      $p = Doc 3; $p.Content.Font.Name = $font; $p.Content.Font.Size = 11
      $f = $p.Content.ParagraphFormat; $f.SpaceAfter = 0; $f.SpaceBefore = 0; $f.LineSpacingRule = 5; $f.LineSpacing = 12 * $mult
      $word.ActiveWindow.View.Type = 3; $p.Repaginate()
      $y = 1..3 | ForEach-Object { $p.Paragraphs($_).Range.Information(6) }
      "$font x$mult : $($y[1] - $y[0]) $($y[2] - $y[1])"
      $p.Close([ref]0)
    }
  }
} finally {
  foreach ($doc in @($word.Documents)) { $doc.Close([ref]0) }
  $word.Quit([ref]0)
}
