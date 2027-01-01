# How Word writes and edits tracked changes, equations and content controls. Starts its own Word.
param([Parameter(Mandatory)][string]$Out)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $Out | Out-Null
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
if (@(Get-Process WINWORD | ForEach-Object Id | Where-Object { $before -notcontains $_ }).Count -ne 1) { throw "not exactly one new Word" }
function Body($d) {
  $x = $d.Content.WordOpenXML
  $m = [regex]::Match($x, '<w:body>(.*?)</w:body>', 'Singleline').Groups[1].Value
  $m = $m -replace ' w(14)?:(rsid\w*|paraId|textId)="[^"]*"', '' -replace ' w(16du)?:(author|date|dateUtc)="[^"]*"', '' -replace '<w:sectPr.*', ''
  $m
}
function State($d, $what) { "-- $what"; Body $d }
function New-Doc($paras) { $d = $word.Documents.Add(); $d.Content.Text = ($paras -join "`r"); $d }
function At($d, $a, $b) { if ($null -eq $b) { $b = $a }; $d.Range($a, $b) }
try {
  $word.Visible = $false; $word.DisplayAlerts = 0

  # "one two three": "two " deleted and "new " inserted while tracking, then edits with tracking off.
  function Tracked {
    $d = New-Doc @('one two three four')
    $d.TrackRevisions = $true
    (At $d 4 8).Delete() | Out-Null
    $i = $d.Content.Text.IndexOf('four'); (At $d $i).InsertBefore('new ')
    $d.TrackRevisions = $false
    $d
  }
  $d = Tracked; State $d 'tracked, as made'; "  view revisions type $($word.ActiveWindow.View.RevisionsFilter.Markup) mode $($word.ActiveWindow.View.MarkupMode) text [$($d.Content.Text.Trim())]"
  $d.SaveAs2("$Out\tracked.docx", 16); $d.ExportAsFixedFormat("$Out\tracked.pdf", 17, $false, 0, 0, 1, 1, 7); $d.Close([ref]0)
  foreach ($case in 'inside-ins', 'ins-start', 'ins-end', 'inside-del', 'delete-del-char', 'delete-ins-char', 'enter-in-ins') {
    $d = Tracked
    $x = (Body $d)
    $s = $d.Content
    $f = $s.Duplicate; $null = $f.Find.Execute('new ')
    $g = $d.Content.Duplicate; $null = $g.Find.Execute('two ')
    switch ($case) {
      'inside-ins' { (At $d ($f.Start + 2)).InsertBefore('Q') }
      'ins-start' { (At $d $f.Start).InsertBefore('Q') }
      'ins-end' { (At $d $f.End).InsertBefore('Q') }
      'inside-del' { (At $d ($g.Start + 2)).InsertBefore('Q') }
      'delete-del-char' { (At $d ($g.Start + 1) ($g.Start + 2)).Delete() | Out-Null }
      'delete-ins-char' { (At $d ($f.Start + 1) ($f.Start + 2)).Delete() | Out-Null }
      'enter-in-ins' { (At $d ($f.Start + 2)).InsertBefore("`r") }
    }
    State $d $case
    $d.Close([ref]0)
  }

  # Equations: what Word's linear form is for each structure.
  foreach ($src in 'a^2+b^2=c^2', 'x_1+x_i^n', '(a+b)/(c-d)=\sqrt(x)', '\sum_(i=1)^n i', 'f(x)={\sin x}') {
    $d = New-Doc @('Before', '', 'After')
    $r = $d.Paragraphs.Item(2).Range; $r.End = $r.End - 1; $r.Text = $src
    $null = $d.OMaths.Add($r); $d.OMaths.BuildUp()
    $m = $d.OMaths.Item(1); $m.Linearize()
    "-- equation $src  linear [$($m.Range.Text)] type $($m.Type) justify $($m.Justification)"
    $m.BuildUp()
    $p = $d.Paragraphs.Item(2).Range; "   y $($p.Information(6)) x $($p.Information(5)) next y $($d.Paragraphs.Item(3).Range.Information(6))"
    if ($src -like 'a^2*') { $d.SaveAs2("$Out\equation.docx", 16) }
    if ($src -like '(a+b)*') { $d.SaveAs2("$Out\fraction.docx", 16) }
    $d.Close([ref]0)
  }

  # Content controls holding a paragraph of their own: 0 rich text, 1 plain text, 8 check box.
  foreach ($kind in 0, 1, 8) {
    foreach ($where in 'middle', 'end') {
      $d = New-Doc @('Before', '', 'After')
      $r = $d.Paragraphs.Item(2).Range
      $c = $d.ContentControls.Add($kind, $r)
      if ($kind -ne 8) { $c.Range.Text = 'inside words' }
      $at = if ($where -eq 'middle' -and $kind -ne 8) { $c.Range.Start + 6 } else { $c.Range.End }
      $word.Selection.SetRange($at, $at)
      $failed = ''
      try { $word.Selection.TypeParagraph(); $word.Selection.TypeText('X') } catch { $failed = $_.Exception.Message.Trim() }
      State $d "control $kind Enter at $where  controls $($d.ContentControls.Count) paragraphs $($d.Paragraphs.Count) $failed"
      $d.Close([ref]0)
    }
  }
  $d = New-Doc @('Before', 'A box:  here', 'After'); $c = $d.ContentControls.Add(8, (At $d 14)); $c.Checked = $true
  State $d 'inline check box, checked'
  $d.SaveAs2("$Out\checkbox.docx", 16); $d.Close([ref]0)
} finally { $word.Quit([ref]0); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
