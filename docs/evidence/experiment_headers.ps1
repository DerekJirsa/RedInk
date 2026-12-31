# How Word 16 keeps and lays out headers, footers and page numbers. Own hidden Word
# instance; the test documents are saved to the folder given as the first argument.
param([Parameter(Mandatory = $true)][string]$Out)
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process; nothing touched." }
"$new" | Set-Content "$Out\word.pid"
# Points from the top and left of the page where the range starts.
function Where-Is($r) { "({0},{1}) page {2}" -f $r.Information(5), $r.Information(6), $r.Information(3) }
function Save-As($d, $name) { $p = [object]"$Out\$name.docx"; $f = [object]16; $d.SaveAs2([ref]$p, [ref]$f) }
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  '--- defaults'
  $d = $word.Documents.Add()
  $d.Content.Text = (@('Body line.') * 90) -join "`r"
  $ps = $d.PageSetup
  "header distance $($ps.HeaderDistance) footer distance $($ps.FooterDistance) top $($ps.TopMargin) bottom $($ps.BottomMargin) height $($ps.PageHeight)"
  $s = $d.Sections(1)
  $h = $s.Headers(1).Range
  $h.Text = "Left`tMiddle`tRight"
  "header style: $($h.Style.NameLocal); tabs: $(($h.ParagraphFormat.TabStops | ForEach-Object { '' }).Count)"
  "style tabs: $(($d.Styles.Item('Header').ParagraphFormat.TabStops | ForEach-Object { "$($_.Position):$($_.Alignment)" }) -join ' ')"
  $f = $s.Footers(1).Range
  $f.Text = 'Page '
  $f.Collapse(0); $null = $d.Fields.Add($f, 33)
  $f = $s.Footers(1).Range; $f.MoveEnd(1, -1) | Out-Null; $f.Collapse(0)
  $f.InsertAfter(' of '); $f.Collapse(0); $null = $d.Fields.Add($f, 26)
  "footer text: $($s.Footers(1).Range.Text)"
  $d.Repaginate()
  "header at $(Where-Is $s.Headers(1).Range)"
  "footer at $(Where-Is $s.Footers(1).Range)"
  "body first at $(Where-Is $d.Paragraphs(1).Range)"
  "pages $($d.ComputeStatistics(2))"
  $at = $s.Headers(1).Range; $at.SetRange($at.Start + 5, $at.Start + 6); "middle text starts $(Where-Is $at)"
  $at = $s.Headers(1).Range; $at.SetRange($at.Start + 12, $at.Start + 13); "right text starts $(Where-Is $at)"
  Save-As $d 'plain'

  '--- a header taller than the top margin'
  foreach ($n in 1, 3, 6) {
    $s.Headers(1).Range.Text = (@('H') * $n) -join "`r"
    $d.Repaginate()
    "$n header lines: body starts $(Where-Is $d.Paragraphs(1).Range), pages $($d.ComputeStatistics(2))"
    $s.Footers(1).Range.Text = (@('F') * $n) -join "`r"
    $d.Repaginate()
    "  and $n footer lines: footer starts $(Where-Is $s.Footers(1).Range), pages $($d.ComputeStatistics(2))"
  }
  $d.Close([ref]0)

  '--- first page, odd and even, numbering'
  $d = $word.Documents.Add()
  $d.Content.Text = (@('Body line.') * 90) -join "`r"
  $s = $d.Sections(1)
  $s.PageSetup.DifferentFirstPageHeaderFooter = -1
  $s.PageSetup.OddAndEvenPagesHeaderFooter = -1
  $s.Headers(1).Range.Text = 'Odd'; $s.Headers(2).Range.Text = 'First'; $s.Headers(3).Range.Text = 'Even'
  $pn = $s.Footers(1).PageNumbers
  $null = $pn.Add(2, $true)
  $pn.RestartNumberingAtSection = $true; $pn.StartingNumber = 5; $pn.NumberStyle = 2
  Save-As $d 'firsteven'
  $d.Close([ref]0)
  'done'
} finally { $word.Quit([ref]0); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
