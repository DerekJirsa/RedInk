# How Word 16 keeps paper size, orientation and margins. Own hidden Word instance;
# the test documents are saved to the folder given as the first argument.
param([Parameter(Mandatory = $true)][string]$Out)
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process; nothing touched." }
function Save-As($d, $name) { $p = [object]"$Out\$name.docx"; $f = [object]16; $d.SaveAs2([ref]$p, [ref]$f) }
function Setup($s) { "paper $($s.PageWidth)x$($s.PageHeight) orient $($s.Orientation) margins T$($s.TopMargin) R$($s.RightMargin) B$($s.BottomMargin) L$($s.LeftMargin) header $($s.HeaderDistance) footer $($s.FooterDistance) gutter $($s.Gutter)" }
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  '--- defaults (points)'
  $d = $word.Documents.Add(); $s = $d.PageSetup
  Setup $s
  '--- paper sizes by WdPaperSize'
  foreach ($i in 0..41) { try { $s.PaperSize = $i; "$i : $($s.PageWidth) x $($s.PageHeight)" } catch { "$i : refused" } }
  $d.Close([ref]0)

  '--- rotating'
  $d = $word.Documents.Add(); $s = $d.PageSetup
  $s.TopMargin = 36; $s.RightMargin = 54; $s.BottomMargin = 72; $s.LeftMargin = 90
  Setup $s
  $s.Orientation = 1; Setup $s
  Save-As $d 'landscape'
  $s.Orientation = 0; Setup $s
  $d.Close([ref]0)

  '--- paper size keeps orientation and margins?'
  $d = $word.Documents.Add(); $s = $d.PageSetup
  $s.Orientation = 1; $s.PaperSize = 7; Setup $s
  Save-As $d 'a4landscape'
  $d.Close([ref]0)

  '--- limits'
  $d = $word.Documents.Add(); $s = $d.PageSetup
  foreach ($case in @(@('LeftMargin', 0), @('LeftMargin', 500), @('LeftMargin', 540), @('LeftMargin', 600), @('TopMargin', -36), @('TopMargin', 700), @('PageWidth', 50), @('PageWidth', 1584), @('PageWidth', 1600), @('HeaderDistance', 0))) {
    $old = $s.($case[0])
    try { $s.($case[0]) = $case[1]; "$($case[0]) = $($case[1]) -> $($s.($case[0]))" } catch { "$($case[0]) = $($case[1]) refused: $($_.Exception.Message.Trim())" }
    try { $s.($case[0]) = $old } catch {}
  }
  $d.Close([ref]0)

  '--- what follows the text width'
  $d = $word.Documents.Add(); $d.Content.Text = "text`r"
  $r = $d.Paragraphs(2).Range; $t = $d.Tables.Add($r, 2, 3)
  "table columns before: $($t.Columns(1).Width) $($t.Columns(2).Width) $($t.Columns(3).Width)"
  $d.PageSetup.LeftMargin = 36; $d.PageSetup.RightMargin = 36
  "table columns after: $($t.Columns(1).Width) $($t.Columns(2).Width) $($t.Columns(3).Width)"
  $h = $d.Styles.Item('Header').ParagraphFormat.TabStops
  "Header style tabs after: " + (($h | ForEach-Object { $_.Position }) -join ' ')
  $d.PageSetup.MirrorMargins = -1
  $d.PageSetup.Gutter = 18
  Save-As $d 'mirror'
  $d.Close([ref]0)
} finally {
  $word.Quit([ref]0)
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word)
}
