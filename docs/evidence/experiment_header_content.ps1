# What Word does with page number formats, date and file fields, pictures and tables in
# headers, and Undo of header typing. Test text only; the Word it starts is hidden and closed.
param([string]$Out = $env:TEMP)
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }

Add-Type -AssemblyName System.Drawing
$png = Join-Path $Out 'logo.png'
$bmp = New-Object System.Drawing.Bitmap 200, 100
$g = [System.Drawing.Graphics]::FromImage($bmp); $g.Clear([System.Drawing.Color]::Red); $g.Dispose()
$bmp.Save($png, [System.Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()

function Clean($x) { $x -replace ' xmlns:\w+="[^"]*"', '' -replace ' w(14)?:(rsid\w*|paraId|textId)="[^"]*"', '' }
function Parts($d) { ([xml]$d.Content.WordOpenXML).package.part }
function PartXml($d, $like) { Parts $d | Where-Object { $_.name -like $like } | ForEach-Object { "    $($_.name): " + (Clean $_.xmlData.InnerXml) } }
function Sects($d) {
  $body = (Parts $d | Where-Object { $_.name -eq '/word/document.xml' }).xmlData.InnerXml
  [regex]::Matches((Clean $body), '<w:sectPr.*?</w:sectPr>') | ForEach-Object { "    " + ($_.Value -replace '<w:(pgSz|pgMar|cols|docGrid)\b[^>]*/>', '' -replace '<w:(header|footer)Reference[^>]*/>', '') }
}
function BodyTop($d) { $d.Repaginate(); "    body first line at $($d.Paragraphs.Item(1).Range.Information(6)) pt, page top margin $($d.PageSetup.TopMargin), header distance $($d.PageSetup.HeaderDistance)" }

try {
  $word.Visible = $false; $word.DisplayAlerts = 0

  "=== page number formats"
  $d = $word.Documents.Add()
  $d.Content.Text = "body"
  $pn = $d.Sections.Item(1).Footers.Item(1).PageNumbers
  "  default style=$($pn.NumberStyle) restart=$($pn.RestartNumberingAtSection) start=$($pn.StartingNumber)"
  foreach ($style in 0, 1, 2, 3, 4, 57) {
    try { $pn.NumberStyle = $style; "  style $style"; Sects $d } catch { "  style ${style}: $($_.Exception.Message)" }
  }
  $pn.NumberStyle = 0
  "  restart at 5"; $pn.RestartNumberingAtSection = $true; $pn.StartingNumber = 5; Sects $d
  "  restart at 0"; $pn.StartingNumber = 0; Sects $d
  "  continue again"; $pn.RestartNumberingAtSection = $false; Sects $d
  $d.Close([ref]0)

  "=== fields in a header"
  $d = $word.Documents.Add()
  $d.Content.Text = "body"
  $h = $d.Sections.Item(1).Headers.Item(1)
  foreach ($code in 'DATE \@ "M/d/yyyy"', 'TIME \@ "h:mm am/pm"', 'FILENAME', 'AUTHOR', 'TITLE', 'CREATEDATE', 'SAVEDATE') {
    $r = $h.Range; $r.Collapse(0); $r.MoveEnd(1, -1) | Out-Null
    $null = $d.Fields.Add($r, -1, $code, $false)
    $h.Range.InsertParagraphAfter()
  }
  "  shows: " + ($h.Range.Text -replace "`r", ' | ')
  PartXml $d '/word/header*'
  "  --- InsertDateTime as a field, then as text"
  $h.Range.Text = ''
  $r = $h.Range; $r.InsertDateTime('dddd, MMMM d, yyyy', $true)
  PartXml $d '/word/header*'
  $h.Range.Text = ''
  $r = $h.Range; $r.InsertDateTime('MMMM d, yyyy', $false)
  PartXml $d '/word/header*'

  "=== a cached result that is out of date: what opening shows"
  $h.Range.Text = ''
  $r = $h.Range; $r.Collapse(1)
  $f = $d.Fields.Add($r, -1, 'DATE \@ "yyyy"', $false)
  $f.Result.Text = '1999'
  $d.Content.InsertParagraphAfter()
  $r = $d.Content; $r.Collapse(0)
  $f2 = $d.Fields.Add($r, -1, 'DATE \@ "yyyy"', $false)
  $f2.Result.Text = '1999'
  $path = Join-Path $Out 'stale.docx'
  $d.SaveAs2([string]$path, 16)
  "  saved file name field check; header before close: $($h.Range.Text.Trim())"
  $d.Close([ref]0)
  $d = $word.Documents.Open($path)
  $d.Repaginate()
  "  after opening: header=[$($d.Sections.Item(1).Headers.Item(1).Range.Text.Trim())] body=[$($d.Content.Text -replace "`r", '|')]"
  $d.Close([ref]0)

  "=== a picture in the header"
  $d = $word.Documents.Add()
  $d.Content.Text = "body"
  BodyTop $d
  $h = $d.Sections.Item(1).Headers.Item(1)
  $pic = $h.Range.InlineShapes.AddPicture($png, $false, $true)
  "  picture $($pic.Width) x $($pic.Height) pt"
  BodyTop $d
  PartXml $d '/word/header*'
  Parts $d | ForEach-Object { "    part $($_.name)" }
  Parts $d | Where-Object { $_.name -like '/word/_rels/header*' } | ForEach-Object { "    " + (Clean $_.xmlData.InnerXml) }
  "  with text after it"
  $h.Range.InsertAfter(" Company name")
  BodyTop $d
  $d.Close([ref]0)

  "=== a table in the header"
  $d = $word.Documents.Add()
  $d.Content.Text = "body"
  $h = $d.Sections.Item(1).Headers.Item(1)
  $t = $d.Tables.Add($h.Range, 3, 3)
  $t.Cell(1,1).Range.Text = 'left'; $t.Cell(1,3).Range.Text = 'right'
  "  rows=$($t.Rows.Count) style=[$($t.Style.NameLocal)] cell style=[$($t.Cell(1,1).Range.Style.NameLocal)]"
  BodyTop $d
  PartXml $d '/word/header*'
  $d.Close([ref]0)

  "=== undo of header typing"
  $d = $word.Documents.Add()
  $d.Content.Text = "body"
  $d.UndoClear()
  $h = $d.Sections.Item(1).Headers.Item(1)
  $h.Range.InsertAfter("head")
  $d.Content.InsertAfter(" more")
  "  start: body=[$($d.Content.Text.Trim())] header=[$($h.Range.Text.Trim())]"
  $null = $d.Undo(); "  undo 1: body=[$($d.Content.Text.Trim())] header=[$($h.Range.Text.Trim())]"
  $null = $d.Undo(); "  undo 2: body=[$($d.Content.Text.Trim())] header=[$($h.Range.Text.Trim())]"
  $null = $d.Redo(); "  redo 1: body=[$($d.Content.Text.Trim())] header=[$($h.Range.Text.Trim())]"
  "  --- typed in the header view, view closed, then undo"
  $w = $d.ActiveWindow; $w.View.Type = 3
  $d.UndoClear()
  $w.View.SeekView = 9
  $w.Selection.TypeText("typed")
  $w.View.SeekView = 0
  "  closed: seek=$($w.View.SeekView) story=$($w.Selection.StoryType)"
  $null = $d.Undo()
  "  after undo: seek=$($w.View.SeekView) story=$($w.Selection.StoryType) header=[$($h.Range.Text.Trim())]"
  $d.Close([ref]0)
} finally {
  $word.Quit([ref]0)
}
