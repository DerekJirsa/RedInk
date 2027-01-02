# What Word writes for .doc, .odt and password-protected files, and what it offers for
# recent files. Test text only; nothing is added to Word's recent list, and the Word it
# starts is hidden and closed.
param([Parameter(Mandatory)][string]$Out)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $Out | Out-Null

$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }

function Save-As($d, $name, $format, $password = '') {
  $path = [string](Join-Path $Out $name)
  # FileName, FileFormat, LockComments, Password, AddToRecentFiles
  $d.SaveAs2($path, $format, $false, $password, $false)
  "saved $name"
}

try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  "recent list holds: $($word.RecentFiles.Maximum)"

  $d = $word.Documents.Add()
  $d.Content.Text = "A heading`rPlain, bold, italic and red words.`rFirst item`rSecond item`r`rLast line on page one`rPage two`r"
  $d.Paragraphs.Item(1).Style = 'Heading 1'
  $p = $d.Paragraphs.Item(2).Range
  foreach ($w in @($p.Words)) {
    if ($w.Text -like 'bold*') { $w.Font.Bold = 1 }
    if ($w.Text -like 'italic*') { $w.Font.Italic = 1 }
    if ($w.Text -like 'red*') { $w.Font.Color = 255 }
  }
  $d.Range($d.Paragraphs.Item(3).Range.Start, $d.Paragraphs.Item(4).Range.End).ListFormat.ApplyBulletDefault()
  $t = $d.Tables.Add($d.Paragraphs.Item(5).Range, 2, 2)
  $t.Borders.Enable = 1
  $t.Cell(1, 1).Range.Text = 'A1'; $t.Cell(2, 2).Range.Text = 'B2'
  $last = $d.Paragraphs.Item($d.Paragraphs.Count - 1).Range
  $last.ParagraphFormat.PageBreakBefore = -1
  $d.Sections.Item(1).Headers.Item(1).Range.Text = 'Header words'

  Save-As $d 'plain.docx' 16
  Save-As $d 'secret.docx' 16 'redink-test'
  Save-As $d 'plain.doc' 0
  Save-As $d 'plain.odt' 23
  $d.Close([ref]0)
} finally {
  $word.Quit([ref]0)
}
