# Which region of a table style Word gives each cell, and where it puts the table. Starts its own Word.
param([Parameter(Mandatory)][string]$Out)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $Out | Out-Null
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
if (@(Get-Process WINWORD | ForEach-Object Id | Where-Object { $before -notcontains $_ }).Count -ne 1) { throw "not exactly one new Word" }
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  $d = $word.Documents.Add(); $d.SaveAs2("$Out\blank.docx", 16); $d.Close([ref]0)
  & python -I "$PSScriptRoot\table_style_cases.py" "$Out\blank.docx" "$Out\regions.docx"
  if ($LASTEXITCODE -ne 0) { throw "cases not built" }
  # Where the border and the text start, against the margin, in the old and the current layout mode.
  foreach ($mode in 12, 15) {
    $d = $word.Documents.Open("$Out\regions.docx", $false, $false)
    $d.SetCompatibilityMode($mode)
    $t = $d.Tables(1)
    "mode $mode indent $($t.Rows.LeftIndent) text-x $($t.Cell(1,1).Range.Characters(1).Information(5)) margin $($d.PageSetup.LeftMargin) pad $($t.LeftPadding)"
    $d.ExportAsFixedFormat("$Out\regions$mode.pdf", 17)
    $d.Close([ref]0)
  }
} finally { $word.Quit([ref]0); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
