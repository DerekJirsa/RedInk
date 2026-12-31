$ErrorActionPreference = 'Stop'
if (Get-Process WINWORD -ErrorAction SilentlyContinue) { throw "Word is already running; not touching it." }
$w = Join-Path $PSScriptRoot "exp3-$(Get-Date -Format HHmmss)"
New-Item -ItemType Directory $w | Out-Null
$word = New-Object -ComObject Word.Application
$id = (Get-Process WINWORD).Id
"started WINWORD pid $id"
function Get-Mods { (Get-Process -Id $id).Modules.ModuleName | Sort-Object -Unique }
$word.Visible = $true; $word.DisplayAlerts = 0
$d = $word.Documents.Add()
$d.Content.InsertAfter("Export and Save As test.")
"created new document"
$m0 = Get-Mods
$pdf = "$w\export.pdf"
$d.ExportAsFixedFormat($pdf, 17)
"PDF export ok: $((Get-Item $pdf).Length) bytes, header " + [Text.Encoding]::ASCII.GetString([IO.File]::ReadAllBytes($pdf), 0, 8)
"modules loaded by export: " + ((Get-Mods | Where-Object { $_ -notin $m0 }) -join ', ')
$out = "$w\saved-as.docx"
$d.SaveAs2($out, 16)
"Save As ok: $((Get-Item $out).Length) bytes"
Add-Type -AssemblyName System.IO.Compression.FileSystem
$d.Close($false)
$z = [IO.Compression.ZipFile]::OpenRead($out); $z.Entries | ForEach-Object { "{0,7}  {1}" -f $_.Length, $_.FullName }; $z.Dispose()
$word.Quit($false)
"done"
