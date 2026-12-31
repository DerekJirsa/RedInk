$ErrorActionPreference = 'Stop'
$w = Join-Path $PSScriptRoot "exp-$(Get-Date -Format HHmmss)"
New-Item -ItemType Directory $w | Out-Null
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem

function Write-Package($path, $parts) {
  $zip = [IO.Compression.ZipFile]::Open($path, 'Create')
  foreach ($k in $parts.Keys) {
    $s = New-Object IO.StreamWriter($zip.CreateEntry($k).Open(), (New-Object Text.UTF8Encoding($false)))
    $s.Write($parts[$k]); $s.Dispose()
  }
  $zip.Dispose()
}
function Show-Parts($path, $label) {
  "--- parts of $label ($((Get-Item $path).Length) bytes)"
  $z = [IO.Compression.ZipFile]::OpenRead($path)
  $z.Entries | ForEach-Object { "{0,7}  {1}" -f $_.Length, $_.FullName }
  $z.Dispose()
}
function Read-Part($path, $name) {
  $z = [IO.Compression.ZipFile]::OpenRead($path)
  $r = New-Object IO.StreamReader($z.GetEntry($name).Open()); $t = $r.ReadToEnd(); $r.Dispose(); $z.Dispose(); $t
}

# 1. A hand-made three-part package, plus one unknown part to see whether Word keeps it.
$parts = [ordered]@{
 '[Content_Types].xml' = '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
 '_rels/.rels' = '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
 'word/document.xml' = '<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Hello from a hand-made file</w:t></w:r></w:p></w:body></w:document>'
 'custom/unreferenced.xml' = '<note>unreferenced part</note>'
}
$min = Join-Path $w 'minimal.docx'
Write-Package $min $parts

$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue).Id
if ($before) { throw "Word is already running; not touching it." }
$word = New-Object -ComObject Word.Application
$mine = Get-Process WINWORD | Select-Object -First 1
"started WINWORD pid $($mine.Id), version $($word.Version) build $($word.Build)"
function Get-Mods { (Get-Process -Id $mine.Id).Modules.ModuleName | Sort-Object -Unique }
$fsw = New-Object IO.FileSystemWatcher $w
$fsw.InternalBufferSize = 65536
$i = 0
foreach ($e in 'Created','Changed','Renamed','Deleted') { Register-ObjectEvent $fsw $e -SourceIdentifier "fs-$e" | Out-Null }
function Show-Events($label) {
  Start-Sleep -Milliseconds 800
  "--- file events: $label"
  Get-Event | Sort-Object EventIdentifier | ForEach-Object {
    $a = $_.SourceEventArgs
    if ($a.OldName) { "  Renamed  $($a.OldName) -> $($a.Name)" } else { "  $($a.ChangeType)  $($a.Name)" }
  } | Get-Unique
  Get-Event | Remove-Event
}
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  $m0 = Get-Mods
  $fsw.EnableRaisingEvents = $true
  $d = $word.Documents.Open($min, $false, $false, $false)
  "OPEN minimal.docx ok; text = '$($d.Content.Text.Trim())'; compatibility mode = $($d.CompatibilityMode)"
  Show-Events 'open'
  $m1 = Get-Mods
  "--- modules loaded by open: " + (($m1 | Where-Object { $_ -notin $m0 }) -join ', ')
  $d.Content.InsertAfter("A second paragraph typed by automation.")
  $d.Save()
  Show-Events 'save (same name)'
  $out = Join-Path $w 'saved-as.docx'
  $d.SaveAs2($out, 16)
  Show-Events 'save as'
  $m2 = Get-Mods
  "--- modules loaded by save: " + (($m2 | Where-Object { $_ -notin $m1 }) -join ', ')
  $pdf = Join-Path $w 'export.pdf'
  $d.ExportAsFixedFormat($pdf, 17)
  Show-Events 'export pdf'
  $m3 = Get-Mods
  "--- modules loaded by export: " + (($m3 | Where-Object { $_ -notin $m2 }) -join ', ')
  "--- relevant modules present: " + (($m3 | Where-Object { $_ -match 'wwlib|^mso|msxml|xmllite|exp_|msptls|msls|dwrite|d2d|opc|wordcnv' }) -join ', ')
  $d.Close($false)
} finally {
  $word.Quit($false)
  [Runtime.InteropServices.ComObject]::ReleaseComObject($word) | Out-Null
  $fsw.Dispose(); Get-EventSubscriber | Unregister-Event
}
Show-Parts $min 'minimal.docx after Word saved it'
"--- document.xml after Word save:"
$x = Read-Part $min 'word/document.xml'
"length $($x.Length)"
$x.Substring($x.IndexOf('<w:body'))
"--- PDF header: " + [Text.Encoding]::ASCII.GetString([IO.File]::ReadAllBytes($pdf), 0, 8) + " ($((Get-Item $pdf).Length) bytes)"
"folder: $w"
