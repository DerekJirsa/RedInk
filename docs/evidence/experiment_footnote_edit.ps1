# What Word writes when a footnote or endnote is inserted and deleted. Starts its own Word.
param([Parameter(Mandatory)][string]$Out)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $Out | Out-Null
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
if (@(Get-Process WINWORD | ForEach-Object Id | Where-Object { $before -notcontains $_ }).Count -ne 1) { throw "not exactly one new Word" }
Add-Type -AssemblyName System.IO.Compression.FileSystem
function Part($zip, $name) { $e = $zip.GetEntry($name); if (!$e) { return '' }; $r = New-Object IO.StreamReader($e.Open()); $t = $r.ReadToEnd(); $r.Dispose(); $t }
function Show($d, $name, [string[]]$want) {
  $d.SaveAs2("$Out\$name.docx", 16); $d.Close([ref]0)
  $zip = [IO.Compression.ZipFile]::OpenRead("$Out\$name.docx")
  "=== $name : $(($zip.Entries | ForEach-Object FullName) -join ', ')"
  foreach ($w in $want) {
    $t = Part $zip $w
    if ($w -eq 'word/document.xml') { $t = [regex]::Match($t, '<w:body>.*?(?=<w:sectPr)').Value }
    elseif ($w -eq 'word/styles.xml') { $t = ([regex]::Matches($t, '<w:style [^>]*w:styleId="(Footnote|Endnote)[^"]*".*?</w:style>') | ForEach-Object Value) -join "`n" }
    elseif ($w -match 'rels|Content_Types') { $t = ([regex]::Matches($t, '<[^<>]*(foot|end)notes[^<>]*>') | ForEach-Object Value) -join "`n" }
    elseif ($w -eq 'word/settings.xml') { $t = [regex]::Match($t, '<w:footnotePr>.*</w:endnotePr>').Value }
    else { $t = $t -replace '<w:(foot|end)notes [^>]*>', '<w:$1notes>' }
    "--- $w"; $t
  }
  $zip.Dispose()
}
function New-Doc { $d = $word.Documents.Add(); $d.Content.Text = "First paragraph with several words.`rSecond paragraph here."; $d }
$parts = '[Content_Types].xml', 'word/_rels/document.xml.rels', 'word/document.xml', 'word/footnotes.xml', 'word/endnotes.xml', 'word/styles.xml', 'word/settings.xml'
# The ribbon command cannot be run in a hidden Word, so the object model inserts: at the end
# of the selection, with the caret left in the new note as Word's button leaves it.
function Insert($end) {
  $s = $word.Selection
  $at = $s.Range.Duplicate; $at.Collapse(0)
  $n = if ($end) { $s.Document.Endnotes.Add($at) } else { $s.Document.Footnotes.Add($at) }
  $n.Range.Select(); $s.Collapse(0)
}
try {
  $word.Visible = $false; $word.DisplayAlerts = 0

  $d = New-Doc
  $d.Range(8, 8).Select()
  Insert $false
  "caret after: story $($word.Selection.StoryType) [$($word.Selection.Paragraphs.Item(1).Range.Text.Replace("$([char]2)", '^'))] at $($word.Selection.Start)"
  if ($d.Footnotes.Count) { $word.Selection.TypeText('The note.') }
  Show $d 'one' $parts

  # What the object model does with a range that is not empty, and with a place inside a word.
  foreach ($case in @(@('over a selected word', 6, 15), @('inside a word', 10, 10))) {
    $d = New-Doc
    $null = $d.Footnotes.Add($d.Range($case[1], $case[2]))
    "$($case[0]): [$($d.Paragraphs.Item(1).Range.Text.Replace("$([char]2)", '^').TrimEnd())]"
    $d.Close([ref]0)
  }

  $d = New-Doc
  $d.Range(5, 5).Select(); Insert $true; $word.Selection.TypeText('An endnote.')
  $d.Range(16, 16).Select(); Insert $false; $word.Selection.TypeText('Second inserted, first in place?')
  $d.Range(2, 2).Select(); Insert $false; $word.Selection.TypeText('Last inserted.')
  Show $d 'three' @('word/document.xml', 'word/footnotes.xml', 'word/endnotes.xml')

  $d = $word.Documents.Open("$Out\three.docx")
  $n = $d.Footnotes.Item(1).Reference
  $d.Range($n.Start, $n.End).Delete() | Out-Null
  "after deleting the first mark: footnotes $($d.Footnotes.Count) endnotes $($d.Endnotes.Count)"
  Show $d 'deleted' @('word/document.xml', 'word/footnotes.xml')

  # Deleting all of a note's text leaves the note.
  $d = $word.Documents.Open("$Out\one.docx")
  $d.Footnotes.Item(1).Range.Delete() | Out-Null
  "after emptying the note text: footnotes $($d.Footnotes.Count)"
  Show $d 'emptied' @('word/footnotes.xml')

  # WdKey: Ctrl 512, Alt 1024
  foreach ($k in 'F', 'D') { $alt = 1024; $key = [int][char]$k; "Alt+Ctrl+$k : $($word.FindKey($word.BuildKeyCode(512, [ref]$alt, [ref]$key)).Command)" }
} finally { $word.Quit([ref]0); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
