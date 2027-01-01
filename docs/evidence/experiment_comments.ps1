# What Word writes for a new comment, a reply, a resolved thread and a deleted one, and what a
# comment covers when nothing is selected. Starts its own Word. Author names are masked in the output.
param([Parameter(Mandatory)][string]$Out)
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $Out | Out-Null
Add-Type -AssemblyName System.IO.Compression.FileSystem
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
if (@(Get-Process WINWORD | ForEach-Object Id | Where-Object { $before -notcontains $_ }).Count -ne 1) { throw "not exactly one new Word" }
function Mask($t) { $t -replace '(w(15)?:author|w:initials|w15:userId|w15:providerId)="[^"]*"', '$1="..."' -replace ' xmlns:\w+="[^"]*"', '' -replace ' mc:Ignorable="[^"]*"', '' }
function Parts($d, $name, [string[]]$show) {
  $d.SaveAs2("$Out\$name.docx", 16)
  Copy-Item "$Out\$name.docx" "$Out\$name.zip" -Force
  $z = [IO.Compression.ZipFile]::OpenRead("$Out\$name.zip")
  "=== $name : $(($z.Entries | ForEach-Object FullName) -join ', ')"
  foreach ($p in $show) {
    $e = $z.GetEntry($p); if (-not $e) { "--- $p absent"; continue }
    $t = (New-Object IO.StreamReader $e.Open()).ReadToEnd()
    if ($p -eq 'word/styles.xml') { $t = ([regex]::Matches($t, '<w:style [^>]*w:styleId="(Comment|Annotation|Balloon)[^"]*".*?</w:style>') | ForEach-Object Value) -join "`n" }
    if ($p -eq 'word/document.xml') { $t = [regex]::Match($t, '<w:body>.*</w:body>').Value -replace '<w:sectPr.*', '' -replace ' w(14)?:(rsid\w*|paraId|textId)="[^"]*"', '' }
    if ($p -match 'Types|rels') { $t = ([regex]::Matches($t, '<(Override|Relationship) [^>]*comments[^>]*>') | ForEach-Object Value) -join "`n" }
    "--- $p"; Mask $t
  }
  $z.Dispose()
}
$all = '[Content_Types].xml', 'word/_rels/document.xml.rels', 'word/document.xml', 'word/comments.xml', 'word/commentsExtended.xml', 'word/commentsIds.xml', 'word/styles.xml'
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  $d = $word.Documents.Add()
  $d.Content.Text = "First paragraph with several words.`rSecond paragraph here."
  $c = $d.Comments.Add($d.Range(6, 15), "One line.")
  Parts $d 'one' $all
  $null = $c.Replies.Add($c.Scope, "A reply.")
  $null = $d.Comments.Add($d.Paragraphs.Item(2).Range.Words.Item(1), "Two`rlines.")
  $c.Done = $true
  Parts $d 'thread' 'word/document.xml', 'word/comments.xml', 'word/commentsExtended.xml'
  $c.DeleteRecursively()
  "after deleting the first of a thread: $($d.Comments.Count) comments"
  Parts $d 'deleted' 'word/document.xml', 'word/comments.xml'
  $d.Close([ref]0)
  # A comment added with nothing selected: inside a word, at its end, between spaces, on an empty line.
  foreach ($case in @(@('abcdef ghij', 2), @('abcdef ghij', 6), @('abcdef ghij', 7), @('abcdef ghij', 11), @('ab  cd', 3), @('', 0), @('ab, cd', 2))) {
    $d = $word.Documents.Add(); $d.Content.Text = $case[0]
    $d.Range($case[1], $case[1]).Select()
    try { $null = $d.Comments.Add($word.Selection.Range, 'x'); $s = $d.Comments.Item(1).Scope; "caret $($case[1]) in [$($case[0])] -> [$($s.Text)] $($s.Start)..$($s.End)" } catch { "caret $($case[1]) in [$($case[0])] -> $($_.Exception.Message)" }
    $d.Close([ref]0)
  }
  "keys: $(@($word.KeysBoundTo(1, 'InsertAnnotation') | ForEach-Object KeyString) -join ', ') / $($word.FindKey(512 + 1024 + 77).Command)"
} finally { $word.Quit([ref]0); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
