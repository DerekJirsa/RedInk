# Has Word 16 make one document per feature, to see what RedInk loses or refuses.
# Own hidden Word instance; the documents go to the folder given as the first argument.
param([Parameter(Mandatory = $true)][string]$Out)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$png = "$Out\square.png"
$bmp = New-Object Drawing.Bitmap 200, 100; $g = [Drawing.Graphics]::FromImage($bmp); $g.Clear([Drawing.Color]::SteelBlue); $g.Dispose()
$bmp.Save($png); $bmp.Dispose()
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process; nothing touched." }
function Make($name, [scriptblock]$body) {
  $d = $word.Documents.Add()
  try {
    $d.Content.Text = "Heading of the $name document`rFirst paragraph with several words in it.`rSecond paragraph, also plain.`rThird paragraph ends the text."
    $d.Paragraphs(1).Style = -2
    & $body $d
    $p = [object]"$Out\$name.docx"; $f = [object]16; $d.SaveAs2([ref]$p, [ref]$f)
    "$name : made"
  } catch { "$name : $($_.Exception.Message.Trim())" }
  $d.Close([ref]0)
}
function Para($d, $i) { $r = $d.Paragraphs($i).Range; $r.MoveEnd(1, -1) | Out-Null; $r }
function Words($d, $p, $from, $to) { $r = $d.Paragraphs($p).Range; $d.Range($r.Words($from).Start, $r.Words($to).End) }
function End-Of($d) { $r = $d.Content; $r.Collapse(0); $r }
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  Make 'plain' { param($d) }
  Make 'styles' { param($d)
    $d.Paragraphs(2).Style = -3; $d.Paragraphs(3).Style = -63
    $s = $d.Styles.Add('House Body', 1); $s.Font.Name = 'Georgia'; $s.Font.Size = 13; $s.ParagraphFormat.LeftIndent = 36
    $d.Paragraphs(4).Style = 'House Body' }
  Make 'characters' { param($d)
    (Words $d 2 1 1).Font.StrikeThrough = -1; (Words $d 2 2 2).Font.Superscript = -1; (Words $d 2 3 3).Font.SmallCaps = -1
    (Words $d 2 4 4).Font.Spacing = 2; (Words $d 3 1 2).Font.Shading.BackgroundPatternColor = 65535
    (Words $d 3 3 4).Font.DoubleStrikeThrough = -1; (Words $d 4 1 1).Font.Subscript = -1; (Words $d 4 2 2).Font.Underline = 11 }
  Make 'paragraphs' { param($d)
    $d.Paragraphs(2).Borders.Enable = 1; $d.Paragraphs(3).Shading.BackgroundPatternColor = 14277081
    $d.Paragraphs(3).Format.LineSpacingRule = 2; $null = $d.Paragraphs(4).TabStops.Add(216, 2); $d.Paragraphs(4).Format.PageBreakBefore = -1 }
  Make 'lists' { param($d)
    $d.Range($d.Paragraphs(2).Range.Start, $d.Paragraphs(3).Range.End).ListFormat.ApplyBulletDefault()
    $d.Paragraphs(4).Range.ListFormat.ApplyNumberDefault(); (End-Of $d).InsertAfter("`rNested item"); $d.Paragraphs(5).Range.ListFormat.ListIndent() }
  Make 'table' { param($d)
    (End-Of $d).InsertParagraphAfter(); $t = $d.Tables.Add((End-Of $d), 3, 3); $t.Style = 'Table Grid'
    foreach ($r in 1..3) { foreach ($c in 1..3) { $t.Cell($r, $c).Range.Text = "r$r c$c" } }
    $t.Cell(1, 1).Merge($t.Cell(1, 2)); $t.Rows(1).Shading.BackgroundPatternColor = 12566463 }
  Make 'picture' { param($d)
    (End-Of $d).InsertParagraphAfter(); $null = $d.InlineShapes.AddPicture($png, $false, $true, (End-Of $d)) }
  Make 'floating' { param($d)
    $s = $d.Shapes.AddPicture($png, $false, $true, 250, 40, 100, 50, (Para $d 2)); $s.WrapFormat.Type = 0 }
  Make 'textbox' { param($d)
    $s = $d.Shapes.AddTextbox(1, 250, 60, 150, 60, (Para $d 3)); $s.TextFrame.TextRange.Text = 'Words in a box' }
  Make 'headers' { param($d)
    $d.Sections(1).Headers(1).Range.Text = 'Running head'; $null = $d.Sections(1).Footers(1).PageNumbers.Add(1) }
  Make 'links' { param($d)
    $null = $d.Hyperlinks.Add((Words $d 2 1 2), 'https://example.com/'); $null = $d.Bookmarks.Add('Place', (Para $d 4)) }
  Make 'footnotes' { param($d)
    $r = Words $d 2 2 2; $r.Collapse(0); $null = $d.Footnotes.Add($r, [Type]::Missing, 'A footnote.')
    $r = Words $d 3 2 2; $r.Collapse(0); $null = $d.Endnotes.Add($r, [Type]::Missing, 'An endnote.') }
  Make 'comments' { param($d) $null = $d.Comments.Add((Words $d 2 2 3), 'A comment.') }
  Make 'tracked' { param($d)
    $d.TrackRevisions = $true; (Words $d 2 2 2).Delete() | Out-Null; (Para $d 3).InsertAfter(' Added while tracking.') }
  Make 'fields' { param($d)
    (End-Of $d).InsertParagraphAfter(); $null = $d.Fields.Add((End-Of $d), 31)
    $r = $d.Range(0, 0); $r.InsertParagraphBefore(); $null = $d.TablesOfContents.Add($d.Range(0, 0)) }
  Make 'sections' { param($d)
    $r = $d.Paragraphs(3).Range; $r.Collapse(1); $r.InsertBreak(2); $d.Sections(2).PageSetup.TextColumns.SetCount(2) }
  Make 'controls' { param($d)
    (End-Of $d).InsertParagraphAfter(); $c = $d.ContentControls.Add(1, (End-Of $d)); $c.Range.Text = 'In a content control'
    (End-Of $d).InsertParagraphAfter(); $null = $d.ContentControls.Add(8, (End-Of $d)) }
  Make 'equation' { param($d)
    (End-Of $d).InsertParagraphAfter(); $r = End-Of $d; $r.InsertAfter('a^2+b^2=c^2'); $null = $d.OMaths.Add($r); $d.OMaths.BuildUp() }
} finally {
  $word.Quit([ref]0)
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word)
}
