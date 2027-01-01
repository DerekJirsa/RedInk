# What Word writes for theme colours, text effects and created or changed styles.
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  $d = $word.Documents.Add()
  function Part($xml, $name) {
    $i = $xml.IndexOf("pkg:name=`"$name`""); if ($i -lt 0) { return "" }
    $j = $xml.IndexOf('</pkg:part>', $i); $xml.Substring($i, $j - $i)
  }
  function RunProps($r) {
    $body = Part $r.WordOpenXML '/word/document.xml'
    $m = [regex]::Match($body, '<w:r[ >].*?</w:r>')
    [regex]::Match($m.Value, '<w:rPr>.*?</w:rPr>').Value
  }
  function Fresh($t = 'Sample') { $d.Content.Delete() | Out-Null; $d.Content.Text = $t; $r = $d.Range(0, $t.Length); $r.Font.Reset(); $r }

  "--- theme part: colour scheme"
  $theme = Part (Fresh).WordOpenXML '/word/theme/theme1.xml'
  [regex]::Match($theme, '<a:clrScheme.*?</a:clrScheme>').Value
  "--- the ten theme colours (object model index) and five shades of each, as written"
  # wdThemeColor: 12 background1, 13 text1, 14 background2, 15 text2, 4..9 accent1..6
  $columns = 12, 13, 14, 15, 4, 5, 6, 7, 8, 9
  foreach ($c in $columns) {
    $steps = if ($c -eq 12) { 0, -0.05, -0.15, -0.25, -0.35, -0.5 } elseif ($c -eq 13) { 0, 0.5, 0.35, 0.25, 0.15, 0.05 } elseif ($c -eq 14) { 0, -0.1, -0.25, -0.5, -0.75, -0.9 } else { 0, 0.8, 0.6, 0.4, -0.25, -0.5 }
    foreach ($t in $steps) {
      $r = Fresh; $r.Font.TextColor.ObjectThemeColor = $c; if ($t -ne 0) { $r.Font.TextColor.TintAndShade = $t }
      "  $c $t " + [regex]::Match((RunProps $r), '<w:color [^>]*/>').Value
    }
  }
  "--- shading and highlight-style theme fill"
  $r = Fresh; $r.Shading.BackgroundPatternColor = -721354957; "  " + (RunProps $r)

  "--- font dialog effects"
  foreach ($p in 'Outline', 'Shadow', 'Emboss', 'Engrave') { $r = Fresh; $r.Font.$p = -1; "  $p " + (RunProps $r) }
  "--- text effects button (w14)"
  function Try-Effect($name, [scriptblock]$apply) { $r = Fresh; try { & $apply $r; "  $name " + (RunProps $r) } catch { "  $name failed: $($_.Exception.Message)" } }
  Try-Effect 'glow' { param($r) $r.Font.Glow.Radius = 5; $r.Font.Glow.Color.ObjectThemeColor = 4; $r.Font.Glow.Transparency = 0.6 }
  Try-Effect 'textshadow' { param($r) $r.Font.TextShadow.Visible = -1 }
  Try-Effect 'reflection' { param($r) $r.Font.Reflection.Type = 1 }
  Try-Effect 'textline' { param($r) $r.Font.Line.Visible = -1; $r.Font.Line.ForeColor.RGB = 255; $r.Font.Line.Weight = 1 }
  Try-Effect 'fill' { param($r) $r.Font.Fill.ForeColor.ObjectThemeColor = 5 }

  "--- a style made from formatted text (Styles.Add, then the formatting)"
  $d.Content.Delete() | Out-Null
  $s = $d.Styles.Add('My Style', 1)
  $s.Font.Bold = -1; $s.Font.Size = 14; $s.Font.TextColor.ObjectThemeColor = 4; $s.ParagraphFormat.SpaceAfter = 6; $s.ParagraphFormat.Alignment = 1
  "  base=[$($s.BaseStyle)] next=[$($s.NextParagraphStyle)] priority=$($s.Priority) quick=$($s.QuickStyle)"
  $d.Content.Text = 'x'; $d.Content.Style = 'My Style'
  $styles = Part $d.Content.WordOpenXML '/word/styles.xml'
  [regex]::Match($styles, '<w:style [^>]*w:styleId="MyStyle".*?</w:style>').Value
  "--- heading 1 and title as the document has them"
  foreach ($n in 'Heading 1', 'Title') { $d.Content.Style = $n; $styles = Part $d.Content.WordOpenXML '/word/styles.xml'; [regex]::Match($styles, "<w:style [^>]*w:styleId=`"$($n -replace ' ','')`".*?</w:style>").Value }
  "--- linked style, delete: paragraphs of a deleted style become"
  $d.Content.Style = 'My Style'; $d.Styles.Item('My Style').Delete(); "  $($d.Paragraphs.Item(1).Style.NameLocal)"
  $d.Saved = $true
} finally {
  $word.Quit([ref]0)
}



