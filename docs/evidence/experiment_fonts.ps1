# Which font Word uses, how tall its lines are and how wide its text is. Test text only,
# nothing saved.
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }
function Part($d, $name) {
  $flat = [xml]$d.Content.WordOpenXML
  ($flat.package.part | Where-Object { $_.name -eq $name }).xmlData.InnerXml -replace ' xmlns:\w+="[^"]*"', ''
}
function Pos($d, $at) {
  $d.Range($at, $at).Select()
  @($word.Selection.Information(5), $word.Selection.Information(6))
}
try {
  $word.Visible = $true; $word.DisplayAlerts = 0

  "=== 1. What a new document uses"
  $d = $word.Documents.Add()
  $d.Content.Text = 'x'
  $f = $d.Content.Font
  "font=$($f.Name) size=$($f.Size) kerning from=$($f.Kerning)"
  $s = Part $d '/word/styles.xml'
  [regex]::Match($s, '<w:docDefaults>.*?</w:docDefaults>').Value
  $t = Part $d '/word/theme/theme1.xml'
  [regex]::Match($t, '<a:majorFont><a:latin [^>]*>').Value
  [regex]::Match($t, '<a:minorFont><a:latin [^>]*>').Value
  $d.Close([ref]0)

  "=== 2. Line pitch (10 single-spaced lines) and the width of a test line"
  $sample = 'The quick brown fox jumps over the lazy dog. AVATAR office 0123456789'
  foreach ($name in 'Arial','Times New Roman','Courier New','Calibri','Cambria','Aptos','Segoe UI','Verdana','Georgia','Consolas','NoSuchFont123') {
    foreach ($size in 11, 24) {
      $d = $word.Documents.Add()
      $d.PageSetup.PageWidth = 1400; $d.PageSetup.PageHeight = 1400
      $d.PageSetup.LeftMargin = 72; $d.PageSetup.TopMargin = 72; $d.PageSetup.RightMargin = 72; $d.PageSetup.BottomMargin = 72
      $d.Content.Text = (@($sample) * 11) -join "`r"
      $d.Content.Font.Name = $name; $d.Content.Font.Size = $size
      $pf = $d.Content.ParagraphFormat; $pf.SpaceAfter = 0; $pf.LineSpacingRule = 0
      $word.ActiveWindow.View.Type = 3; $d.Repaginate()
      $a = Pos $d $d.Paragraphs(1).Range.Start
      $b = Pos $d $d.Paragraphs(11).Range.Start
      $e = Pos $d ($d.Paragraphs(1).Range.End - 1)
      "$name|$size|pitch=$([math]::Round(($b[1] - $a[1]) / 10, 4))|width=$([math]::Round($e[0] - $a[0], 2))"
      $d.Close([ref]0)
    }
  }
  "=== 3. The same width with kerning and ligatures off, and with them on"
  foreach ($name in 'Arial','Times New Roman','Calibri','Cambria','Aptos') {
    foreach ($setting in @(@(0, 0), @(1, 0), @(0, 1), @(1, 1))) {
      $d = $word.Documents.Add()
      $d.PageSetup.PageWidth = 1400; $d.PageSetup.LeftMargin = 72
      $d.Content.Text = $sample
      $d.Content.Font.Name = $name; $d.Content.Font.Size = 24
      $d.Content.Font.Kerning = $setting[0]; $d.Content.Font.Ligatures = $setting[1]
      $word.ActiveWindow.View.Type = 3; $d.Repaginate()
      $a = Pos $d 0
      $e = Pos $d ($d.Paragraphs(1).Range.End - 1)
      "$name|kerning=$($setting[0])|ligatures=$($setting[1])|width=$([math]::Round($e[0] - $a[0], 2))"
      $d.Close([ref]0)
    }
  }
  "=== 4. Pitch of lines that mix two fonts (first word, rest), single spacing"
  foreach ($mix in @(@('Calibri', 12, 'Times New Roman', 16), @('Georgia', 12, 'Times New Roman', 16), @('Calibri', 12, 'Arial', 16),
                     @('Times New Roman', 16, 'Segoe UI', 12), @('Courier New', 16, 'Calibri', 12), @('Calibri', 24, 'Segoe UI', 18))) {
    $d = $word.Documents.Add()
    $d.PageSetup.PageWidth = 1400; $d.PageSetup.PageHeight = 1400; $d.PageSetup.TopMargin = 72
    $d.Content.Text = (@('Mixed line of text') * 11) -join "`r"
    $d.Content.Font.Name = $mix[2]; $d.Content.Font.Size = $mix[3]
    foreach ($p in $d.Paragraphs) { $w = $p.Range.Words.Item(1); $w.Font.Name = $mix[0]; $w.Font.Size = $mix[1] }
    $pf = $d.Content.ParagraphFormat; $pf.SpaceAfter = 0; $pf.LineSpacingRule = 0
    $word.ActiveWindow.View.Type = 3; $d.Repaginate()
    $a = Pos $d $d.Paragraphs(1).Range.Start
    $b = Pos $d $d.Paragraphs(11).Range.Start
    "$($mix[0]) $($mix[1]) + $($mix[2]) $($mix[3]): pitch=$([math]::Round(($b[1] - $a[1]) / 10, 4))"
    $d.Close([ref]0)
  }
  "=== 5. Pitch over 40 lines at the new-document spacing of 278/240"
  foreach ($font in @(@('Calibri', 12), @('Arial', 12), @('Times New Roman', 16), @('Consolas', 11), @('Georgia', 12))) {
    $d = $word.Documents.Add()
    $d.PageSetup.PageWidth = 1400; $d.PageSetup.PageHeight = 1400; $d.PageSetup.TopMargin = 72
    $d.Content.Text = (@('A line of text') * 41) -join "`r"
    $d.Content.Font.Name = $font[0]; $d.Content.Font.Size = $font[1]
    $d.Content.ParagraphFormat.SpaceAfter = 0
    $word.ActiveWindow.View.Type = 3; $d.Repaginate()
    $a = Pos $d $d.Paragraphs(1).Range.Start
    $b = Pos $d $d.Paragraphs(41).Range.Start
    "$($font[0]) $($font[1]): pitch=$([math]::Round(($b[1] - $a[1]) / 40, 4))"
    $d.Close([ref]0)
  }
  "=== 6. Bold and italic widths, kerned, unkerned and kerned without ligatures"
  foreach ($name in 'Calibri Light','Calibri','Segoe UI','Arial','Times New Roman','Georgia','Aptos','Verdana','Cambria') {
    foreach ($style in @(@(0, 0), @(1, 0), @(0, 1), @(1, 1))) {
      $d = $word.Documents.Add()
      $d.PageSetup.PageWidth = 1500; $d.PageSetup.LeftMargin = 72; $d.PageSetup.RightMargin = 72
      $d.Content.Text = 'AVATAVATo To Te Ya wave ' * 4
      $f = $d.Content.Font
      $f.Name = $name; $f.Size = 18; $f.Bold = $style[0]; $f.Italic = $style[1]
      $widths = foreach ($setting in @(@(1, 2), @(0, 2), @(1, 0))) {
        $d.Content.Font.Kerning = $setting[0]; $d.Content.Font.Ligatures = $setting[1]
        $word.ActiveWindow.View.Type = 3; $d.Repaginate()
        $a = Pos $d 0
        $e = Pos $d ($d.Paragraphs(1).Range.End - 1)
        [math]::Round($e[0] - $a[0], 2)
      }
      "$name|bold=$($style[0])|italic=$($style[1])|kerned=$($widths[0])|unkerned=$($widths[1])|kerned, no ligatures=$($widths[2])"
      $d.Close([ref]0)
    }
  }
} finally {
  $word.Quit([ref]0)
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word)
}
