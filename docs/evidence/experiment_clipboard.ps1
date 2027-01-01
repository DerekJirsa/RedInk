# What Word puts on the clipboard for formatted text, and its paste settings. Writes each
# format's bytes into $out; they can carry the account's name, so keep them out of the
# repository. Replaces the clipboard's contents; plain text on it is put back.
param([Parameter(Mandatory)][string]$out)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type @"
using System; using System.Runtime.InteropServices; using System.Text;
public static class Clip {
  [DllImport("user32.dll")] public static extern bool OpenClipboard(IntPtr h);
  [DllImport("user32.dll")] public static extern bool CloseClipboard();
  [DllImport("user32.dll")] public static extern uint EnumClipboardFormats(uint f);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClipboardFormatName(uint f, StringBuilder s, int n);
  [DllImport("user32.dll")] public static extern IntPtr GetClipboardData(uint f);
  [DllImport("kernel32.dll")] public static extern IntPtr GlobalLock(IntPtr h);
  [DllImport("kernel32.dll")] public static extern bool GlobalUnlock(IntPtr h);
  [DllImport("kernel32.dll")] public static extern UIntPtr GlobalSize(IntPtr h);
  public static byte[] Bytes(uint f) {
    IntPtr h = GetClipboardData(f); if (h == IntPtr.Zero) return null;
    IntPtr p = GlobalLock(h); if (p == IntPtr.Zero) return null;
    var b = new byte[(int)GlobalSize(h)]; Marshal.Copy(p, b, 0, b.Length); GlobalUnlock(h); return b;
  }
}
"@
$kept = if ([Windows.Forms.Clipboard]::ContainsText()) { [Windows.Forms.Clipboard]::GetText() } else { $null }
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process; nothing touched." }
try {
  $o = $word.Options
  foreach ($n in 'PasteFormatWithinDocument', 'PasteFormatBetweenDocuments', 'PasteFormatBetweenStyledDocuments', 'PasteFormatFromExternalSource', 'SmartCutPaste') {
    "$n = $($o.$n)"
  }
  $doc = $word.Documents.Add()
  $s = $word.Selection
  $s.Style = 'Heading 1'; $s.TypeText('A heading'); $s.TypeParagraph()
  $s.Style = 'Normal'
  $s.Font.Bold = 1; $s.TypeText('bold '); $s.Font.Bold = 0
  $s.Font.Italic = 1; $s.TypeText('italic '); $s.Font.Italic = 0
  $s.Font.Underline = 1; $s.TypeText('under '); $s.Font.Underline = 0
  $s.Font.Color = 255; $s.Font.Size = 16; $s.TypeText('red16 '); $s.Font.Reset()
  $s.Range.HighlightColorIndex = 7; $s.TypeText('marked'); $s.Range.HighlightColorIndex = 0
  $s.TypeParagraph()
  $s.ParagraphFormat.Alignment = 1; $s.TypeText('centred'); $s.TypeParagraph(); $s.ParagraphFormat.Alignment = 0
  $s.Range.ListFormat.ApplyBulletDefault(); $s.TypeText('bullet one'); $s.TypeParagraph(); $s.TypeText('bullet two'); $s.TypeParagraph()
  $s.Range.ListFormat.RemoveNumbers(); $s.Style = 'Normal'
  $s.Range.ListFormat.ApplyNumberDefault(); $s.TypeText('number one'); $s.TypeParagraph()
  $s.Range.ListFormat.RemoveNumbers(); $s.Style = 'Normal'
  $s.TypeText('a '); $doc.Hyperlinks.Add($s.Range, 'https://example.com/', '', '', 'link') | Out-Null
  $s.EndKey(6) | Out-Null; $s.TypeParagraph()
  $t = $doc.Tables.Add($s.Range, 2, 2); $t.Style = 'Table Grid'
  $t.Cell(1,1).Range.Text = 'r1c1'; $t.Cell(1,2).Range.Text = 'r1c2'
  $t.Cell(2,1).Range.Text = 'r2c1'; $t.Cell(2,2).Range.Text = 'r2c2'
  $doc.Content.Copy()
  Start-Sleep -Milliseconds 500
  if (-not [Clip]::OpenClipboard([IntPtr]::Zero)) { throw "clipboard busy" }
  try {
    $f = 0
    while (($f = [Clip]::EnumClipboardFormats($f)) -ne 0) {
      $name = New-Object Text.StringBuilder 128
      [Clip]::GetClipboardFormatName($f, $name, 128) | Out-Null
      # Handles that are not memory blocks cannot be read this way.
      $b = if ($f -in 2, 3, 14) { $null } else { [Clip]::Bytes($f) }
      "format $f '$name' $(if ($b) { $b.Length } else { '-' })"
      if ($b -and "$name" -in 'HTML Format', 'Rich Text Format') {
        [IO.File]::WriteAllBytes("$out\word-$("$name".Split(' ')[0].ToLower()).txt", $b)
      }
    }
  } finally { [Clip]::CloseClipboard() | Out-Null }
  $doc.Close([ref]0)

  # What Word's own Paste makes of plain HTML, as another program would put it there.
  $body = '<h1>Head</h1><p><b>bold</b> <i>ital</i> <u>under</u> <s>struck</s> x<sup>2</sup> ' +
    '<span style="font-family:Georgia;font-size:18pt;color:#c00000;background-color:#ffff00">styled</span></p>' +
    '<p style="text-align:center;margin-left:36pt">centre</p><p>plain <a href="https://example.com/">link</a></p>' +
    '<ul><li>dot<ul><li>deeper</li></ul></li></ul><ol><li>one</li></ol>' +
    '<table border="1"><tr><th>a</th><td style="background-color:#ddeeff">b</td></tr><tr><td colspan="2">wide</td></tr></table>'
  $head = "Version:0.9`r`nStartHTML:{0:d10}`r`nEndHTML:{1:d10}`r`nStartFragment:{2:d10}`r`nEndFragment:{3:d10}`r`n"
  $open = '<html><body><!--StartFragment-->'; $close = '<!--EndFragment--></body></html>'
  $n = ($head -f 0, 0, 0, 0).Length
  $html = ($head -f $n, ($n + $open.Length + $body.Length + $close.Length), ($n + $open.Length), ($n + $open.Length + $body.Length)) + $open + $body + $close
  [Windows.Forms.Clipboard]::SetData([Windows.Forms.DataFormats]::Html, $html)
  $doc = $word.Documents.Add()
  $doc.Content.Paste()
  foreach ($p in $doc.Paragraphs) {
    $r = $p.Range; $f = $r.Font
    "P '{0}' style={1} align={2} left={3} before={4} after={5} font={6} size={7} table={8} list={9} level={10} mark='{11}'" -f `
      ($r.Text -replace '[\r\a]', ''), $r.Style.NameLocal, $p.Alignment, $p.LeftIndent, $p.SpaceBefore, $p.SpaceAfter,
      $f.Name, $f.Size, $r.Information(12), $r.ListFormat.ListType, $r.ListFormat.ListLevelNumber, $r.ListFormat.ListString
  }
  foreach ($w in $doc.Words) {
    $f = $w.Font
    if ($f.Bold -or $f.Italic -or $f.Underline -or $f.StrikeThrough -or $f.Superscript -or $f.Color -ne -16777216 -or $w.HighlightColorIndex) {
      "W '{0}' b={1} i={2} u={3} s={4} sup={5} color={6} hl={7} shade={8} font={9} size={10}" -f ($w.Text -replace '[\r\a]', ''),
        $f.Bold, $f.Italic, $f.Underline, $f.StrikeThrough, $f.Superscript, $f.Color, $w.HighlightColorIndex, $f.Shading.BackgroundPatternColor, $f.Name, $f.Size
    }
  }
  "links=$($doc.Hyperlinks.Count) tables=$($doc.Tables.Count)"
  $doc.Close([ref]0)
} finally {
  $word.Quit([ref]0)
  if ($null -ne $kept) { [Windows.Forms.Clipboard]::SetText($kept) } else { [Windows.Forms.Clipboard]::Clear() }
}
