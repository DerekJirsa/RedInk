# Looks at Word's rulers, zoom limits and fits, and navigation pane, in its own Word instance.
# Screenshots are written next to the script; they can show the account name, so keep them out of git.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing, UIAutomationClient, UIAutomationTypes
Add-Type @"
using System; using System.Runtime.InteropServices;
public static class N {
  public struct RECT { public int L, T, R, B; }
  [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr dc, uint flags);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool MoveWindow(IntPtr h, int x, int y, int w, int ht, bool paint);
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
  [DllImport("user32.dll")] public static extern uint GetDpiForWindow(IntPtr h);
}
"@
[N]::SetProcessDPIAware() | Out-Null
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process; nothing touched." }
function Shot($h, $name) {
  Start-Sleep -Milliseconds 800
  $r = New-Object N+RECT; [N]::GetWindowRect($h, [ref]$r) | Out-Null
  $bmp = New-Object Drawing.Bitmap ($r.R - $r.L), ($r.B - $r.T)
  $g = [Drawing.Graphics]::FromImage($bmp); $dc = $g.GetHdc()
  [N]::PrintWindow($h, $dc, 2) | Out-Null
  $g.ReleaseHdc($dc); $g.Dispose(); $bmp.Save("$PSScriptRoot\$name.png"); $bmp.Dispose()
}
try {
  $word.Visible = $true; $word.DisplayAlerts = 0
  $d = $word.Documents.Add()
  $i = 0
  $text = foreach ($c in 1..3) { "Chapter $c"; foreach ($k in 1..6) { 'The quick brown fox jumps over the lazy dog and keeps running across the page.' }; "Section $c.1"; 'Body text.'; "Detail $c.1.1"; 'More body text.' }
  $d.Content.Text = $text -join "`r"
  foreach ($p in $d.Paragraphs) { $t = $p.Range.Text; if ($t -like 'Chapter*') { $p.Style = -2 } elseif ($t -like 'Section*') { $p.Style = -3 } elseif ($t -like 'Detail*') { $p.Style = -4 } }
  $p = $d.Paragraphs(2); $p.LeftIndent = 36; $p.FirstLineIndent = 18; $p.RightIndent = 54
  $h = [IntPtr]$word.ActiveWindow.Hwnd
  $word.WindowState = 0
  [N]::MoveWindow($h, 20, 20, 1300, 900, $true) | Out-Null
  $win = $word.ActiveWindow; $v = $win.View
  "unit $($word.Options.MeasurementUnit)"
  $win.DisplayRulers = $true; $win.DisplayVerticalRuler = $true
  $win.DocumentMap = $true
  $d.Paragraphs(2).Range.Select(); $word.Selection.Collapse(1)
  Start-Sleep 2
  Shot $h 'w_ruler'
  "nav width $($win.DocumentMapPercentWidth)"
  foreach ($z in 1, 9, 10, 500, 501, 600) { try { $v.Zoom.Percentage = $z; "zoom $z -> $($v.Zoom.Percentage)" } catch { "zoom $z refused" } }
  foreach ($fit in @(@(1,'whole page'), @(2,'page width'), @(3,'text width'))) { $v.Zoom.PageFit = 0; $v.Zoom.Percentage = 100; $v.Zoom.PageFit = $fit[0]; Start-Sleep 1; "$($fit[1]): $($v.Zoom.Percentage)% usable $($win.UsableWidth) x $($win.UsableHeight)" }
  $v.Zoom.PageFit = 0; $v.Zoom.Percentage = 150; Start-Sleep 1
  Shot $h 'w_zoom'
  $v.Zoom.Percentage = 50; Start-Sleep 1
  Shot $h 'w_zoom50'
  $d.Close([ref]0)
} finally { $word.Quit([ref]0); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
