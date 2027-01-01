# How Word blinks its caret, what its right-click menus hold, and how its window lays out at
# several widths. Screenshots go into $out; they can show the account's name, so keep them
# out of the repository. Word's window is brought to the front for a few seconds.
param([Parameter(Mandatory)][string]$out)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing, System.Windows.Forms
Add-Type @"
using System; using System.Runtime.InteropServices;
public static class N {
  public struct RECT { public int L, T, R, B; }
  [DllImport("user32.dll")] public static extern uint GetCaretBlinkTime();
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
  [DllImport("user32.dll")] public static extern bool MoveWindow(IntPtr h, int x, int y, int w, int ht, bool paint);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern void keybd_event(byte vk, byte scan, uint flags, IntPtr extra);
  [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, IntPtr pid);
  [DllImport("user32.dll")] static extern bool AttachThreadInput(uint a, uint b, bool on);
  [DllImport("user32.dll")] static extern bool BringWindowToTop(IntPtr h);
  [DllImport("user32.dll")] static extern bool ShowWindow(IntPtr h, int how);
  [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();
  public static void Raise(IntPtr h) {
    uint me = GetCurrentThreadId(), other = GetWindowThreadProcessId(GetForegroundWindow(), IntPtr.Zero);
    AttachThreadInput(me, other, true); ShowWindow(h, 6); ShowWindow(h, 9); BringWindowToTop(h); SetForegroundWindow(h); AttachThreadInput(me, other, false);
  }
}
"@
[N]::SetProcessDPIAware() | Out-Null
"system caret blink time: $([N]::GetCaretBlinkTime()) ms"
function Screen($x, $y, $w, $h) {
  $bmp = New-Object Drawing.Bitmap $w, $h
  $g = [Drawing.Graphics]::FromImage($bmp); $g.CopyFromScreen($x, $y, 0, 0, $bmp.Size); $g.Dispose()
  $bmp
}
function Front($h) {
  # A key press of our own lets this process move the focus.
  [N]::keybd_event(0x12, 0, 0, [IntPtr]::Zero); [N]::keybd_event(0x12, 0, 2, [IntPtr]::Zero)
  [N]::Raise($h); Start-Sleep -Milliseconds 700
  if ([N]::GetForegroundWindow() -ne $h) { throw "Word did not come to the front" }
}
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process; nothing touched." }
try {
  $word.Visible = $true
  $doc = $word.Documents.Add()
  $s = $word.Selection
  $s.TypeText('Plain text with a mispeled word and ')
  $doc.Hyperlinks.Add($s.Range, 'https://example.com/', '', '', 'a link') | Out-Null
  $s.EndKey(6) | Out-Null; $s.TypeParagraph()
  $s.Range.ListFormat.ApplyBulletDefault(); $s.TypeText('a list item'); $s.TypeParagraph()
  $s.Range.ListFormat.RemoveNumbers(); $s.Style = 'Normal'; $s.TypeParagraph()
  $t = $doc.Tables.Add($s.Range, 2, 2); $t.Style = 'Table Grid'; $t.Cell(1,1).Range.Text = 'cell'

  foreach ($bar in 'Text', 'Table Text', 'Lists', 'Hyperlink Context Menu', 'Spelling') {
    "== $bar"
    foreach ($c in $word.CommandBars.Item($bar).Controls) {
      if ($c.Visible) { "{0}{1} [{2}]" -f $(if ($c.BeginGroup) { '--- ' } else { '' }), $c.Caption, $(if ($c.Enabled) { 'on' } else { 'off' }) }
    }
  }

  $h = [IntPtr]$word.ActiveWindow.Hwnd
  $word.WindowState = 0
  [N]::MoveWindow($h, 100, 60, 1300, 850, $true) | Out-Null
  Front $h
  $s.HomeKey(6) | Out-Null
  Start-Sleep 1

  # The caret: whether the strip where it stands is dark, every 40 ms.
  $l = 0; $top = 0; $wide = 0; $tall = 0
  $word.ActiveWindow.GetPoint([ref]$l, [ref]$top, [ref]$wide, [ref]$tall, $s.Range)
  "caret at $l,$top, height $tall"
  $clock = [Diagnostics.Stopwatch]::StartNew()
  $last = $null; $changes = @()
  while ($clock.ElapsedMilliseconds -lt 7000) {
    $bmp = Screen ($l - 3) ($top + 2) 7 ([Math]::Max(4, $tall - 4))
    $column = $false
    for ($x = 0; $x -lt $bmp.Width; $x++) {
      $dark = 0
      for ($y = 0; $y -lt $bmp.Height; $y++) { if ($bmp.GetPixel($x, $y).GetBrightness() -lt 0.35) { $dark++ } }
      if ($dark -ge $bmp.Height - 1) { $column = $true }
    }
    $bmp.Dispose()
    if ($column -ne $last) { $changes += "$($clock.ElapsedMilliseconds):$(if ($column) { 'shown' } else { 'hidden' })"; $last = $column }
    Start-Sleep -Milliseconds 40
  }
  "caret changes (ms): $($changes -join ' ')"

  # The menu Shift+F10 opens, which is the right-click menu.
  Front $h
  [Windows.Forms.SendKeys]::SendWait('+{F10}'); Start-Sleep -Milliseconds 1200
  $bmp = Screen 100 60 1300 850; $bmp.Save("$out\word-context.png"); $bmp.Dispose()
  [Windows.Forms.SendKeys]::SendWait('{ESC}{ESC}'); Start-Sleep -Milliseconds 400

  foreach ($w in 1400, 1000, 700) {
    [N]::MoveWindow($h, 100, 60, $w, 850, $true) | Out-Null
    Start-Sleep -Milliseconds 900
    $r = New-Object N+RECT; [N]::GetWindowRect($h, [ref]$r) | Out-Null
    $bmp = Screen $r.L $r.T ($r.R - $r.L) ($r.B - $r.T); $bmp.Save("$out\word-width$w.png"); $bmp.Dispose()
    "width $($w): window $($r.R - $r.L), zoom $($word.ActiveWindow.View.Zoom.Percentage)"
  }
  $doc.Close([ref]0)
} finally { $word.Quit([ref]0) }
