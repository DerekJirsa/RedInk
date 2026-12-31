# How Word arranges its window: the controls of the ribbon and status bar with their places,
# and screenshots of the pages. Writes word1.png and word2.png beside itself; they can show the
# signed-in account's name, so they are not kept in the repository.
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
  $d.Content.Text = (@('The quick brown fox jumps over the lazy dog and keeps running across the page.') * 60) -join "`r"
  $word.Selection.HomeKey(6) | Out-Null
  $h = [IntPtr]$word.ActiveWindow.Hwnd
  $word.WindowState = 0
  [N]::MoveWindow($h, 20, 20, 1300, 900, $true) | Out-Null
  $v = $word.ActiveWindow.View
  "dpi $([N]::GetDpiForWindow($h)); view $($v.Type); zoom $($v.Zoom.Percentage); ruler $($word.ActiveWindow.DisplayRulers); vscroll $($word.ActiveWindow.DisplayVerticalScrollBar); pageWhitespace $($v.DisplayPageBoundaries); smoothScroll $($word.Options.SmoothCursorScroll)"
  Start-Sleep 2
  Shot $h 'word1'
  # Every control of the window, as accessibility sees it.
  $root = [Windows.Automation.AutomationElement]::FromHandle($h)
  $r0 = $root.Current.BoundingRectangle
  "window $($r0.Width) x $($r0.Height)"
  $walk = [Windows.Automation.TreeWalker]::ControlViewWalker
  $script:n = 0
  function Walk($e, $depth) {
    if ($script:n -gt 450 -or $depth -gt 9) { return }
    $c = $walk.GetFirstChild($e)
    while ($c) {
      $i = $c.Current; $b = $i.BoundingRectangle
      $kind = $i.ControlType.ProgrammaticName -replace 'ControlType\.', ''
      if (-not $b.IsEmpty -and $b.Width -gt 0) {
        $script:n++
        ('  ' * $depth) + "$kind '$(if ($kind -in 'Window','TitleBar','MenuItem') { '' } else { $i.Name })' $([int]($b.X - $r0.X)),$([int]($b.Y - $r0.Y)) $([int]$b.Width)x$([int]$b.Height)"
        if ($kind -ne 'Document') { Walk $c ($depth + 1) }
      }
      $c = $walk.GetNextSibling($c)
    }
  }
  Walk $root 0
  # Scroll to the join of two pages.
  $word.ActiveWindow.ScrollIntoView($d.Range($d.Content.End - 2500, $d.Content.End - 2400), $true)
  $word.ActiveWindow.VerticalPercentScrolled = 45
  Shot $h 'word2'
  $d.Close([ref]0)
} finally { $word.Quit([ref]0); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
