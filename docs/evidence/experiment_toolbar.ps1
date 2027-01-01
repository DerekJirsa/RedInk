# How Word's ribbon buttons and drop-down galleries look: sizes of the controls, and what
# the Borders, Shading, highlight and font colour menus hold. Writes screenshots into $out;
# they can show the signed-in account's name, so keep them out of the repository.
param([Parameter(Mandatory)][string]$out)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing, UIAutomationClient, UIAutomationTypes
Add-Type @"
using System; using System.Runtime.InteropServices; using System.Collections.Generic;
public static class N {
  public struct RECT { public int L, T, R, B; }
  delegate bool Each(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] static extern bool EnumWindows(Each f, IntPtr l);
  [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr dc, uint flags);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool MoveWindow(IntPtr h, int x, int y, int w, int ht, bool paint);
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
  [DllImport("user32.dll")] public static extern uint GetDpiForWindow(IntPtr h);
  public static List<IntPtr> Windows(uint pid) {
    var all = new List<IntPtr>();
    EnumWindows((h, l) => { uint p; GetWindowThreadProcessId(h, out p); if (p == pid && IsWindowVisible(h)) all.Add(h); return true; }, IntPtr.Zero);
    return all;
  }
}
"@
[N]::SetProcessDPIAware() | Out-Null
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process; nothing touched." }
function Shot($h, $name) {
  $r = New-Object N+RECT; [N]::GetWindowRect($h, [ref]$r) | Out-Null
  if ($r.R - $r.L -lt 40 -or $r.B - $r.T -lt 40) { return $false }
  $bmp = New-Object Drawing.Bitmap ($r.R - $r.L), ($r.B - $r.T)
  $g = [Drawing.Graphics]::FromImage($bmp); $dc = $g.GetHdc()
  [N]::PrintWindow($h, $dc, 2) | Out-Null
  $g.ReleaseHdc($dc); $g.Dispose(); $bmp.Save("$out\$name.png"); $bmp.Dispose()
  return $true
}
function Found($root, $name) {
  $root.FindAll('Descendants', (New-Object Windows.Automation.PropertyCondition ([Windows.Automation.AutomationElement]::NameProperty), $name))
}
try {
  $word.Visible = $true; $word.DisplayAlerts = 0
  $d = $word.Documents.Add()
  $d.Content.Text = 'one two three'
  $h = [IntPtr]$word.ActiveWindow.Hwnd
  $word.WindowState = 0
  [N]::MoveWindow($h, 20, 20, 1700, 900, $true) | Out-Null
  Start-Sleep 3
  "dpi $([N]::GetDpiForWindow($h))"
  Shot $h 'word-home' | Out-Null
  $root = [Windows.Automation.AutomationElement]::FromHandle($h)
  $main = @([N]::Windows([uint32]$new[0]))
  $names = @('Borders', 'Shading', 'Text Highlight Color', 'Font Color', 'Bullets', 'tab:Layout', 'Margins', 'Page Orientation', 'Page Size', 'Add or Remove Columns', 'Columns', 'Breaks', 'tab:Insert', 'Add a Table', 'Table', 'Page Number')
  foreach ($name in $names) {
    if ($name.StartsWith('tab:')) {
      foreach ($e in @(Found $root $name.Substring(4))) {
        $p = $null
        if ($e.TryGetCurrentPattern([Windows.Automation.SelectionItemPattern]::Pattern, [ref]$p)) { $p.Select(); break }
      }
      Start-Sleep 2
      Shot $h "word-$($name.Substring(4))" | Out-Null
      continue
    }
    $opened = $false
    foreach ($e in @(Found $root $name)) {
      $b = $e.Current.BoundingRectangle
      "== $name : $($e.Current.ControlType.ProgrammaticName -replace 'ControlType\.','') $($b.Width)x$($b.Height)"
      foreach ($part in @($e) + @($e.FindAll('Descendants', [Windows.Automation.Condition]::TrueCondition))) {
        $p = $null
        if (-not $opened -and $part.TryGetCurrentPattern([Windows.Automation.ExpandCollapsePattern]::Pattern, [ref]$p)) {
          try { $p.Expand(); $opened = $true; $pattern = $p } catch { "   expand failed: $($_.Exception.Message)" }
        }
      }
      if ($opened) { break }
    }
    if (-not $opened) { "$name did not open"; continue }
    Start-Sleep 2
    $i = 0
    foreach ($w in @([N]::Windows([uint32]$new[0]) | Where-Object { $_ -notin $main })) {
      $file = "word-$($name -replace ' ','')-$i"
      if (Shot $w $file) {
        $pop = [Windows.Automation.AutomationElement]::FromHandle($w)
        $r0 = $pop.Current.BoundingRectangle
        "-- $file $($r0.Width)x$($r0.Height)"
        foreach ($c in @($pop.FindAll('Descendants', [Windows.Automation.Condition]::TrueCondition))) {
          $k = $c.Current; $bb = $k.BoundingRectangle
          if (-not $bb.IsEmpty -and $k.Name) { "   $($k.ControlType.ProgrammaticName -replace 'ControlType\.','') '$($k.Name)' $([int]($bb.X-$r0.X)),$([int]($bb.Y-$r0.Y)) $([int]$bb.Width)x$([int]$bb.Height)" }
        }
        $i++
      }
    }
    try { $pattern.Collapse() } catch {}
    Start-Sleep 1
  }
  $d.Close([ref]0)
} finally { $word.Quit([ref]0); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
