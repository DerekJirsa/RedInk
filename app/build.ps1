# Builds redink.exe, puts the icon inside it and makes it open without a console. Blood 0.0.28 has no way to add
# resources, so this uses the Windows resource update calls afterwards.
# The window, the taskbar, Explorer and shortcuts all read icon number 1.
$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot
if (-not (Get-Command blood -ErrorAction SilentlyContinue)) {
    $env:PATH = "$env:LOCALAPPDATA\Programs\Blood\bin;$env:PATH"
}

blood build redink.main -o redink.exe
if ($LASTEXITCODE -ne 0) { throw 'The build failed' }

Add-Type @"
using System; using System.ComponentModel; using System.IO; using System.Runtime.InteropServices;
public static class ExeIcon {
  [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)]
  static extern IntPtr BeginUpdateResource(string file, bool deleteExisting);
  [DllImport("kernel32.dll", SetLastError=true)]
  static extern bool UpdateResource(IntPtr h, IntPtr type, IntPtr name, ushort lang, byte[] data, uint size);
  [DllImport("kernel32.dll", SetLastError=true)]
  static extern bool EndUpdateResource(IntPtr h, bool discard);

  public static void Set(string exe, string ico) {
    byte[] file = File.ReadAllBytes(ico);
    int count = BitConverter.ToUInt16(file, 4);
    var group = new MemoryStream();
    group.Write(file, 0, 6);
    IntPtr h = BeginUpdateResource(exe, false);
    if (h == IntPtr.Zero) throw new Win32Exception();
    for (int i = 0; i < count; i++) {
      int entry = 6 + 16 * i;
      int size = BitConverter.ToInt32(file, entry + 8);
      var image = new byte[size];
      Array.Copy(file, BitConverter.ToInt32(file, entry + 12), image, 0, size);
      // RT_ICON = 3: one resource per size
      if (!UpdateResource(h, (IntPtr)3, (IntPtr)(i + 1), 0, image, (uint)size)) throw new Win32Exception();
      group.Write(file, entry, 12);
      group.Write(BitConverter.GetBytes((ushort)(i + 1)), 0, 2);
    }
    byte[] dir = group.ToArray();
    // RT_GROUP_ICON = 14, resource number 1
    if (!UpdateResource(h, (IntPtr)14, (IntPtr)1, 0, dir, (uint)dir.Length)) throw new Win32Exception();
    if (!EndUpdateResource(h, false)) throw new Win32Exception();
  }
}
"@
[ExeIcon]::Set((Join-Path $PSScriptRoot 'redink.exe'), (Join-Path $PSScriptRoot 'assets\redink.ico'))

# Blood builds a console program, so Windows would open a terminal beside the window.
# The subsystem field of the exe header says which: 3 is console, 2 is windowed.
$exe = [IO.File]::Open((Join-Path $PSScriptRoot 'redink.exe'), 'Open', 'ReadWrite')
try {
    $read = New-Object IO.BinaryReader $exe
    $exe.Position = 0x3C
    # Past the PE signature and the file header, 68 bytes into the optional header.
    $at = $read.ReadInt32() + 24 + 68
    $exe.Position = $at
    $kind = $read.ReadUInt16()
    if ($kind -ne 3 -and $kind -ne 2) { throw "Unexpected subsystem $kind in redink.exe" }
    $exe.Position = $at
    $exe.Write([byte[]](2, 0), 0, 2)
} finally { $exe.Dispose() }
'Built redink.exe with its icon, without a console'
