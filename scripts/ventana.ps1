# Captura una ventana con PrintWindow (sirve para apps con aceleracion grafica como Power BI)
#   ventana.ps1 -Proceso PBIDesktop -Salida img.png [-Frente]
param([string]$Proceso, [string]$Salida, [switch]$Frente)
Add-Type -AssemblyName System.Drawing
Add-Type @'
using System; using System.Runtime.InteropServices;
public class VentanaCap {
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr hdc, uint f);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern bool ShowWindowAsync(IntPtr h, int c);
  [DllImport("user32.dll")] public static extern void keybd_event(byte k, byte s, int f, int e);
  public struct RECT { public int L, T, R, B; }
}
'@
[VentanaCap]::SetProcessDPIAware() | Out-Null
$p = Get-Process $Proceso | ? { $_.MainWindowHandle -ne 0 } | Select-Object -First 1
$h = $p.MainWindowHandle
if ($Frente) {
  [VentanaCap]::keybd_event(0x12, 0, 0, 0); [VentanaCap]::keybd_event(0x12, 0, 2, 0)
  [VentanaCap]::ShowWindowAsync($h, 3) | Out-Null; [VentanaCap]::SetForegroundWindow($h) | Out-Null
  Start-Sleep -Milliseconds 800
}
$r = New-Object VentanaCap+RECT; [VentanaCap]::GetWindowRect($h, [ref]$r) | Out-Null
$w = $r.R - $r.L; $hh = $r.B - $r.T
$bmp = New-Object Drawing.Bitmap $w, $hh
$g = [Drawing.Graphics]::FromImage($bmp); $dc = $g.GetHdc()
[VentanaCap]::PrintWindow($h, $dc, 2) | Out-Null
$g.ReleaseHdc($dc); $g.Dispose()
$bmp.Save($Salida, [Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
"Captura: $Salida ($w x $hh)"
