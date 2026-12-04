# Abre una consola, ejecuta un comando real (ej. mongosh), captura la ventana y la cierra.
#   captura_consola.ps1 -Titulo "MongoDB CREATE" -Comando "mongosh --file mongodb/02_create.js" -Salida img.png
param([string]$Titulo, [string]$Comando, [string]$Salida, [int]$Columnas = 110, [int]$Filas = 32, [int]$Espera = 6, [string]$Preparar = "")
Add-Type -AssemblyName System.Drawing
Add-Type @'
using System; using System.Text; using System.Runtime.InteropServices;
public class Consola {
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc f, IntPtr l);
  [DllImport("user32.dll")] public static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr hdc, uint f);
  [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
  public struct RECT { public int L, T, R, B; }
  public static IntPtr Buscar(string t) { IntPtr r = IntPtr.Zero; EnumWindows((h, l) => { var s = new StringBuilder(256); GetWindowText(h, s, 256); if (IsWindowVisible(h) && s.ToString().Contains(t)) { r = h; return false; } return true; }, IntPtr.Zero); return r; }
}
'@
[Consola]::SetProcessDPIAware() | Out-Null
$raiz = Split-Path $PSScriptRoot
$cmd = "$Preparar `$Host.UI.RawUI.WindowTitle='$Titulo'; mode con: cols=$Columnas lines=$Filas; cd '$raiz'; Write-Host ('PS ' + (Get-Location) + '> $($Comando.Replace("'", "''"))') -ForegroundColor Yellow; $Comando; Start-Sleep 60"
Start-Process conhost.exe -ArgumentList "powershell.exe -NoProfile -NoExit -Command `"$cmd`""
Start-Sleep $Espera
$h = [Consola]::Buscar($Titulo)
if ($h -eq [IntPtr]::Zero) { "No se encontro la ventana $Titulo"; return }
$r = New-Object Consola+RECT; [Consola]::GetWindowRect($h, [ref]$r) | Out-Null
$bmp = New-Object Drawing.Bitmap ($r.R - $r.L), ($r.B - $r.T)
$g = [Drawing.Graphics]::FromImage($bmp); $dc = $g.GetHdc(); [Consola]::PrintWindow($h, $dc, 2) | Out-Null; $g.ReleaseHdc($dc); $g.Dispose()
$bmp.Save($Salida, [Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
[Consola]::PostMessage($h, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero) | Out-Null   # cierra la consola
"Captura: $Salida"

