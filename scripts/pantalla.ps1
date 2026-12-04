# Captura toda la pantalla sin tocar ninguna ventana:  pantalla.ps1 -Salida ruta.png
param([string]$Salida)
Add-Type -AssemblyName System.Drawing, System.Windows.Forms
Add-Type 'using System.Runtime.InteropServices; public class PantallaDpi { [DllImport("user32.dll")] public static extern bool SetProcessDPIAware(); }'
[PantallaDpi]::SetProcessDPIAware() | Out-Null
$b = [System.Windows.Forms.Screen]::PrimaryScreen.Bounds
$bmp = New-Object Drawing.Bitmap $b.Width, $b.Height
$g = [Drawing.Graphics]::FromImage($bmp); $g.CopyFromScreen(0, 0, 0, 0, $bmp.Size); $g.Dispose()
$bmp.Save($Salida, [Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
"Captura: $Salida"
