# Llena el Informe de Medicion (RE6) con los integrantes y las paginas del informe final.
# Requisito: informe\INFORME_MEDICION_CIIN1487R_EF.docx abierto en Microsoft Word.
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$doc = [Runtime.InteropServices.Marshal]::BindToMoniker("$root\informe\INFORME_MEDICION_CIIN1487R_EF.docx")
"Word: " + $doc.Application.Path

# integrantes
$nombres = @('OBLEA UKUNCHAM, Channel Jennifer', 'VASQUEZ VALDERRAMA, Jean Pool Alexander', 'GUTIERREZ CABANILLAS, Luiz Orlando', 'DOMINGUEZ PAIRAZAMAN, David Estevan')
$t1 = $doc.Tables.Item(1)
for ($i = 0; $i -lt 4; $i++) { $t1.Cell($i + 2, 2).Range.Text = $nombres[$i] }
for ($r = $t1.Rows.Count; $r -ge 6; $r--) { $t1.Rows.Item($r).Delete() }   # quita filas vacias 5 y 6

# grupo
$rng = $doc.Content; $f = $rng.Find; $f.Text = 'Grupo x'; $f.MatchCase = $true
if ($f.Execute()) { $rng.Text = 'Grupo 7' }

# paginas del informe final (INFORME_CIIN1487R_EF.pdf)
$pag = [ordered]@{
  'Capítulo IV' = '17-20'; '4.1' = '17'; '4.2' = '18'; '4.3' = '18'; '4.4' = '19'; '4.5' = '19'; '4.6' = '20'; '4.7' = '20'
  'Capítulo V' = '20-24'; '5.1' = '20'; '5.2' = '21'; '5.3' = '21-22'; '5.4' = '22 (pruebas en Anexo F, pág. 37)'
  'Capítulo VI' = '24-27'; '6.1' = '24'; '6.2' = '25'; '6.3' = '25-26 (tabla completa EXP-01 en Anexo E, pág. 34)'; '6.4' = '26'; '6.5' = '27'
  'Capítulo VII' = '27-29'; '7.1' = '28'; '7.2' = '28'; '7.3' = '28-29'
}
$anexos = 'Manifiesto de evidencias y datasets: 31-32; Anexo E (resultados completos): 34; Anexo D (código comentado): 38-41'
foreach ($k in 2, 3, 4) {
  $t = $doc.Tables.Item($k)
  for ($r = 1; $r -le $t.Rows.Count; $r++) {
    try { $c1 = ($t.Cell($r, 1).Range.Text -replace '[\r\a]', '').Trim(); $c2 = $t.Cell($r, 2) } catch { continue }
    $valor = $null
    foreach ($e in $pag.Keys) {
      if ($c1 -eq $e -or $c1.StartsWith("$e ") -or ($e -like 'Cap*' -and $c1 -like "*$e")) { $valor = $pag[$e]; break }
    }
    if ($c1 -like 'Anexos C, D y E*') { $valor = $anexos }
    if ($valor) { $c2.Range.Text = $valor; Write-Host "T$k | $c1 -> $valor" }
  }
  $t.Range.Font.Name = 'Arial'; $t.Range.Font.Size = 10; $t.Range.Font.Bold = $false; $t.Range.Font.Color = 0; $t.Rows.Item(1).Range.Font.Bold = $true
}
$doc.Save()
$doc.ExportAsFixedFormat("$root\informe\INFORME_MEDICION_CIIN1487R_EF.pdf", 17)
"Paginas: " + $doc.ComputeStatistics(2)
