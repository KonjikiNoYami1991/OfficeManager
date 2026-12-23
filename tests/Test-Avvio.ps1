<#
.SYNOPSIS
    Prova di avvio: apre l'interfaccia dal file .bat o dal programma come farebbe una persona, aspetta che legga i dati e la chiude.
#>
param([string]$File)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$log = Join-Path $env:LOCALAPPDATA 'OfficeManager\interfaccia.log'
Remove-Item -LiteralPath $log -ErrorAction SilentlyContinue
if (-not $File) { $File = Join-Path $root 'Avvia-OfficeManager.bat' }
Start-Process -FilePath $File
$limit = (Get-Date).AddMinutes(2)
$window = $null
while (-not $window -and (Get-Date) -lt $limit) {
    Start-Sleep -Seconds 1
    $window = Get-Process -Name powershell, OfficeManager -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -eq 'Office Manager' } | Select-Object -First 1
}
if (-not $window) { Write-Output 'La finestra non si e'' aperta.'; Get-Content -LiteralPath $log -ErrorAction SilentlyContinue; exit 1 }
Write-Output "Finestra aperta (processo $($window.ProcessName), $($window.Id))."
do { Start-Sleep -Seconds 1; $text = [string](Get-Content -LiteralPath $log -Raw) } until ($text -match 'Fine: codice \d+' -or (Get-Date) -gt $limit)
$null = $window.CloseMainWindow()
$closed = $window.WaitForExit(20000)
if (-not $closed) { Stop-Process -Id $window.Id -Force }
Write-Output $text
if ($text -notmatch 'Fine: codice 0' -or $text -match 'ERRORE' -or -not $closed) { Write-Output "Avvio non riuscito (chiusa: $closed)."; exit 1 }
Write-Output "Avvio di $(Split-Path $File -Leaf), lettura dei dati e chiusura: tutto bene."
exit 0
