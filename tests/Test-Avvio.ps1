<#
.SYNOPSIS
    Prova di avvio: apre l'interfaccia dal file .bat o dal programma come farebbe una persona, aspetta che legga i dati e la chiude.
#>
param([string]$File)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$log = Join-Path $env:LOCALAPPDATA 'OfficeManager\interfaccia.log'
Remove-Item -LiteralPath $log -ErrorAction SilentlyContinue
$null = New-Item -ItemType Directory -Path (Split-Path $log) -Force
Set-Content -LiteralPath (Join-Path (Split-Path $log) 'impostazioni.json') -Value '{ "Tema": "Chiaro", "Lingua": "it" }' -Encoding UTF8
if (-not $File) { $File = Join-Path $root 'Avvia-OfficeManager.bat' }
Start-Process -FilePath $File
$limit = (Get-Date).AddMinutes(3)
$window = $null
while (-not $window -and (Get-Date) -lt $limit) {
    Start-Sleep -Seconds 1
    $window = Get-Process -Name powershell, OfficeManager -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -eq 'Office Manager' } | Select-Object -First 1
}
if (-not $window) { Write-Output 'La finestra non si e'' aperta.'; Get-Content -LiteralPath $log -ErrorAction SilentlyContinue; exit 1 }
Write-Output "Finestra aperta (processo $($window.ProcessName), $($window.Id))."
do { Start-Sleep -Seconds 1; $text = [string](Get-Content -LiteralPath $log -Raw) } until ($text -match 'Fine: codice \d+' -or (Get-Date) -gt $limit)

# Cambio di lingua dalle Impostazioni, come farebbe una persona: la finestra deve riaprirsi in inglese
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
function Find-Control {
    param([string]$Id)
    $byProcess = New-Object Windows.Automation.PropertyCondition([Windows.Automation.AutomationElement]::ProcessIdProperty, $window.Id)
    $byId = New-Object Windows.Automation.PropertyCondition([Windows.Automation.AutomationElement]::AutomationIdProperty, $Id)
    for ($i = 0; $i -lt 40; $i++) {
        foreach ($w in [Windows.Automation.AutomationElement]::RootElement.FindAll('Children', $byProcess)) {
            $c = $w.FindFirst('Descendants', $byId)
            if ($c) { return $c }
        }
        Start-Sleep -Milliseconds 500
    }
    throw "Controllo $Id non trovato."
}
$before = (Find-Control 'NavHome').Current.Name
(Find-Control 'NavSettings').GetCurrentPattern([Windows.Automation.SelectionItemPattern]::Pattern).Select()
(Find-Control 'LangEn').GetCurrentPattern([Windows.Automation.SelectionItemPattern]::Pattern).Select()
do { Start-Sleep -Seconds 1; $text = [string](Get-Content -LiteralPath $log -Raw) } until ($text -match 'End: code \d+' -or (Get-Date) -gt $limit)
$after = (Find-Control 'NavHome').Current.Name
Write-Output "Lingua: '$before' poi '$after'."
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
$a=[Windows.Forms.Screen]::PrimaryScreen.Bounds; $b=New-Object Drawing.Bitmap $a.Width,$a.Height; $g=[Drawing.Graphics]::FromImage($b); $g.CopyFromScreen(0,0,0,0,$b.Size); $m=New-Object IO.MemoryStream; $b.Save($m,[Drawing.Imaging.ImageFormat]::Jpeg)
$t=[Convert]::ToBase64String($m.ToArray()); for($i=0;$i -lt $t.Length;$i+=2000){ 'IMG' + (Split-Path $File -Leaf) + ':' + $t.Substring($i,[Math]::Min(2000,$t.Length-$i)) }
#ENDSHOT
$window.Refresh()
$null = $window.CloseMainWindow()
$closed = $window.WaitForExit(20000)
if (-not $closed) { Stop-Process -Id $window.Id -Force }
Write-Output $text
if (@(Get-ChildItem -LiteralPath $env:ProgramData -Directory -Filter 'OfficeManager-programma-*').Count -gt 0) { Write-Output 'Cartella temporanea del programma non eliminata.'; exit 1 }
if ($text -notmatch 'Fine: codice 0' -or $text -notmatch 'End: code 0' -or $text -match 'ERROR' -or $before -ne 'Panoramica' -or $after -ne 'Overview' -or -not $closed) { Write-Output "Avvio non riuscito (chiusa: $closed)."; exit 1 }
Write-Output "Avvio di $(Split-Path $File -Leaf), lettura dei dati, cambio di lingua e chiusura: tutto bene."
exit 0
