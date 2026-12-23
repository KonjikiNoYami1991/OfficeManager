<#
.SYNOPSIS
    Prova completa con un Office vero: installa Microsoft 365 (senza attivarlo), prova le azioni, poi rimuove tutto.
    SOLO su una macchina di prova usa e getta: disinstalla qualsiasi Office presente.
#>
param(
    [switch]$ConfermoMacchinaDiProva,
    [ValidateSet('Tutto', 'Modifiche', 'Aggiornamenti', 'Riparazioni', 'Migrazione', 'Pulizia', 'Offline')][string]$Gruppo = 'Tutto'
)
if (-not $ConfermoMacchinaDiProva) { Write-Output 'Rilancia con -ConfermoMacchinaDiProva: questa prova rimuove ogni Office presente.'; exit 3 }
$ErrorActionPreference = 'Continue'
$engine = Join-Path (Split-Path $PSScriptRoot) 'Office-Manager.ps1'
$results = @()

function Show-ClickToRun {
    $root = 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun'
    Get-ItemProperty "$root\Configuration" -ErrorAction SilentlyContinue |
        Select-Object ProductReleaseIds, Platform, VersionToReport, UpdateChannel, CDNBaseUrl, UpdatesEnabled, UpdateToVersion, ClientCulture, *ExcludedApps | Format-List | Out-String
}

function Get-InstalledProduct { return [string](Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction SilentlyContinue).ProductReleaseIds }

function Get-KeyName { return , @(Get-CimInstance SoftwareLicensingProduct -Filter "ApplicationID = '0ff1ce15-a989-479d-af46-f275c6370663' AND PartialProductKey IS NOT NULL" | ForEach-Object { $_.Name }) }

function Invoke-AsSystem {
    # Come fa l'agente NinjaOne: stesso motore, utente SYSTEM
    param([string[]]$EngineArgs)
    $dir = Join-Path $env:SystemRoot 'Temp\OfficeManagerProva'
    $null = New-Item -ItemType Directory -Path $dir -Force
    Copy-Item -LiteralPath $engine -Destination $dir -Force
    $out = Join-Path $dir 'uscita.txt'
    Remove-Item -LiteralPath $out -ErrorAction SilentlyContinue
    $line = "powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File `"$dir\Office-Manager.ps1`" $($EngineArgs -join ' ') > `"$out`" 2>&1"
    @('@echo off', $line, ">> `"$out`" echo CODICE=%ERRORLEVEL%") | Set-Content -LiteralPath (Join-Path $dir 'avvia.cmd') -Encoding ASCII
    $null = Register-ScheduledTask -TaskName 'OfficeManagerProva' -User 'SYSTEM' -RunLevel Highest -Force -Action (New-ScheduledTaskAction -Execute "$env:SystemRoot\System32\cmd.exe" -Argument "/c `"$dir\avvia.cmd`"")
    Start-ScheduledTask -TaskName 'OfficeManagerProva'
    $limit = (Get-Date).AddMinutes(30)
    do { Start-Sleep -Seconds 3; $text = [string](Get-Content -LiteralPath $out -Raw -ErrorAction SilentlyContinue) } until ($text -match 'CODICE=\d+' -or (Get-Date) -gt $limit)
    Unregister-ScheduledTask -TaskName 'OfficeManagerProva' -Confirm:$false
    Write-Host $text
    if ($text -match 'CODICE=(\d+)') { return [int]$Matches[1] }
    return -1
}

# --- Dati finti di accesso a Office, per verificare che l'azzeramento tolga questi e solo questi ---
$officeLocal = Join-Path $env:LOCALAPPDATA 'Microsoft\Office'
$officeReg = 'HKCU:\Software\Microsoft\Office\16.0\Common'
$trap = 'C:\OfficeManagerTrappola'
$seed = {
    foreach ($d in @('Licenses\5', '16.0\Licensing')) { $null = New-Item -ItemType Directory "$officeLocal\$d" -Force; Set-Content "$officeLocal\$d\prova.txt" 'x' }
    foreach ($k in @('Licensing', 'Identity\Identities', 'ProvaDaConservare')) { $null = New-Item "$officeReg\$k" -Force }
    $null = & cmdkey.exe /generic:MicrosoftOffice16_Data:prova /user:prova /pass:prova
    $null = & cmdkey.exe /generic:ProvaDaConservare /user:prova /pass:prova
}
$seedGone = { -not (Test-Path "$officeLocal\Licenses") -and -not (Test-Path "$officeLocal\16.0\Licensing") -and -not (Test-Path "$officeReg\Licensing") -and -not (Test-Path "$officeReg\Identity") -and (Test-Path "$officeReg\ProvaDaConservare") }
$credentialsRight = { $list = (& cmdkey.exe /list) -join ' '; $list -notmatch 'MicrosoftOffice16_Data:prova' -and $list -match 'ProvaDaConservare' }
$visioThere = { (Get-InstalledProduct) -match 'O365' -and (Get-InstalledProduct) -match 'Visio' }
$hosts = "$env:SystemRoot\System32\drivers\etc\hosts"
$package = 'C:\Pacchetti\O365BusinessRetail_Current_x64_en-us'

$first = @{ N = 'Installa'; A = @('-Azione', 'Installa', '-ProdottoOffice', 'O365BusinessRetail', '-Lingua', 'en-us'); C = 0 }
$groups = [ordered]@{}
$groups['Modifiche'] = @(
    @{ N = 'Aggiungi Visio'; A = @('-Azione', 'Installa', '-ProdottoOffice', 'VisioProRetail', '-Lingua', 'en-us'); C = 0 }
    @{ N = 'Rimuovi Visio'; A = @('-Azione', 'RimuoviProdotto', '-ProdottoOffice', 'VisioProRetail'); C = 0 }
    @{ N = 'Aggiungi italiano'; A = @('-Azione', 'AggiungiLingua', '-LinguaModifica', 'it-it'); C = 0 }
    @{ N = 'Rimuovi italiano'; A = @('-Azione', 'RimuoviLingua', '-LinguaModifica', 'it-it'); C = 0 }
    @{ N = 'Unica lingua protetta'; A = @('-Azione', 'RimuoviLingua', '-LinguaModifica', 'en-us'); C = 12 }
    @{ N = 'Togli Access'; A = @('-Azione', 'ModificaApp', '-AppEscluse', 'OneDrive,Lync,Access'); C = 0 }
    @{ N = 'Rimetti Access'; A = @('-Azione', 'ModificaApp', '-AppEscluse', 'OneDrive,Lync'); C = 0 }
)
$groups['Aggiornamenti'] = @(
    @{ N = 'Sospendi'; A = @('-Azione', 'SospendiAggiornamenti'); C = 0 }
    @{ N = 'Sospendi di nuovo'; A = @('-Azione', 'SospendiAggiornamenti'); C = 0 }
    @{ N = 'Riprendi'; A = @('-Azione', 'RiprendiAggiornamenti'); C = 0 }
    @{ N = 'Aggiorna'; A = @('-Azione', 'Aggiorna'); C = 0 }
    @{ N = 'Cambia canale'; A = @('-Azione', 'CambiaCanale', '-CanaleAggiornamento', 'MonthlyEnterprise'); C = 0 }
    @{ N = 'Blocca alla versione attuale'; A = @('-Azione', 'CambiaVersione', '-VersioneOffice', 'ATTUALE'); C = 0 }
    # La .20206 e' uscita solo sul canale Current: su MonthlyEnterprise deve essere rifiutata
    @{ N = 'Versione di altro canale'; A = @('-Azione', 'CambiaVersione', '-VersioneOffice', '16.0.20625.20206'); C = 3 }
    @{ N = 'Torna alla precedente'; A = @('-Azione', 'CambiaVersione', '-VersioneOffice', '16.0.20625.20232'); C = 0 }
    @{ N = 'Togli il blocco'; A = @('-Azione', 'RiprendiAggiornamenti'); C = 0 }
)
$groups['Riparazioni'] = @(
    @{ N = 'Chiave non valida'; A = @('-Azione', 'AttivaChiave', '-ChiaveProdotto', 'AAAAA-BBBBB-CCCCC-DDDDD-EEEEE'); C = 18 }
    @{ N = 'Diagnostica'; A = @('-Azione', 'Diagnostica'); C = 0 }
    @{ N = 'Riparazione rapida'; A = @('-Azione', 'Ripara'); C = 0 }
    @{ N = 'Riparazione completa'; A = @('-Azione', 'Ripara', '-TipoRiparazione', 'Completa'); C = 0 }
    @{ N = 'Pulizia profonda'; A = @('-Azione', 'PulisciResidui', '-VersionePulizia', 'Tutte'); C = @(0, 3010) }
)
$groups['Pulizia'] = @(
    @{ N = 'Aggiungi Visio 2021'; A = @('-Azione', 'Installa', '-ProdottoOffice', 'VisioPro2021Volume', '-CanaleAggiornamento', 'Current', '-Lingua', 'en-us'); C = 0; V = { & $visioThere } }
    @{ N = 'Azzera attivazione'; P = $seed; A = @('-Azione', 'AzzeraAttivazione'); C = 0; V = { (& $seedGone) -and (& $credentialsRight) -and (& $visioThere) } }
    @{ N = 'Azzera come SYSTEM'; Sistema = $true; P = $seed; A = @('-Azione', 'AzzeraAttivazione'); C = 0; V = { (& $seedGone) -and (& $visioThere) } }
    # Un utente potrebbe sostituire la cartella con un collegamento per far cancellare altro: va rifiutato
    @{ N = 'Collegamento trappola'; A = @('-Azione', 'AzzeraAttivazione'); C = 6
        P = { $null = New-Item -ItemType Directory $trap -Force; Set-Content "$trap\importante.txt" 'x'; $null = New-Item -ItemType Junction -Path "$officeLocal\Licenses" -Target $trap }
        V = { $safe = Test-Path "$trap\importante.txt"; [IO.Directory]::Delete("$officeLocal\Licenses"); $safe } }
    @{ N = 'Pulisci 2019 (assente)'; A = @('-Azione', 'PulisciResidui', '-VersionePulizia', '2019'); C = 0; V = { & $visioThere } }
    @{ N = 'Pulisci solo 2021'; A = @('-Azione', 'PulisciResidui', '-VersionePulizia', '2021'); C = @(0, 3010); V = { (Get-InstalledProduct) -match 'O365' -and (Get-InstalledProduct) -notmatch 'Visio' } }
    @{ N = 'Pulisci tutto'; P = $seed; A = @('-Azione', 'PulisciResidui', '-VersionePulizia', 'Tutte'); C = @(0, 3010); V = { -not (Get-InstalledProduct) -and (Get-KeyName).Count -eq 0 -and (& $seedGone) } }
    # Una versione installata da sola. Senza una chiave vera la rimozione delle chiavi per versione qui non si puo' provare
    @{ N = 'Installa LTSC 2024'; A = @('-Azione', 'Installa', '-ProdottoOffice', 'ProPlus2024Volume', '-Lingua', 'en-us'); C = 0; V = { (Get-InstalledProduct) -match 'ProPlus2024Volume' } }
    @{ N = 'Pulisci solo 2024'; A = @('-Azione', 'PulisciResidui', '-VersionePulizia', '2024'); C = @(0, 3010); V = { -not (Get-InstalledProduct) -and (Get-KeyName).Count -eq 0 } }
)
$groups['Offline'] = @(
    @{ N = 'Prepara pacchetto'; A = @('-Azione', 'PreparaOffline', '-ProdottoOffice', 'O365BusinessRetail', '-Lingua', 'en-us', '-CartellaOffline', 'C:/Pacchetti'); C = 0; V = { -not (Get-InstalledProduct) -and (Test-Path "$package\download.ok") -and (Test-Path 'C:\Pacchetti\setup.exe') } }
    # I server Microsoft vengono resi irraggiungibili: se qualcosa venisse scaricato, la prova fallirebbe
    @{ N = 'Installa senza rete (SYSTEM)'; Sistema = $true; A = @('-Azione', 'Installa', '-ProdottoOffice', 'O365BusinessRetail', '-Lingua', 'en-us', '-CartellaOffline', 'C:/Pacchetti'); C = 0
        P = { Add-Content $hosts "`r`n127.0.0.1 officecdn.microsoft.com`r`n127.0.0.1 officecdn.microsoft.com.edgesuite.net`r`n127.0.0.1 download.microsoft.com`r`n127.0.0.1 www.microsoft.com"; & ipconfig.exe /flushdns | Out-Null }
        V = { (Get-InstalledProduct) -match 'O365BusinessRetail' -and (Test-Path "$package\download.ok") } }
    @{ N = 'Disinstalla senza rete'; A = @('-Azione', 'Disinstalla', '-CartellaOffline', 'C:/Pacchetti'); C = @(0, 3010) }
)
$groups['Migrazione'] = @(
    @{ N = 'Migra'; A = @('-Azione', 'Migra', '-ProdottoOffice', 'HomeBusiness2024Retail', '-Lingua', 'en-us'); C = @(0, 3010) }
    @{ N = 'Audit finale'; A = @('-Azione', 'Audit'); C = 0 }
    @{ N = 'Disinstalla'; A = @('-Azione', 'Disinstalla'); C = @(0, 3010) }
)
$steps = @(if ($Gruppo -ne 'Offline') { $first })
foreach ($g in $groups.Keys) { if ($Gruppo -eq $g -or ($Gruppo -eq 'Tutto' -and $g -ne 'Offline')) { $steps += $groups[$g] } }
foreach ($s in $steps) {
    Write-Output "::group::$($s.N)"
    $t = Get-Date
    $installedVersion = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction SilentlyContinue).VersionToReport
    $stepArgs = @($s.A | ForEach-Object { if ($_ -eq 'ATTUALE') { $installedVersion } else { $_ } })
    if ($s.ContainsKey('P')) { & $s.P }
    if ($s.ContainsKey('Sistema')) { $code = Invoke-AsSystem $stepArgs }
    else {
        & powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $engine @stepArgs 2>&1 | ForEach-Object { "$_" }
        $code = $LASTEXITCODE
    }
    if ($s.C -contains $code -and $s.ContainsKey('V') -and -not (& $s.V)) { $code = "$code, ma effetto diverso" }
    # Un codice buono non basta: dopo una rimozione totale Office non deve piu' essere registrato
    if ($s.N -in @('Pulizia profonda', 'Disinstalla') -and $s.C -contains $code) {
        if ((Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction SilentlyContinue).ProductReleaseIds) { $code = 'Office presente' }
    }
    Show-ClickToRun
    Write-Output '::endgroup::'
    $results += [pscustomobject]@{ Prova = $s.N; Codice = $code; Atteso = ($s.C -join '/'); Esito = $(if ($s.C -contains $code) { 'ok' } else { 'FALLITA' }); Minuti = [math]::Round(((Get-Date) - $t).TotalMinutes, 1) }
}
$results | Format-Table -AutoSize | Out-String
if (@($results | Where-Object { $_.Esito -ne 'ok' }).Count -gt 0) { exit 1 }
exit 0
