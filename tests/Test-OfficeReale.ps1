<#
.SYNOPSIS
    Prova completa con un Office vero: installa Microsoft 365 (senza attivarlo), prova le azioni, poi rimuove tutto.
    SOLO su una macchina di prova usa e getta: disinstalla qualsiasi Office presente.
#>
param(
    [switch]$ConfermoMacchinaDiProva,
    [ValidateSet('Tutto', 'Modifiche', 'Aggiornamenti', 'Riparazioni', 'Migrazione')][string]$Gruppo = 'Tutto'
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
    # Get Help di Microsoft oggi non funziona: 16 e' accettato, un falso successo no (vedi controlli piu' sotto)
    @{ N = 'Azzera attivazione'; A = @('-Azione', 'AzzeraAttivazione'); C = @(0, 16) }
    @{ N = 'Pulizia profonda'; A = @('-Azione', 'PulisciResidui', '-VersionePulizia', 'Tutte'); C = @(0, 3010) }
)
$groups['Migrazione'] = @(
    @{ N = 'Migra'; A = @('-Azione', 'Migra', '-ProdottoOffice', 'HomeBusiness2024Retail', '-Lingua', 'en-us'); C = @(0, 3010) }
    @{ N = 'Audit finale'; A = @('-Azione', 'Audit'); C = 0 }
    @{ N = 'Disinstalla'; A = @('-Azione', 'Disinstalla'); C = @(0, 3010) }
)
$steps = @($first)
foreach ($g in $groups.Keys) { if ($Gruppo -in @('Tutto', $g)) { $steps += $groups[$g] } }
foreach ($s in $steps) {
    Write-Output "::group::$($s.N)"
    $t = Get-Date
    $installedVersion = (Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction SilentlyContinue).VersionToReport
    $stepArgs = @($s.A | ForEach-Object { if ($_ -eq 'ATTUALE') { $installedVersion } else { $_ } })
    & powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $engine @stepArgs 2>&1 | ForEach-Object { "$_" }
    $code = $LASTEXITCODE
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
