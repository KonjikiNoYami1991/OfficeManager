<#
.SYNOPSIS
    Prove del motore Office-Manager.ps1 su un PC Windows SENZA Office: sintassi, codici di uscita, simulazioni.
    Non modifica nulla. Va eseguito come amministratore con Windows PowerShell 5.1.
#>
$ErrorActionPreference = 'Stop'
$engine = Join-Path (Split-Path $PSScriptRoot) 'Office-Manager.ps1'
$script:failed = 0
$env:linguaMessaggi = 'Italiano'   # i testi attesi qui sotto non devono dipendere dalla lingua di Windows

function Assert-That {
    param([bool]$Condition, [string]$Name)
    if ($Condition) { Write-Output "[ok]     $Name" } else { Write-Output "[FALLITO] $Name"; $script:failed++ }
}

function Invoke-Engine {
    param([hashtable]$Settings, [hashtable]$Environment = @{})
    $list = @('-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', $engine)
    foreach ($k in $Settings.Keys) { if ($Settings[$k] -is [bool]) { $list += "-$k" } else { $list += "-$k"; $list += $Settings[$k] } }
    foreach ($k in $Environment.Keys) { [Environment]::SetEnvironmentVariable($k, $Environment[$k]) }
    $ErrorActionPreference = 'Continue'
    $out = & powershell.exe @list 2>&1 | Out-String
    $code = $LASTEXITCODE
    foreach ($k in $Environment.Keys) { [Environment]::SetEnvironmentVariable($k, $(if ($k -eq 'linguaMessaggi') { 'Italiano' } else { $null })) }
    return [pscustomobject]@{ Codice = $code; Testo = $out }
}

# --- Sintassi di tutti gli script ---
foreach ($f in Get-ChildItem (Split-Path $PSScriptRoot) -Recurse -Filter '*.ps1') {
    $tokens = $null; $errors = $null
    $null = [System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$tokens, [ref]$errors)
    Assert-That ($errors.Count -eq 0) "Sintassi: $($f.Name)"
    foreach ($e in $errors) { Write-Output "    riga $($e.Extent.StartLineNumber): $($e.Message)" }
}

# --- Azioni e codici attesi (nessun Office presente) ---
$cases = @(
    @{ N = 'Audit';                              S = @{ Azione = 'Audit' };                 C = 0 }
    @{ N = 'Diagnostica';                        S = @{ Azione = 'Diagnostica' };           C = 0 }
    @{ N = 'Azione inesistente via ambiente';    S = @{};  E = @{ azione = 'Pippo' };       C = 3 }
    @{ N = 'Installa Microsoft 365 simulato';    S = @{ Azione = 'Installa'; ProdottoOffice = 'O365BusinessRetail'; Simulazione = $true }; C = 0 }
    @{ N = 'Installa Volume 2024 simulato';      S = @{ Azione = 'Installa'; ProdottoOffice = 'ProPlus2024Volume'; Simulazione = $true };  C = 0; T = 'PerpetualVL2024' }
    @{ N = 'Migra simulato';                     S = @{ Azione = 'Migra'; ProdottoOffice = 'HomeBusiness2024Retail'; Simulazione = $true }; C = 0 }
    @{ N = 'Installa con Rileva senza licenze';  S = @{ Azione = 'Installa' };              C = 3 }
    @{ N = 'Disinstalla senza Office';           S = @{ Azione = 'Disinstalla' };           C = 0 }
    @{ N = 'RimuoviChiave senza Office';         S = @{ Azione = 'RimuoviChiave'; UltimeCinqueCifre = 'ABCDE' }; C = 0 }
    @{ N = 'Ripara senza Office';                S = @{ Azione = 'Ripara' };                C = 15 }
    @{ N = 'Tipo riparazione errato';            S = @{ Azione = 'Ripara'; TipoRiparazione = 'Magica' }; C = 3 }
    @{ N = 'AttivaChiave senza chiave';          S = @{ Azione = 'AttivaChiave' };          C = 3 }
    @{ N = 'AttivaChiave senza Office';          S = @{ Azione = 'AttivaChiave'; ChiaveProdotto = 'AAAAA-BBBBB-CCCCC-DDDDD-EEEEE' }; C = 15 }
    @{ N = 'AzzeraAttivazione senza Office';     S = @{ Azione = 'AzzeraAttivazione' };     C = 15 }
    @{ N = 'Aggiorna senza Office';              S = @{ Azione = 'Aggiorna' };              C = 15 }
    @{ N = 'CambiaCanale senza canale';          S = @{ Azione = 'CambiaCanale' };          C = 3 }
    @{ N = 'CambiaVersione formato errato';      S = @{ Azione = 'CambiaVersione'; VersioneOffice = '2024' }; C = 3 }
    @{ N = 'SospendiAggiornamenti senza Office'; S = @{ Azione = 'SospendiAggiornamenti' }; C = 15 }
    @{ N = 'RiprendiAggiornamenti senza Office'; S = @{ Azione = 'RiprendiAggiornamenti' }; C = 15 }
    @{ N = 'AggiungiLingua senza lingua';        S = @{ Azione = 'AggiungiLingua' };        C = 3 }
    @{ N = 'RimuoviLingua senza Office';         S = @{ Azione = 'RimuoviLingua'; LinguaModifica = 'en-us' }; C = 15 }
    @{ N = 'ModificaApp senza Office';           S = @{ Azione = 'ModificaApp' };           C = 15 }
    @{ N = 'RimuoviProdotto senza prodotto';     S = @{ Azione = 'RimuoviProdotto' };       C = 3 }
    @{ N = 'PulisciResidui senza versione';      S = @{ Azione = 'PulisciResidui' };        C = 3 }
    @{ N = 'PulisciResidui simulato';            S = @{ Azione = 'PulisciResidui'; VersionePulizia = 'Tutte'; Simulazione = $true }; C = 0 }
    @{ N = 'PulisciResidui versione assente';    S = @{ Azione = 'PulisciResidui'; VersionePulizia = '2019' }; C = 0; T = 'niente da pulire' }
    @{ N = 'PulisciResidui versione inventata';  S = @{ Azione = 'PulisciResidui'; VersionePulizia = '1997' }; C = 3 }
    @{ N = 'PreparaOffline senza cartella';      S = @{ Azione = 'PreparaOffline'; ProdottoOffice = 'O365BusinessRetail' }; C = 3 }
    @{ N = 'PreparaOffline cartella relativa';   S = @{ Azione = 'PreparaOffline'; ProdottoOffice = 'O365BusinessRetail'; CartellaOffline = 'Office' }; C = 3 }
    @{ N = 'PreparaOffline simulato';            S = @{}; E = @{ azione = 'PreparaOffline'; prodottoOffice = 'O365BusinessRetail'; cartellaOffline = 'C:/Pacchetti'; simulazione = 'true' }; C = 0; T = 'C:\Pacchetti\O365BusinessRetail_Current_x64_it-it' }
    @{ N = 'Installa da pacchetto mancante';     S = @{ Azione = 'Installa'; ProdottoOffice = 'O365BusinessRetail'; CartellaOffline = 'C:/Pacchetti' }; C = 3; T = 'Pacchetti pronti: nessuno' }
    @{ N = 'Variabili NinjaOne';                 S = @{};  E = @{ azione = 'Installa'; prodottoOffice = 'HomeBusiness2024Retail'; appEscluse = 'Nessuna'; simulazione = 'true' }; C = 0; T = 'HomeBusiness2024Retail' }
    # --- In inglese: nomi, valori e messaggi ---
    @{ N = 'Audit in inglese';                   S = @{ Action = 'Audit'; MessageLanguage = 'English' }; C = 0; T = 'Operation completed successfully.' }
    @{ N = 'Diagnostica in inglese';             S = @{ Action = 'Diagnose'; MessageLanguage = 'en' }; C = 0; T = 'Diagnostics finished' }
    @{ N = 'Installa in inglese';                S = @{ Action = 'Install'; Product = 'O365BusinessRetail'; ExcludedApps = 'None'; DryRun = $true; MessageLanguage = 'English' }; C = 0; T = '[DRY RUN]' }
    @{ N = 'Sostituisci in inglese';             S = @{ Action = 'Migrate'; Product = 'HomeBusiness2024Retail'; LastFive = 'ALL'; DryRun = $true; MessageLanguage = 'English' }; C = 0; T = 'step 4/4' }
    @{ N = 'Rileva in inglese';                  S = @{ Action = 'Install'; Product = 'Detect'; Architecture = 'Detect'; MessageLanguage = 'English' }; C = 3; T = 'prodottoOffice = Detect' }
    @{ N = 'Ripara in inglese';                  S = @{ Action = 'Repair'; RepairType = 'Full'; MessageLanguage = 'English' }; C = 15; T = "action 'Repair' does not apply" }
    @{ N = 'Pulizia in inglese';                 S = @{ Action = 'DeepClean'; CleanVersion = 'All'; DryRun = $true; MessageLanguage = 'English' }; C = 0; T = 'DEEP CLEANUP' }
    @{ N = 'Offline in inglese';                 S = @{}; E = @{ azione = 'PrepareOffline'; prodottoOffice = 'O365BusinessRetail'; cartellaOffline = 'C:/Pacchetti'; simulazione = 'true'; linguaMessaggi = 'English' }; C = 0; T = 'Would download the package' }
    @{ N = 'Errore in inglese';                  S = @{}; E = @{ azione = 'Pippo'; linguaMessaggi = 'English' }; C = 3; T = '[ERROR ] Invalid action' }
    @{ N = 'Lingua dei messaggi errata';         S = @{ Azione = 'Audit'; LinguaMessaggi = 'Klingon' }; C = 3 }
)
foreach ($c in $cases) {
    $environment = if ($c.ContainsKey('E')) { $c.E } else { @{} }
    $r = Invoke-Engine -Settings $c.S -Environment $environment
    $ok = ($r.Codice -eq $c.C) -and (-not $c.ContainsKey('T') -or $r.Testo.Contains($c.T)) -and ($r.Testo -notmatch 'Errore non gestito|Unhandled error')
    # Con i messaggi in inglese non deve restare nulla in italiano
    if ($r.Testo -match 'START Office-Manager') { $ok = $ok -and $r.Testo -notmatch '(?i)\b(non|della|delle|nessun\w*|chiave|codice|installato|presenti|sospeso|impossibile)\b' }
    Assert-That $ok "$($c.N) (codice $($r.Codice), atteso $($c.C))"
    if (-not $ok) { Write-Output $r.Testo }
}

# --- La chiave completa non deve mai finire nell'output ---
$r = Invoke-Engine -Settings @{ Azione = 'Installa'; ProdottoOffice = 'ProPlus2024Volume'; ChiaveProdotto = 'AAAAA-BBBBB-CCCCC-DDDDD-EEEEE'; Simulazione = $true }
Assert-That ($r.Testo -notmatch 'AAAAA-BBBBB' -and $r.Testo -match 'XXXXX-EEEEE') 'Chiave mascherata nei log'

# --- Stato per l'interfaccia grafica e permessi della cartella dati ---
$base = Join-Path $env:ProgramData 'OfficeManager'
$null = Invoke-Engine -Settings @{ Action = 'Diagnose'; MessageLanguage = 'English' }
$state = Get-Content (Join-Path $base 'stato.json') -Raw -Encoding UTF8 | ConvertFrom-Json
Assert-That ([bool]$state.Hardware.Hostname) 'stato.json leggibile'
Assert-That (@($state.Diagnosi | Where-Object { $_.Esito -notin @('OK', 'ATTENZIONE', 'ERRORE') }).Count -eq 0 -and @($state.Diagnosi | Where-Object { $_.Controllo -eq 'Disk space' }).Count -eq 1) 'Diagnosi in inglese, valori interni invariati'
$usersWrite = @((Get-Acl $base).Access | Where-Object {
        $_.IdentityReference.Translate([System.Security.Principal.SecurityIdentifier]).Value -eq 'S-1-5-32-545' -and
        ($_.FileSystemRights -band [System.Security.AccessControl.FileSystemRights]::WriteData) })
Assert-That ($usersWrite.Count -eq 0) 'Cartella dati non scrivibile dagli utenti'

# --- Come NinjaOne: utente SYSTEM, PowerShell a 32 bit, valori nelle variabili d'ambiente ---
$dir = Join-Path $env:SystemRoot 'Temp\OfficeManagerProva'
$null = New-Item -ItemType Directory -Path $dir -Force
$out = Join-Path $dir 'uscita.txt'
Copy-Item -LiteralPath $engine -Destination $dir -Force
@('@echo off', 'set azione=Audit', 'set architettura=Rileva',
    "`"%SystemRoot%\SysWOW64\WindowsPowerShell\v1.0\powershell.exe`" -NoProfile -NonInteractive -ExecutionPolicy Bypass -File `"$dir\Office-Manager.ps1`" > `"$out`" 2>&1",
    ">> `"$out`" echo CODICE=%ERRORLEVEL%") | Set-Content -LiteralPath (Join-Path $dir 'avvia.cmd') -Encoding ASCII
$null = Register-ScheduledTask -TaskName 'OfficeManagerProva' -User 'SYSTEM' -RunLevel Highest -Force -Action (New-ScheduledTaskAction -Execute "$env:SystemRoot\System32\cmd.exe" -Argument "/c `"$dir\avvia.cmd`"")
Start-ScheduledTask -TaskName 'OfficeManagerProva'
$limit = (Get-Date).AddMinutes(3)
do { Start-Sleep -Seconds 2; $text = [string](Get-Content -LiteralPath $out -Raw -ErrorAction SilentlyContinue) } until ($text -match 'CODICE=' -or (Get-Date) -gt $limit)
Unregister-ScheduledTask -TaskName 'OfficeManagerProva' -Confirm:$false
$systemName = (New-Object System.Security.Principal.SecurityIdentifier('S-1-5-18')).Translate([System.Security.Principal.NTAccount]).Value
$ok = ($text -match 'CODICE=0' -and $text.Contains("Utente: $systemName") -and $text -match '64 bit: True')
Assert-That $ok 'Come SYSTEM da PowerShell a 32 bit, con variabili d''ambiente'
if (-not $ok) { Write-Output $text }
Remove-Item -LiteralPath $dir -Recurse -Force

if ($script:failed -gt 0) { Write-Output "$($script:failed) prove fallite."; exit 1 }
Write-Output 'Tutte le prove superate.'
exit 0
