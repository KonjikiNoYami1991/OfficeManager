#Requires -Version 5.1
<#
.SYNOPSIS
    Office Manager per NinjaOne RMM: audit, rimozione chiave, disinstallazione,
    installazione e migrazione di Microsoft Office Click-to-Run.

.DESCRIPTION
    Script unico, pilotato dalle "Script Variables" di NinjaOne (variabili d'ambiente)
    oppure dai parametri da riga di comando. Azioni disponibili:

      Audit          Identikit hardware del PC + prodotti Office installati (Click-to-Run e MSI)
                     + licenze Office con ultimi 5 caratteri della chiave e stato di attivazione.
      RimuoviChiave  Rimuove dal PC la chiave Office indicata (ultimi 5 caratteri) oppure TUTTE.
      Disinstalla    Disinstalla tutti i prodotti Office Click-to-Run tramite Office Deployment Tool.
      Installa       Installa un prodotto Office Click-to-Run (2019/2021/2024 Retail o Volume, Microsoft 365).
      Migra          Sostituisce Office in sicurezza: controlli, download completo del nuovo Office in locale,
                     poi disinstallazione, installazione dalla copia locale e rimozione della vecchia chiave.

    Caratteristiche principali:
      - Compatibile con Windows PowerShell 5.1 come SYSTEM (contesto NinjaOne), nessuna interazione.
      - Rilancio automatico a 64 bit se avviato da PowerShell a 32 bit.
      - Licenze lette via CIM (SoftwareLicensingProduct): non dipende da VBScript/ospp.vbs,
        che resta solo come ripiego.
      - Office Deployment Tool scaricato da piu' fonti, con verifica della firma digitale Microsoft
        e cache locale.
      - Idempotente: rieseguirlo non fa danni (es. prodotto gia' installato = nessuna azione).
      - Modalita' simulazione: mostra cosa farebbe senza toccare nulla.
      - Log su file in C:\ProgramData\OfficeManager\Logs (ultimi 30 conservati).
      - Scrittura opzionale del riepilogo in un Custom Field NinjaOne.

    PRECEDENZA DEI VALORI: parametro da riga di comando > variabile NinjaOne ($env:) > predefinito.

    VARIABILI NINJAONE (nome variabile d'ambiente -> significato):
      azione               Dropdown: Audit, RimuoviChiave, Disinstalla, Installa, Migra   (obbligatoria)
      ultimeCinqueCifre    Ultimi 5 caratteri della chiave da rimuovere, oppure TUTTE
      prodottoOffice       Product ID ODT (es. HomeBusiness2019Retail, ProPlus2021Volume) oppure Rileva.
                           Predefinito: Rileva = stesso prodotto della licenza presente sul PC
      canaleAggiornamento  Canale ODT. Vuoto = automatico (Retail/M365 -> Current, Volume -> PerpetualVLxxxx)
      lingua               Lingua (es. it-it, en-us, MatchOS). Predefinito: it-it
      architettura         Rileva, 64 oppure 32. Predefinito: Rileva = quella di Office gia' installato, altrimenti 64
      appEscluse           App da escludere separate da virgola. Predefinito: OneDrive,Lync
      chiaveProdotto       Product key opzionale (XXXXX-XXXXX-XXXXX-XXXXX-XXXXX). Mai scritta nei log
      chiudiAppOffice      Checkbox: chiude forzatamente le app Office aperte (rischio perdita dati)
      rimuoviMsi           Checkbox: in installazione rimuove le vecchie versioni MSI di Office
      campoPersonalizzato  Nome di un Custom Field NinjaOne (testo) dove scrivere il riepilogo licenze
      urlOdt               URL alternativo dell'Office Deployment Tool (solo download.microsoft.com
                           o officecdn.microsoft.com)
      simulazione          Checkbox: mostra le operazioni senza eseguirle

.PARAMETER Azione
    Audit, RimuoviChiave, Disinstalla, Installa, Migra.

.EXAMPLE
    .\Office-Manager.ps1 -Azione Audit

.EXAMPLE
    .\Office-Manager.ps1 -Azione RimuoviChiave -UltimeCinqueCifre 7KXYZ -Simulazione

.EXAMPLE
    .\Office-Manager.ps1 -Azione Migra -UltimeCinqueCifre TUTTE -ProdottoOffice HomeBusiness2024Retail -ChiudiAppOffice

.NOTES
    Nome:      Office-Manager.ps1
    Versione:  2.3.1
    Data:      2026-11-30
    Requisiti: Windows 10/11 o Windows Server 2016+, Windows PowerShell 5.1, privilegi amministrativi/SYSTEM,
               accesso Internet verso download.microsoft.com / officecdn.microsoft.com (per Installa/Disinstalla).

    CODICI DI USCITA
       0    Completato
       1    Errore non gestito
       2    Privilegi amministrativi mancanti
       3    Parametri non validi
       4    Impossibile ottenere un Office Deployment Tool valido e firmato
       5    Office Deployment Tool terminato con errore
       6    Verifica post-operazione fallita
       7    Un'altra esecuzione dello script e' gia' in corso
       8    App Office aperte e chiusura forzata non autorizzata
       9    Spazio su disco insufficiente
      10    Chiave indicata non trovata (ma altre chiavi Office sono presenti)
      11    Rimozione della chiave fallita
      12    Operazione bloccata per proteggere le licenze (prodotti/versioni/architettura incompatibili)
      13    PC alimentato a batteria
      14    Aggiornamento o riparazione di Office gia' in corso
      3010  Completato, riavvio necessario per finalizzare

    CHANGELOG
      2.3.1 - 2026-11-30
        Corretto:   architettura con predefinito 64 in un dropdown NinjaOne risultava sempre "esplicita"
                    (NinjaOne passa sempre il predefinito) e bloccava Installa su PC con Office a 32 bit.
                    Nuovo valore e predefinito Rileva: usa l'architettura di Office gia' installato, altrimenti 64.
      2.3.0 - 2026-11-30
        Modificato: prodottoOffice predefinito = Rileva (stesso prodotto della licenza presente): un valore dimenticato
                    non installa piu' un Office per cui non si ha licenza. Pensato per chi conserva licenze 2019/2021.
        Corretto:   Migra verso lo stesso prodotto (es. cambio architettura) con TUTTE avrebbe rimosso la chiave del
                    prodotto appena reinstallato: ora le chiavi che appartengono al prodotto di destinazione non
                    vengono mai rimosse. Migra con stesso prodotto e architettura diversa esplicita non e' piu' saltato.
        Aggiunto:   sinonimi azione Recupera (= Audit) e Disattiva (= RimuoviChiave), come i vecchi script.
                    Product ID ricavato dal nome della licenza (es. ProPlus2021Volume) mostrato in Audit e nel
                    Custom Field; avviso di incoerenza tra prodotto installato e licenza (Retail/Volume).
      2.2.0 - 2026-11-30
        Aggiunto:   protezione licenze. Migra si blocca (12) se ci sono piu' prodotti con licenza (es. Visio/Project);
                    Installa si blocca (12) se il nuovo prodotto e' di versione diversa o mescola Retail e Volume
                    con quelli installati (eccezione: Visio/Project Volume su Microsoft 365); niente piu' MigrateArch
                    automatico: senza architettura esplicita si adotta quella installata, se esplicita e diversa ci si ferma.
                    Istantanea JSON di prodotti e licenze in C:\ProgramData\OfficeManager\Licenze prima di ogni modifica.
                    Tipo di licenza (Retail, Volume MAK/KMS, Abbonamento, OEM) in Audit e avvisi mirati prima della
                    rimozione (es. MAK = consumo di un'altra attivazione). Rapporto sulla licenza dopo l'installazione.
                    Blocco se il PC e' a batteria (13) e attesa/blocco se un aggiornamento di Office e' in corso (14).
                    Disinstalla avvisa se rimuove anche Visio/Project.
      2.1.0 - 2026-11-30
        Modificato: Migra non lascia piu' il PC senza Office per problemi prevedibili. Nuovo ordine:
                    controlli in sola lettura (chiave presente, spazio >= 10 GB, app chiuse) -> ODT firmato
                    -> download completo del nuovo Office in C:\ProgramData\OfficeManager\Source
                    -> solo allora disinstallazione e installazione dalla copia locale; la vecchia chiave
                    viene rimossa per ultima, a installazione riuscita (le chiavi da togliere sono fissate nei
                    controlli iniziali, quindi TUTTE non tocca mai la chiave del nuovo Office).
                    Se il download fallisce, l'Office esistente non viene toccato. Dopo un 3010 basta rilanciare Migra.
        Aggiunto:   Installa riusa automaticamente la copia locale lasciata da un Migra interrotto da riavvio (3010);
                    la copia locale viene eliminata dopo l'installazione riuscita, conservata in caso di errore
                    e ripulita dopo 7 giorni; in simulazione Migra verifica anche che ODT sia scaricabile;
                    Migra gia' completato (prodotto di destinazione unico installato) = nessuna azione.
      2.0.1 - 2026-11-30
        Aggiunto:   riga di log con tutte le impostazioni lette (product key mascherata), per verificare
                    le variabili di script NinjaOne.
      2.0.0 - 2026-11-30
        Modificato: i 4 script separati (Recupera licenza, Disattiva licenza, Disinstalla, Installa)
                    sono stati fusi in un unico script pilotato da variabili NinjaOne.
        Aggiunto:   supporto generico a Office 2019/2021/2024 Retail e Volume, Microsoft 365;
                    canale di aggiornamento automatico in base al prodotto; product key opzionale;
                    azione Migra; modalita' simulazione; Custom Field NinjaOne; log su file;
                    mutex anti-esecuzione-concorrente; rilancio a 64 bit; rilevamento riavvio in sospeso;
                    verifica firma Authenticode dell'ODT e cache locale; controllo spazio disco;
                    controllo app Office aperte (FORCEAPPSHUTDOWN opzionale); rilevamento Office MSI.
        Corretto:   timestamp dei log (mancava il "$" in Get-Date, l'orario non veniva mai stampato);
                    parametro obbligatorio che bloccava l'esecuzione non interattiva in NinjaOne;
                    exit code di setup.exe ignorato; verifica di rimozione chiave che cercava i 5 caratteri
                    in tutto l'output invece che nel campo chiave; $hardwareAudit non definito in caso di errore;
                    PrimaryOwnerName presentato come "utente"; mancato -UseBasicParsing nei download;
                    TLS 1.2 non forzato su sistemi datati; barra di avanzamento che rallentava i download;
                    log ODT cancellati anche in caso di errore; percorsi solo 64 bit nel controllo finale.
        Rimosso:    dipendenza obbligatoria da ospp.vbs/VBScript (ora solo ripiego).
      1.x - versioni precedenti in 4 script separati.
#>

[CmdletBinding()]
param(
    [ValidateSet('Audit', 'RimuoviChiave', 'Disinstalla', 'Installa', 'Migra', 'Recupera', 'Disattiva')]
    [string]$Azione,
    [string]$UltimeCinqueCifre,
    [string]$ProdottoOffice,
    [string]$CanaleAggiornamento,
    [string]$Lingua,
    [string]$Architettura,
    [string]$AppEscluse,
    [string]$ChiaveProdotto,
    [string]$CampoPersonalizzato,
    [string]$UrlOdt,
    [switch]$ChiudiAppOffice,
    [switch]$RimuoviMsi,
    [switch]$Simulazione
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'   # la barra di avanzamento rallenta enormemente Invoke-WebRequest in PS 5.1

$ScriptName    = 'Office-Manager'
$ScriptVersion = '2.3.1'
$ScriptDate    = '2026-11-30'

# ==========================================================================================
# 0. RILANCIO A 64 BIT (NinjaOne/GPO possono avviare PowerShell a 32 bit)
# ==========================================================================================
if ([Environment]::Is64BitOperatingSystem -and -not [Environment]::Is64BitProcess -and $PSCommandPath) {
    $ps64 = Join-Path $env:WINDIR 'sysnative\WindowsPowerShell\v1.0\powershell.exe'
    if (Test-Path -LiteralPath $ps64) {
        Write-Host "PowerShell a 32 bit rilevato: rilancio a 64 bit..."
        $relaunch = @('-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', $PSCommandPath)
        foreach ($kv in $PSBoundParameters.GetEnumerator()) {
            if ($kv.Value -is [System.Management.Automation.SwitchParameter]) {
                if ($kv.Value.IsPresent) { $relaunch += "-$($kv.Key)" }
            }
            else {
                $relaunch += "-$($kv.Key)"
                $relaunch += [string]$kv.Value
            }
        }
        # Le variabili NinjaOne ($env:) vengono ereditate dal processo figlio.
        & $ps64 @relaunch
        exit $LASTEXITCODE
    }
}

# ==========================================================================================
# 1. COSTANTI, LOG E UTILITA'
# ==========================================================================================
$BaseDir   = Join-Path $env:ProgramData 'OfficeManager'
$LogDir    = Join-Path $BaseDir 'Logs'
$CacheDir  = Join-Path $BaseDir 'ODT'
$SourceRoot = Join-Path $BaseDir 'Source'   # copie locali di Office scaricate prima di Migra/Installa
$RunStamp  = Get-Date -Format 'yyyyMMdd_HHmmss'
$WorkDir   = Join-Path $BaseDir "Work\$RunStamp"
$LogFile   = Join-Path $LogDir "$ScriptName`_$RunStamp.log"

$OfficeAppId     = '0ff1ce15-a989-479d-af46-f275c6370663'   # ApplicationID licenze Office 2013 e successivi
$C2RConfigKey    = 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration'
$OdtPageUrl      = 'https://www.microsoft.com/en-us/download/details.aspx?id=49117'
$OdtCdnSetupUrl  = 'https://officecdn.microsoft.com/pr/wsus/setup.exe'
$OdtLegacyUrl    = 'https://download.microsoft.com/download/6c1eeb25-cf8b-41d9-8d0d-cc1dbc032140/officedeploymenttool_19628-20192.exe'
$ValidExcludeIds = @('Access', 'Bing', 'Excel', 'Groove', 'Lync', 'OneDrive', 'OneNote', 'Outlook',
                     'OutlookForWindows', 'PowerPoint', 'Publisher', 'Teams', 'Word')
$OfficeProcesses = @('WINWORD', 'EXCEL', 'POWERPNT', 'OUTLOOK', 'MSACCESS', 'MSPUB', 'ONENOTE', 'VISIO', 'WINPROJ', 'lync')

$script:Mutex     = $null
$script:HasMutex  = $false
$script:LogReady  = $false

function Write-Log {
    param(
        [Parameter(Mandatory = $true)][AllowEmptyString()][string]$Message,
        [ValidateSet('INFO', 'OK', 'WARN', 'ERRORE', 'STEP', 'SIM')][string]$Level = 'INFO'
    )
    $line = '[{0}] [{1,-6}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    # Write-Host: in NinjaOne finisce nell'output dell'attivita'; non inquina i valori di ritorno delle funzioni.
    Write-Host $line
    if ($script:LogReady) {
        try { Add-Content -LiteralPath $LogFile -Value $line -Encoding UTF8 } catch { $script:LogReady = $false }
    }
}

function Write-Block {
    param([Parameter(Mandatory = $true)][AllowNull()]$InputObject)
    if ($null -eq $InputObject) { return }
    $text = ($InputObject | Format-List | Out-String -Width 200).Trim()
    foreach ($l in ($text -split "`r?`n")) { Write-Log "    $l" }
}

function Stop-Script {
    param([int]$Code, [string]$Message)
    if ($Message) {
        if ($Code -eq 0) { Write-Log $Message 'OK' }
        elseif ($Code -eq 3010) { Write-Log $Message 'WARN' }
        else { Write-Log $Message 'ERRORE' }
    }
    Write-Log "=== FINE $ScriptName v$ScriptVersion - codice di uscita $Code ===" 'STEP'
    if ($script:HasMutex -and $script:Mutex) {
        try { $script:Mutex.ReleaseMutex() } catch { $null = $_ }
    }
    exit $Code
}

function Initialize-Logging {
    foreach ($d in @($BaseDir, $LogDir)) {
        if (-not (Test-Path -LiteralPath $d)) { New-Item -ItemType Directory -Path $d -Force | Out-Null }
    }
    $script:LogReady = $true
    # Rotazione: conserva gli ultimi 30 log
    Get-ChildItem -LiteralPath $LogDir -Filter "$ScriptName`_*.log" -File -ErrorAction SilentlyContinue |
        Sort-Object LastWriteTime -Descending | Select-Object -Skip 30 |
        Remove-Item -Force -ErrorAction SilentlyContinue
    # Le copie locali di Office (diversi GB) piu' vecchie di 7 giorni vengono eliminate
    if (Test-Path -LiteralPath $SourceRoot) {
        Get-ChildItem -LiteralPath $SourceRoot -Directory -ErrorAction SilentlyContinue |
            Where-Object { $_.LastWriteTime -lt (Get-Date).AddDays(-7) } |
            Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
    }
}

function Resolve-Setting {
    param([AllowEmptyString()][AllowNull()][string]$ParamValue, [string]$EnvName, [AllowNull()][string]$Default)
    if (-not [string]::IsNullOrWhiteSpace($ParamValue)) { return $ParamValue.Trim() }
    $envValue = [Environment]::GetEnvironmentVariable($EnvName)
    if (-not [string]::IsNullOrWhiteSpace($envValue)) { return $envValue.Trim() }
    return $Default
}

function Resolve-Flag {
    param([bool]$SwitchValue, [string]$EnvName, [bool]$Default = $false)
    if ($SwitchValue) { return $true }
    $envValue = [Environment]::GetEnvironmentVariable($EnvName)
    if ([string]::IsNullOrWhiteSpace($envValue)) { return $Default }
    switch -Regex ($envValue.Trim()) {
        '^(?i)(true|1|si|yes|y|on|vero)$' { return $true }
        '^(?i)(false|0|no|n|off|falso)$'  { return $false }
        default { throw "Valore non valido per '$EnvName': '$envValue' (atteso true/false)." }
    }
}

function Get-RegValue {
    param([string]$Path, [string]$Name)
    try {
        $item = Get-Item -LiteralPath $Path -ErrorAction Stop
        return $item.GetValue($Name)
    }
    catch { return $null }
}

function Test-PendingReboot {
    $reasons = @()
    if (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending') { $reasons += 'CBS' }
    if (Test-Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired') { $reasons += 'WindowsUpdate' }
    $pfro = Get-RegValue 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager' 'PendingFileRenameOperations'
    if ($pfro) { $reasons += 'PendingFileRenameOperations' }
    return , $reasons
}

function Get-MaskedKey {
    param([string]$Key)
    if ([string]::IsNullOrWhiteSpace($Key) -or $Key.Length -lt 5) { return '(nessuna)' }
    return 'XXXXX-XXXXX-XXXXX-XXXXX-' + $Key.Substring($Key.Length - 5)
}

# ==========================================================================================
# 2. RILEVAMENTO OFFICE E LICENZE
# ==========================================================================================
function Get-HardwareInfo {
    $info = [ordered]@{
        Hostname          = $env:COMPUTERNAME
        UtenteConnesso    = 'N/D'
        ProprietarioReg   = 'N/D'
        Produttore        = 'N/D'
        Modello           = 'N/D'
        SerialeBIOS       = 'N/D'
        SistemaOperativo  = 'N/D'
        IndirizzoMAC      = 'N/D'
        IndirizzoIP       = 'N/D'
    }
    try {
        $cs = Get-CimInstance -ClassName Win32_ComputerSystem
        if ($cs.UserName) { $info.UtenteConnesso = $cs.UserName } else { $info.UtenteConnesso = '(nessuna sessione interattiva)' }
        $info.ProprietarioReg = $cs.PrimaryOwnerName
        $info.Produttore      = $cs.Manufacturer
        $info.Modello         = $cs.Model
    } catch { Write-Log "Win32_ComputerSystem non leggibile: $($_.Exception.Message)" 'WARN' }
    try {
        $info.SerialeBIOS = (Get-CimInstance -ClassName Win32_BIOS).SerialNumber
    } catch { Write-Log "Win32_BIOS non leggibile: $($_.Exception.Message)" 'WARN' }
    try {
        $os = Get-CimInstance -ClassName Win32_OperatingSystem
        $info.SistemaOperativo = "$($os.Caption) $($os.Version) ($($os.OSArchitecture))"
    } catch { Write-Log "Win32_OperatingSystem non leggibile: $($_.Exception.Message)" 'WARN' }
    try {
        $nic = Get-CimInstance -ClassName Win32_NetworkAdapterConfiguration -Filter 'IPEnabled = TRUE' |
            Where-Object { $_.DefaultIPGateway } | Select-Object -First 1
        if (-not $nic) {
            $nic = Get-CimInstance -ClassName Win32_NetworkAdapterConfiguration -Filter 'IPEnabled = TRUE' | Select-Object -First 1
        }
        if ($nic) {
            $info.IndirizzoMAC = $nic.MACAddress
            $info.IndirizzoIP  = (@($nic.IPAddress) | Where-Object { $_ -match '^\d{1,3}(\.\d{1,3}){3}$' } | Select-Object -First 1)
        }
    } catch { Write-Log "Scheda di rete non leggibile: $($_.Exception.Message)" 'WARN' }
    return [pscustomobject]$info
}

function Get-OfficeC2R {
    if (-not (Test-Path -LiteralPath $C2RConfigKey)) { return $null }
    $ids = Get-RegValue $C2RConfigKey 'ProductReleaseIds'
    $installPath = Get-RegValue 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun' 'InstallPath'
    $productList = @()
    if ($ids) { $productList = @(([string]$ids).Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
    return [pscustomobject]@{
        Prodotti        = $productList
        Piattaforma     = Get-RegValue $C2RConfigKey 'Platform'
        Versione        = Get-RegValue $C2RConfigKey 'VersionToReport'
        CanaleUpdate    = Get-RegValue $C2RConfigKey 'UpdateChannel'
        CDNBaseUrl      = Get-RegValue $C2RConfigKey 'CDNBaseUrl'
        PercorsoInstall = $installPath
    }
}

function Get-OfficeMsi {
    # Legge le chiavi Uninstall (MAI Win32_Product: lento e puo' avviare riparazioni MSI).
    $roots = @('HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall',
               'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall')
    $found = @()
    foreach ($root in $roots) {
        if (-not (Test-Path -LiteralPath $root)) { continue }
        foreach ($k in Get-ChildItem -LiteralPath $root -ErrorAction SilentlyContinue) {
            $name = $k.GetValue('DisplayName')
            if (-not $name) { continue }
            if ($name -notmatch '^Microsoft (Office|Visio|Project)') { continue }
            if ($k.GetValue('SystemComponent') -eq 1) { continue }
            $uninst = [string]$k.GetValue('UninstallString')
            if ($uninst -match 'OfficeClickToRun\.exe') { continue }   # Click-to-Run: gestito altrove
            $found += [pscustomobject]@{ Nome = $name; Versione = $k.GetValue('DisplayVersion'); Chiave = $k.PSChildName }
        }
    }
    return , $found
}

function Convert-LicenseStatus {
    param($Status)
    switch ([int]$Status) {
        0 { 'Senza licenza' }
        1 { 'Attivato' }
        2 { 'Periodo di tolleranza (OOB)' }
        3 { 'Periodo di tolleranza (OOT)' }
        4 { 'Periodo di tolleranza (non originale)' }
        5 { 'Notifica (non attivato)' }
        6 { 'Periodo di tolleranza esteso' }
        default { "Sconosciuto ($Status)" }
    }
}

function Get-LicenseType {
    # Dalla descrizione SPP/OSPP (es. "Office 19, RETAIL channel", "Office 21, VOLUME_MAK channel")
    param([AllowNull()][string]$Description)
    if (-not $Description) { return 'Sconosciuto' }
    if ($Description -match 'MAK') { return 'Volume MAK' }
    if ($Description -match 'KMS') { return 'Volume KMS' }
    if ($Description -match 'TIMEBASED|SUB') { return 'Abbonamento' }
    if ($Description -match 'RETAIL') { return 'Retail' }
    if ($Description -match 'OEM') { return 'OEM' }
    return 'Altro'
}

function Get-ProductIdFromLicense {
    # Il nome della licenza contiene il Product ID ODT, es.
    #   "Office 19, Office19HomeBusiness2019R_Retail edition"   -> HomeBusiness2019Retail
    #   "Office 21, Office21ProPlus2021VL_KMS_Client_AE edition" -> ProPlus2021Volume
    # Restituisce $null se il nome non segue lo schema (es. Microsoft 365, Office 2016).
    param([AllowNull()][string]$Name)
    if (-not $Name) { return $null }
    if ($Name -match 'Office\d{2}([A-Za-z]+?)(20\d{2})(VL|R)_') {
        $kind = if ($Matches[3] -eq 'VL') { 'Volume' } else { 'Retail' }
        return "$($Matches[1])$($Matches[2])$kind"
    }
    return $null
}

function Get-LicenseFamily {
    # "Office 19, ..." -> 2019 ; "Office 16, ..." -> 2016 (anche Microsoft 365)
    param([AllowNull()][string]$Name)
    if ($Name -and $Name -match 'Office\s?(\d{2})') { return '20' + $Matches[1] }
    return $null
}

function Test-LicenseBelongsToProduct {
    # Prudenza: nel dubbio la licenza viene considerata del prodotto (cosi' la chiave NON viene rimossa).
    param($License, [string]$ProductId)
    if ($License.ProdottoId) { return ($License.ProdottoId -ieq $ProductId) }
    $lf = Get-LicenseFamily $License.Nome
    if (-not $lf) { return $true }
    $pf = Get-ProductFamily $ProductId
    return ($lf -eq $pf -or ($lf -eq '2016' -and $pf -eq 'M365'))
}

function Resolve-DetectedProduct {
    # prodottoOffice = Rileva: ricava il Product ID dalla licenza presente o dal prodotto installato.
    $lic = Get-OfficeLicense
    $ids = @($lic | ForEach-Object { $_.ProdottoId } | Where-Object { $_ } | Select-Object -Unique)
    if ($ids.Count -eq 1) { Write-Log "Prodotto rilevato dalla licenza: $($ids[0])" 'OK'; return $ids[0] }
    if ($ids.Count -gt 1) { Write-Log "Piu' licenze Office presenti ($($ids -join ', ')): impossibile scegliere da sola." 'WARN'; return $null }
    $licensed = Get-LicensedProduct (Get-OfficeC2R)
    if ($licensed.Count -eq 1) { Write-Log "Prodotto rilevato dall'installazione: $($licensed[0])" 'OK'; return $licensed[0] }
    return $null
}

function Get-ProductFamily {
    # Famiglia di versione di un Product ID ODT: 2019/2021/2024, M365, oppure 2016 (Product ID senza anno)
    param([string]$Id)
    if ($Id -match '(2019|2021|2024)') { return $Matches[1] }
    if ($Id -match '^O365') { return 'M365' }
    return '2016'
}

function Get-LicensedProduct {
    # Prodotti C2R che portano una licenza (esclusi pacchetti lingua e strumenti di correzione)
    param($C2R)
    if (-not $C2R) { return , @() }
    return , @($C2R.Prodotti | Where-Object { $_ -notmatch '^(LanguagePack|ProofingTools)$' })
}

function Get-OsppPath {
    $roots = @($env:ProgramFiles, ${env:ProgramFiles(x86)}) | Where-Object { $_ } | Select-Object -Unique
    foreach ($r in $roots) {
        foreach ($sub in @('Microsoft Office\root\Office16\OSPP.VBS', 'Microsoft Office\Office16\OSPP.VBS')) {
            $p = Join-Path $r $sub
            if (Test-Path -LiteralPath $p) { return $p }
        }
    }
    return $null
}

function Invoke-Ospp {
    param([string]$OsppPath, [string]$Arguments)
    $ErrorActionPreference = 'Continue'   # in PS 5.1 lo stderr dei comandi nativi con 2>&1 diventerebbe un errore bloccante
    $cscript = Join-Path $env:WINDIR 'System32\cscript.exe'
    if (-not (Test-Path -LiteralPath $cscript)) { throw 'cscript.exe non presente (VBScript rimosso o disabilitato).' }
    $out = & $cscript //NoLogo $OsppPath $Arguments 2>&1 | ForEach-Object { "$_" }
    return , @($out)
}

function Get-OfficeLicense {
    # Metodo principale: CIM (servizio SPP di Windows), senza VBScript.
    $result = @()
    foreach ($cls in @('SoftwareLicensingProduct', 'OfficeSoftwareProtectionProduct')) {
        try {
            $items = @(Get-CimInstance -ClassName $cls -Filter "ApplicationID = '$OfficeAppId' AND PartialProductKey IS NOT NULL" -ErrorAction Stop)
        }
        catch { continue }   # OfficeSoftwareProtectionProduct esiste solo su sistemi datati
        foreach ($i in $items) {
            if (-not $i.PartialProductKey) { continue }
            $result += [pscustomobject]@{
                Fonte       = $cls
                Nome        = $i.Name
                Descrizione = $i.Description
                Ultime5     = [string]$i.PartialProductKey
                Stato       = Convert-LicenseStatus $i.LicenseStatus
                Tipo        = Get-LicenseType $i.Description
                ProdottoId  = Get-ProductIdFromLicense $i.Name
                Cim         = $i
            }
        }
    }
    if ($result.Count -gt 0) { return , $result }

    # Ripiego: ospp.vbs (dipende da VBScript, in fase di deprecazione in Windows).
    $ospp = Get-OsppPath
    if (-not $ospp) { return , $result }
    try {
        $lines = Invoke-Ospp -OsppPath $ospp -Arguments '/dstatus'
    }
    catch {
        Write-Log "Ripiego ospp.vbs non utilizzabile: $($_.Exception.Message)" 'WARN'
        return , $result
    }
    $cur = @{}
    foreach ($line in ($lines + '----------------------------------------')) {
        if ($line -match '^-{20,}\s*$') {
            if ($cur.ContainsKey('Ultime5')) {
                $result += [pscustomobject]@{
                    Fonte       = 'ospp.vbs'
                    Nome        = $cur['Nome']
                    Descrizione = $cur['Descrizione']
                    Ultime5     = $cur['Ultime5']
                    Stato       = $cur['Stato']
                    Tipo        = Get-LicenseType $cur['Descrizione']
                    ProdottoId  = Get-ProductIdFromLicense $cur['Nome']
                    Cim         = $null
                }
            }
            $cur = @{ Nome = ''; Descrizione = ''; Stato = '' }
            continue
        }
        if ($line -match 'LICENSE NAME:\s*(.+)$') { $cur['Nome'] = $Matches[1].Trim() }
        elseif ($line -match 'LICENSE DESCRIPTION:\s*(.+)$') { $cur['Descrizione'] = $Matches[1].Trim() }
        elseif ($line -match 'LICENSE STATUS:\s*(.+)$') { $cur['Stato'] = $Matches[1].Trim(' -') }
        elseif ($line -match 'Last 5 characters of installed product key:\s*([A-Za-z0-9]{5})') { $cur['Ultime5'] = $Matches[1] }
    }
    return , $result
}

function Get-RunningOfficeApp {
    return , @(Get-Process -Name $OfficeProcesses -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Name -Unique)
}

function Test-OfficeBinariesPresent {
    $roots = @($env:ProgramFiles, ${env:ProgramFiles(x86)}) | Where-Object { $_ } | Select-Object -Unique
    foreach ($r in $roots) {
        foreach ($sub in @('Microsoft Office\root\Office16', 'Microsoft Office\Office16')) {
            foreach ($exe in @('WINWORD.EXE', 'EXCEL.EXE', 'POWERPNT.EXE', 'OUTLOOK.EXE')) {
                if (Test-Path -LiteralPath (Join-Path (Join-Path $r $sub) $exe)) { return $true }
            }
        }
    }
    return $false
}

function Set-NinjaField {
    param([string]$Name, [string]$Value)
    if ([string]::IsNullOrWhiteSpace($Name)) { return }
    if ($Simula) { Write-Log "[SIMULAZIONE] Scriverei nel Custom Field '$Name': $Value" 'SIM'; return }
    try {
        if (Get-Command -Name 'Ninja-Property-Set' -ErrorAction SilentlyContinue) {
            Ninja-Property-Set $Name $Value | Out-Null
            Write-Log "Custom Field NinjaOne '$Name' aggiornato." 'OK'
        }
        else {
            Write-Log "Cmdlet NinjaOne non disponibile (script non eseguito dall'agente NinjaOne?): Custom Field non aggiornato." 'WARN'
        }
    }
    catch { Write-Log "Impossibile aggiornare il Custom Field '$Name': $($_.Exception.Message)" 'WARN' }
}

# ==========================================================================================
# 3. OFFICE DEPLOYMENT TOOL
# ==========================================================================================
function Test-MicrosoftSignature {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { return $false }
    if ((Get-Item -LiteralPath $Path).Length -lt 100KB) { return $false }
    $sig = Get-AuthenticodeSignature -FilePath $Path
    if ($sig.Status -ne [System.Management.Automation.SignatureStatus]::Valid) {
        Write-Log "Firma non valida su '$Path' (stato: $($sig.Status))." 'WARN'
        return $false
    }
    if ($sig.SignerCertificate.Subject -notmatch 'O=Microsoft Corporation') {
        Write-Log "File firmato da un soggetto inatteso: $($sig.SignerCertificate.Subject)" 'WARN'
        return $false
    }
    return $true
}

function Invoke-Download {
    param([string]$Url, [string]$OutFile)
    if (Test-Path -LiteralPath $OutFile) { Remove-Item -LiteralPath $OutFile -Force }
    Invoke-WebRequest -Uri $Url -OutFile $OutFile -UseBasicParsing -TimeoutSec 300 `
        -UserAgent ([Microsoft.PowerShell.Commands.PSUserAgent]::Chrome) -ErrorAction Stop
}

function Expand-OdtPackage {
    # Il pacchetto officedeploymenttool_*.exe e' autoestraente e contiene setup.exe.
    param([string]$PackagePath, [string]$Destination)
    $p = Start-Process -FilePath $PackagePath -ArgumentList "/extract:`"$Destination`" /quiet" -Wait -PassThru -WindowStyle Hidden
    $setup = Join-Path $Destination 'setup.exe'
    if ($p.ExitCode -ne 0 -or -not (Test-Path -LiteralPath $setup)) {
        Write-Log "Estrazione ODT fallita (exit $($p.ExitCode))." 'WARN'
        return $null
    }
    return $setup
}

function Get-OdtSetup {
    $null = New-Item -ItemType Directory -Path $WorkDir -Force
    $sources = New-Object System.Collections.Generic.List[object]

    if ($OdtUrlCustom) { $sources.Add(@{ Nome = 'URL personalizzato (urlOdt)'; Url = $OdtUrlCustom; Pagina = $false }) }
    $sources.Add(@{ Nome = 'Pagina ufficiale Microsoft Download Center'; Url = $OdtPageUrl; Pagina = $true })
    $sources.Add(@{ Nome = 'Office CDN (setup.exe diretto)'; Url = $OdtCdnSetupUrl; Pagina = $false })
    $sources.Add(@{ Nome = 'Link di riserva storico'; Url = $OdtLegacyUrl; Pagina = $false })

    foreach ($s in $sources) {
        Write-Log "ODT - tentativo: $($s.Nome)" 'STEP'
        try {
            $url = $s.Url
            if ($s.Pagina) {
                $page = Invoke-WebRequest -Uri $url -UseBasicParsing -TimeoutSec 60 `
                    -UserAgent ([Microsoft.PowerShell.Commands.PSUserAgent]::Chrome) -ErrorAction Stop
                $rx = 'https:(?:\\?/){2}download\.microsoft\.com(?:\\?/)download(?:\\?/)[^"''\s<>]+?officedeploymenttool_[0-9\-]+\.exe'
                $m = [regex]::Match($page.Content, $rx)
                if (-not $m.Success) { Write-Log 'Link non trovato nella pagina (struttura cambiata o pagina anti-bot).' 'WARN'; continue }
                $url = $m.Value -replace '\\/', '/'
                Write-Log "Link estratto: $url"
            }
            $fileName = [IO.Path]::GetFileName(([uri]$url).AbsolutePath)
            if (-not $fileName.EndsWith('.exe', [StringComparison]::OrdinalIgnoreCase)) { $fileName = 'odt_download.exe' }
            $dl = Join-Path $WorkDir $fileName
            Invoke-Download -Url $url -OutFile $dl
            if (-not (Test-MicrosoftSignature -Path $dl)) { continue }

            if ($fileName -match '^officedeploymenttool') {
                $setup = Expand-OdtPackage -PackagePath $dl -Destination $WorkDir
            }
            else {
                $setup = Join-Path $WorkDir 'setup.exe'
                if ($dl -ne $setup) { Move-Item -LiteralPath $dl -Destination $setup -Force }
            }
            if ($setup -and (Test-MicrosoftSignature -Path $setup)) {
                try {
                    $null = New-Item -ItemType Directory -Path $CacheDir -Force
                    Copy-Item -LiteralPath $setup -Destination (Join-Path $CacheDir 'setup.exe') -Force
                } catch { Write-Log "Cache ODT non aggiornata: $($_.Exception.Message)" 'WARN' }
                $ver = (Get-Item -LiteralPath $setup).VersionInfo.FileVersion
                Write-Log "ODT pronto (setup.exe versione $ver)." 'OK'
                return $setup
            }
        }
        catch {
            Write-Log "Fonte non disponibile: $($_.Exception.Message)" 'WARN'
        }
    }

    # Ultimo ripiego: copia in cache di un'esecuzione precedente riuscita
    $cached = Join-Path $CacheDir 'setup.exe'
    if (Test-MicrosoftSignature -Path $cached) {
        $setup = Join-Path $WorkDir 'setup.exe'
        Copy-Item -LiteralPath $cached -Destination $setup -Force
        Write-Log "Uso l'ODT in cache locale (versione $((Get-Item -LiteralPath $setup).VersionInfo.FileVersion))." 'WARN'
        return $setup
    }
    return $null
}

function Save-OdtXml {
    param([string]$Xml, [string]$Path)
    # Validazione: lo XML deve essere ben formato
    $null = [xml]$Xml
    [IO.File]::WriteAllText($Path, $Xml, (New-Object System.Text.UTF8Encoding($false)))
}

function Invoke-Odt {
    param([string]$SetupPath, [string]$ConfigPath, [ValidateSet('configure', 'download')][string]$Mode = 'configure')
    $p = Start-Process -FilePath $SetupPath -ArgumentList "/$Mode `"$ConfigPath`"" -Wait -PassThru -WindowStyle Hidden
    return [int]$p.ExitCode
}

function Get-FreeSpaceGb {
    $drive = Get-CimInstance -ClassName Win32_LogicalDisk -Filter "DeviceID = '$($env:SystemDrive)'"
    return [math]::Round($drive.FreeSpace / 1GB, 1)
}

function Get-DownloadLanguage {
    # ODT in modalita' /download ha bisogno di una lingua esplicita: MatchOS/MatchInstalled/MatchPreviousMSI
    # vengono convertiti nella lingua di installazione di Windows.
    if ($Language -match '^Match') {
        $osLang = [Globalization.CultureInfo]::InstalledUICulture.Name.ToLowerInvariant()
        Write-Log "Lingua '$Language' convertita in '$osLang' (lingua di Windows) per la copia locale."
        return $osLang
    }
    return $Language.ToLowerInvariant()
}

function Get-SourceDir {
    param([string]$Lang)
    return Join-Path $SourceRoot ('{0}_{1}_x{2}_{3}' -f $Product, $Channel, $Arch, $Lang)
}

function Test-SourceComplete {
    param([string]$Dir)
    if (-not (Test-Path -LiteralPath (Join-Path $Dir 'download.ok'))) { return $false }
    $data = Join-Path $Dir 'Office\Data'
    if (-not (Test-Path -LiteralPath $data)) { return $false }
    $size = (Get-ChildItem -LiteralPath $data -Recurse -File -ErrorAction SilentlyContinue | Measure-Object -Property Length -Sum).Sum
    return ($size -gt 500MB)
}

function Remove-SourceDir {
    param([string]$Dir)
    if ($Dir -and (Test-Path -LiteralPath $Dir)) {
        Remove-Item -LiteralPath $Dir -Recurse -Force -ErrorAction SilentlyContinue
        Write-Log "Copia locale di Office eliminata: $Dir"
    }
}

function Invoke-OfficeDownload {
    # Scarica il nuovo Office in una cartella locale PRIMA di toccare l'installazione esistente.
    param([string]$SetupPath, [string]$SourceDir, [string]$Lang)
    if (Test-SourceComplete -Dir $SourceDir) {
        Write-Log "Copia locale gia' presente e completa: $SourceDir (nessun nuovo download)." 'OK'
        return $true
    }
    if (Test-Path -LiteralPath $SourceDir) { Remove-Item -LiteralPath $SourceDir -Recurse -Force -ErrorAction SilentlyContinue }
    $null = New-Item -ItemType Directory -Path $SourceDir -Force
    $esc = { param($v) [Security.SecurityElement]::Escape([string]$v) }
    $xml = @"
<Configuration>
  <Add SourcePath="$(& $esc $SourceDir)" OfficeClientEdition="$Arch" Channel="$(& $esc $Channel)">
    <Product ID="$(& $esc $Product)">
      <Language ID="$(& $esc $Lang)" />
    </Product>
  </Add>
  <Logging Level="Standard" Path="$(& $esc $WorkDir)" />
</Configuration>
"@
    $cfg = Join-Path $WorkDir 'download.xml'
    Save-OdtXml -Xml $xml -Path $cfg
    Write-Log "Download di $Product in $SourceDir (diversi GB, puo' richiedere 10-40 minuti)..." 'STEP'
    $code = Invoke-Odt -SetupPath $SetupPath -ConfigPath $cfg -Mode 'download'
    Write-Log "Download ODT terminato con exit code $code."
    if ($code -ne 0) { Save-OdtLogs; return $false }
    Set-Content -LiteralPath (Join-Path $SourceDir 'download.ok') -Value "$Product $Channel x$Arch $Lang $(Get-Date -Format s)" -Encoding ASCII
    if (-not (Test-SourceComplete -Dir $SourceDir)) {
        Remove-Item -LiteralPath (Join-Path $SourceDir 'download.ok') -Force -ErrorAction SilentlyContinue
        Write-Log 'Download terminato ma la copia locale risulta incompleta.' 'ERRORE'
        Save-OdtLogs
        return $false
    }
    Write-Log 'Copia locale di Office scaricata e verificata.' 'OK'
    return $true
}

function Save-OdtLogs {
    # Conserva i log ODT nella cartella Logs prima della pulizia
    try {
        $dest = Join-Path $LogDir "ODT_$RunStamp"
        $logs = @(Get-ChildItem -LiteralPath $WorkDir -Filter '*.log' -File -ErrorAction SilentlyContinue)
        if ($logs.Count -gt 0) {
            $null = New-Item -ItemType Directory -Path $dest -Force
            $logs | Copy-Item -Destination $dest -Force
            Write-Log "Log ODT salvati in: $dest"
        }
    } catch { Write-Log "Impossibile salvare i log ODT: $($_.Exception.Message)" 'WARN' }
}

function Remove-WorkDir {
    if (Test-Path -LiteralPath $WorkDir) {
        Remove-Item -LiteralPath $WorkDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}

function Test-OfficeAppsClosed {
    $running = Get-RunningOfficeApp
    if ($running.Count -eq 0) { return $true }
    if ($ForzaChiusura) {
        Write-Log "App Office aperte ($($running -join ', ')): verranno chiuse forzatamente (FORCEAPPSHUTDOWN)." 'WARN'
        return $true
    }
    Write-Log "App Office aperte: $($running -join ', '). Abilita 'chiudiAppOffice' o riprova quando l'utente le ha chiuse." 'ERRORE'
    return $false
}

# ==========================================================================================
# 4. AZIONI
# ==========================================================================================
function Save-LicenseSnapshot {
    # Istantanea JSON di prodotti e licenze prima di ogni modifica: traccia permanente di cosa c'era.
    param([string]$Reason)
    try {
        $dir = Join-Path $BaseDir 'Licenze'
        $null = New-Item -ItemType Directory -Path $dir -Force
        $c2r = Get-OfficeC2R
        # Le funzioni restituiscono l'elenco come oggetto unico: va assegnato prima di usarlo in pipeline
        $msiList = Get-OfficeMsi
        $licList = Get-OfficeLicense
        $snap = [ordered]@{
            Data          = Get-Date -Format 's'
            Motivo        = $Reason
            Computer      = $env:COMPUTERNAME
            Script        = "$ScriptName $ScriptVersion"
            ProdottiC2R   = $(if ($c2r) { @($c2r.Prodotti) } else { @() })
            VersioneC2R   = $(if ($c2r) { $c2r.Versione } else { $null })
            Piattaforma   = $(if ($c2r) { $c2r.Piattaforma } else { $null })
            ProdottiMSI   = @($msiList | ForEach-Object { $_.Nome })
            Licenze       = @($licList | Select-Object Nome, Descrizione, Tipo, Ultime5, Stato, Fonte)
        }
        $path = Join-Path $dir "Licenze_$RunStamp`_$Reason.json"
        $snap | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $path -Encoding UTF8
        Write-Log "Istantanea licenze salvata: $path"
        Get-ChildItem -LiteralPath $dir -Filter 'Licenze_*.json' -File -ErrorAction SilentlyContinue |
            Sort-Object LastWriteTime -Descending | Select-Object -Skip 100 | Remove-Item -Force -ErrorAction SilentlyContinue
    }
    catch { Write-Log "Istantanea licenze non salvata (non critico): $($_.Exception.Message)" 'WARN' }
}

function Assert-OperatingConditions {
    # Condizioni per operazioni lunghe (disinstallazione/installazione): alimentazione e aggiornamenti Office.
    try {
        $bat = @(Get-CimInstance -ClassName Win32_Battery -ErrorAction Stop)
        $onBattery = @($bat | Where-Object { $_.BatteryStatus -eq 1 })
        if ($onBattery.Count -gt 0) {
            $charge = ($onBattery | Select-Object -First 1).EstimatedChargeRemaining
            Stop-Script 13 "PC alimentato a batteria (carica $charge%): collega l'alimentatore e riprova. Un'interruzione a meta' lascerebbe Office danneggiato. Nulla e' stato modificato."
        }
    } catch { Write-Log "Stato batteria non leggibile (non critico): $($_.Exception.Message)" 'WARN' }

    $deadline = (Get-Date).AddMinutes(10)
    $warned = $false
    while (@(Get-Process -Name 'OfficeC2RClient' -ErrorAction SilentlyContinue).Count -gt 0) {
        if ((Get-Date) -gt $deadline) {
            Stop-Script 14 "Un aggiornamento/riparazione di Office e' in corso da oltre 10 minuti. Riprova piu' tardi. Nulla e' stato modificato."
        }
        if (-not $warned) { Write-Log "Aggiornamento di Office in corso (OfficeC2RClient): attendo che termini (max 10 minuti)..." 'WARN'; $warned = $true }
        Start-Sleep -Seconds 30
    }
}

function Write-LicenseRemovalWarning {
    param([object[]]$Targets)
    $installedList = Get-LicensedProduct (Get-OfficeC2R)
    $installedFamilies = @($installedList | ForEach-Object { Get-ProductFamily $_ })
    foreach ($t in $Targets) {
        switch ($t.Tipo) {
            'Volume MAK'  { Write-Log "Chiave $($t.Ultime5) e' MAK: per riattivare servira' la chiave completa e verra' consumata un'altra attivazione MAK." 'WARN' }
            'Volume KMS'  { Write-Log "Chiave $($t.Ultime5) e' una chiave client KMS (pubblica): si reinstalla senza costi." }
            'Retail'      { Write-Log "Chiave $($t.Ultime5) e' Retail: dal PC si leggono solo gli ultimi 5 caratteri. Assicurati di avere la chiave completa o l'account Microsoft associato." 'WARN' }
            'Abbonamento' { Write-Log "Chiave $($t.Ultime5) e' in abbonamento: si riattiva con l'accesso dell'utente a Microsoft 365." }
            default       { Write-Log "Chiave $($t.Ultime5): tipo di licenza '$($t.Tipo)'." 'WARN' }
        }
        if ($t.Nome -match 'Office\s?(\d{2})') {
            $lf = '20' + $Matches[1]
            $match = @($installedFamilies | Where-Object { $_ -eq $lf -or ($lf -eq '2016' -and $_ -eq 'M365') })
            if ($match.Count -gt 0) { Write-Log "Il prodotto Office $lf a cui appartiene la chiave $($t.Ultime5) e' ancora installato: restera' senza licenza." 'WARN' }
        }
    }
}

function Write-PostInstallLicense {
    # Rapporto non bloccante sullo stato della licenza dopo l'installazione
    Start-Sleep -Seconds 3
    $lic = Get-OfficeLicense
    if ($ProductKey) {
        $k5 = $ProductKey.Substring($ProductKey.Length - 5)
        $m = @($lic | Where-Object { $_.Ultime5 -ieq $k5 })
        if ($m.Count -eq 0) { Write-Log "La chiave fornita (...$k5) non risulta installata: verifica che corrisponda al prodotto $Product." 'WARN' }
        elseif ($m[0].Stato -ne 'Attivato') { Write-Log "Chiave ...$k5 installata, stato: $($m[0].Stato). L'attivazione puo' completarsi al primo avvio o quando il PC e' online." 'WARN' }
        else { Write-Log "Chiave ...$k5 installata e attivata." 'OK' }
    }
    elseif ($Product -match 'Volume$') {
        $vol = @($lic | Where-Object { $_.Tipo -like 'Volume*' })
        if ($vol.Count -gt 0) { foreach ($v in $vol) { Write-Log "Licenza volume: $($v.Nome) - ...$($v.Ultime5) - $($v.Stato)" } }
        else { Write-Log 'Nessuna licenza volume rilevata: attivazione da completare con il metodo previsto dal contratto (KMS aziendale o MAK).' 'WARN' }
    }
    else {
        Write-Log "Licenza: l'utente attivera' $Product al primo avvio con l'account Microsoft associato alla licenza (o inserendo la chiave)."
    }
}

function Invoke-Audit {
    Write-Log '--- AUDIT: identikit macchina ---' 'STEP'
    Write-Block (Get-HardwareInfo)

    Write-Log '--- AUDIT: installazioni Office ---' 'STEP'
    $c2r = Get-OfficeC2R
    if ($c2r -and $c2r.Prodotti.Count -gt 0) {
        Write-Log "Click-to-Run: $($c2r.Prodotti -join ', ')" 'OK'
        Write-Block ($c2r | Select-Object Piattaforma, Versione, CanaleUpdate, CDNBaseUrl, PercorsoInstall)
    }
    else { Write-Log 'Nessun prodotto Office Click-to-Run installato.' }

    $msi = Get-OfficeMsi
    if ($msi.Count -gt 0) {
        Write-Log "Rilevate installazioni Office/Visio/Project non Click-to-Run (probabile MSI): $($msi.Count)" 'WARN'
        foreach ($m in $msi) { Write-Log "    $($m.Nome) $($m.Versione) [$($m.Chiave)]" }
    }

    Write-Log '--- AUDIT: licenze Office ---' 'STEP'
    $lic = Get-OfficeLicense
    if ($lic.Count -eq 0) {
        Write-Log 'Nessuna chiave Office installata. Nota: Microsoft 365 con licenza utente/dispositivo (vNext) non usa chiavi e qui non compare.'
        Set-NinjaField -Name $CustomField -Value "Nessuna chiave Office - $(Get-Date -Format 'yyyy-MM-dd HH:mm')"
        return
    }
    $summary = @()
    foreach ($l in $lic) {
        Write-Log "Licenza : $($l.Nome)" 'OK'
        Write-Log "    Descrizione        : $($l.Descrizione)"
        Write-Log "    Ultimi 5 caratteri : $($l.Ultime5)"
        Write-Log "    Stato              : $($l.Stato)"
        Write-Log "    Tipo               : $($l.Tipo)"
        Write-Log "    Fonte              : $($l.Fonte)"
        if ($l.ProdottoId) { Write-Log "    Product ID         : $($l.ProdottoId)  (da usare in prodottoOffice per reinstallare)" }
        $short = if ($l.ProdottoId) { $l.ProdottoId } else { ($l.Nome -split ',')[0].Trim() }
        $summary += "$short - $($l.Tipo) - $($l.Ultime5) - $($l.Stato)"
    }
    # Coerenza tra prodotto installato e licenza (es. ProPlus2021Volume installato con chiave Retail: non si attiva)
    $installedIds = Get-LicensedProduct $c2r
    foreach ($l in $lic) {
        if (-not $l.ProdottoId) { continue }
        $sameFamily = @($installedIds | Where-Object { (Get-ProductFamily $_) -eq (Get-ProductFamily $l.ProdottoId) })
        if ($sameFamily.Count -gt 0 -and -not ($installedIds -contains $l.ProdottoId)) {
            Write-Log "INCOERENZA: licenza $($l.ProdottoId) ma installato $($sameFamily -join ', '). Il prodotto installato potrebbe non attivarsi con questa licenza." 'WARN'
        }
    }
    $eos = @($lic | Where-Object { (Get-LicenseFamily $_.Nome) -in @('2016', '2019', '2021') -and $_.Tipo -ne 'Abbonamento' })
    if ($eos.Count -gt 0) {
        Write-Log 'Nota: licenze Office 2016/2019/2021 fuori supporto Microsoft (niente piu'' aggiornamenti di sicurezza). Restano valide e utilizzabili: conserva le chiavi complete.' 'WARN'
    }
    Write-Log 'Usa gli ultimi 5 caratteri per identificare la licenza nel tuo registro acquisti o nell''account Microsoft.'
    Set-NinjaField -Name $CustomField -Value (($summary -join ' / ') + " - $(Get-Date -Format 'yyyy-MM-dd HH:mm')")
}

function Remove-OfficeKeyTarget {
    param([object[]]$Targets)
    Write-LicenseRemovalWarning -Targets $Targets
    if (-not $Simula) { Save-LicenseSnapshot -Reason 'PrimaRimozioneChiave' }
    $ospp = $null
    foreach ($t in $Targets) {
        Write-Log "Rimozione chiave $($t.Ultime5) [$($t.Nome)] tramite $($t.Fonte)..."
        if ($Simula) { Write-Log "[SIMULAZIONE] Rimuoverei la chiave $($t.Ultime5)." 'SIM'; continue }
        try {
            if ($t.Cim) {
                $r = Invoke-CimMethod -InputObject $t.Cim -MethodName UninstallProductKey -ErrorAction Stop
                if ($r -and ($r.PSObject.Properties.Name -contains 'ReturnValue') -and $r.ReturnValue -ne 0) {
                    throw "UninstallProductKey ha restituito $($r.ReturnValue)"
                }
            }
            else {
                if (-not $ospp) { $ospp = Get-OsppPath }
                $out = Invoke-Ospp -OsppPath $ospp -Arguments "/unpkey:$($t.Ultime5)"
                foreach ($o in $out) { if ($o.Trim()) { Write-Log "    ospp: $o" } }
            }
        }
        catch { Write-Log "Errore durante la rimozione di $($t.Ultime5): $($_.Exception.Message)" 'ERRORE' }
    }
    if ($Simula) { return }

    # Aggiorna lo stato del servizio licenze e verifica
    try {
        $svc = Get-CimInstance -ClassName SoftwareLicensingService -ErrorAction Stop
        $null = Invoke-CimMethod -InputObject $svc -MethodName RefreshLicenseStatus -ErrorAction Stop
    } catch { Write-Log "RefreshLicenseStatus non riuscito (non critico): $($_.Exception.Message)" 'WARN' }
    Start-Sleep -Seconds 3

    $after = Get-OfficeLicense
    $still = @($after | Where-Object { $k = $_.Ultime5; @($Targets | Where-Object { $_.Ultime5 -ieq $k }).Count -gt 0 })
    if ($still.Count -gt 0) {
        Stop-Script 11 "Verifica fallita: chiavi ancora presenti: $((@($still | ForEach-Object { $_.Ultime5 })) -join ', ')."
    }
    Write-Log "Chiave/i rimossa/e e verificata/e: $((@($Targets | ForEach-Object { $_.Ultime5 })) -join ', ')." 'OK'
}

function Invoke-RemoveKey {
    Write-Log '--- RIMOZIONE CHIAVE OFFICE ---' 'STEP'
    if ([string]::IsNullOrWhiteSpace($Last5)) { Stop-Script 3 "Specifica 'ultimeCinqueCifre' (5 caratteri) oppure TUTTE." }
    $all = ($Last5 -ieq 'TUTTE')
    if (-not $all -and $Last5 -notmatch '^[A-Za-z0-9]{5}$') { Stop-Script 3 "Valore 'ultimeCinqueCifre' non valido: '$Last5' (servono 5 caratteri alfanumerici o TUTTE)." }

    $lic = Get-OfficeLicense
    if ($lic.Count -eq 0) {
        Write-Log 'Nessuna chiave Office presente sul PC: niente da rimuovere.' 'OK'
        return
    }
    if ($all) { $targets = @($lic) } else { $targets = @($lic | Where-Object { $_.Ultime5 -ieq $Last5 }) }
    if ($targets.Count -eq 0) {
        Write-Log "Chiavi Office presenti: $((@($lic | ForEach-Object { $_.Ultime5 })) -join ', ')"
        Stop-Script 10 "La chiave '$Last5' non e' installata su questo PC. Verifica i 5 caratteri (vedi elenco sopra)."
    }

    Remove-OfficeKeyTarget -Targets $targets
    Write-Log 'Nota: la rimozione locale non notifica Microsoft. Per le licenze retail legate a un account Microsoft, la disponibilita'' su un altro PC dipende dalle regole di attivazione Microsoft.'
}

function Invoke-Uninstall {
    param([string]$SetupPath)
    Write-Log '--- DISINSTALLAZIONE OFFICE CLICK-TO-RUN ---' 'STEP'
    $c2r = Get-OfficeC2R
    $msi = Get-OfficeMsi
    if ($msi.Count -gt 0) {
        Write-Log "Presenti installazioni non Click-to-Run (MSI) che ODT con Remove All NON rimuove: $((@($msi | ForEach-Object { $_.Nome })) -join '; ')" 'WARN'
        Write-Log "Per rimuoverle usa l'azione Installa/Migra con 'rimuoviMsi' oppure il Pannello di controllo." 'WARN'
    }
    if (-not $c2r -or $c2r.Prodotti.Count -eq 0) {
        if (Test-OfficeBinariesPresent) { Write-Log 'Nessun prodotto C2R registrato ma file di Office ancora presenti: procedo comunque con ODT.' 'WARN' }
        else { Write-Log 'Nessun Office Click-to-Run installato: niente da disinstallare.' 'OK'; return 0 }
    }
    else {
        Write-Log "Prodotti da rimuovere: $($c2r.Prodotti -join ', ')"
        $licensedNow = Get-LicensedProduct $c2r
        $extra = @($licensedNow | Where-Object { $_ -match '^(Visio|Project)' })
        if ($extra.Count -gt 0) { Write-Log "ATTENZIONE: verranno rimossi anche $($extra -join ', '), che hanno una licenza separata." 'WARN' }
    }

    if (-not (Test-OfficeAppsClosed)) { Stop-Script 8 'Disinstallazione annullata per non far perdere dati all''utente.' }
    if (-not $Simula) {
        Assert-OperatingConditions
        Save-LicenseSnapshot -Reason 'PrimaDisinstallazione'
    }

    $forceValue = if ($ForzaChiusura) { 'TRUE' } else { 'FALSE' }
    $logPath = [Security.SecurityElement]::Escape($WorkDir)
    $xml = @"
<Configuration>
  <Remove All="TRUE" />
  <Display Level="None" AcceptEULA="TRUE" />
  <Property Name="FORCEAPPSHUTDOWN" Value="$forceValue" />
  <Logging Level="Standard" Path="$logPath" />
</Configuration>
"@
    if ($Simula) {
        Write-Log '[SIMULAZIONE] Eseguirei ODT con questa configurazione:' 'SIM'
        foreach ($l in ($xml -split "`r?`n")) { Write-Log "    $l" 'SIM' }
        return 0
    }

    $setup = $SetupPath
    if (-not $setup) { $setup = Get-OdtSetup }
    if (-not $setup) { Stop-Script 4 'Impossibile ottenere un Office Deployment Tool valido e firmato. Imposta la variabile urlOdt con un link aggiornato.' }
    $null = New-Item -ItemType Directory -Path $WorkDir -Force
    $cfg = Join-Path $WorkDir 'remove.xml'
    Save-OdtXml -Xml $xml -Path $cfg

    Write-Log 'Disinstallazione in corso, attendere...' 'STEP'
    $code = Invoke-Odt -SetupPath $setup -ConfigPath $cfg
    Write-Log "ODT terminato con exit code $code."
    Save-OdtLogs
    if ($code -ne 0 -and $code -ne 3010) {
        Stop-Script 5 "Disinstallazione fallita (exit $code). Consulta i log ODT in $LogDir."
    }

    Start-Sleep -Seconds 5
    $after = Get-OfficeC2R
    $leftProducts = ($after -and $after.Prodotti.Count -gt 0)
    $leftFiles = Test-OfficeBinariesPresent
    if (-not $SetupPath) { Remove-WorkDir }
    if ($leftProducts) { Stop-Script 6 "Prodotti ancora registrati dopo la disinstallazione: $($after.Prodotti -join ', ')." }
    if ($leftFiles -or $code -eq 3010) {
        Write-Log 'Prodotti rimossi ma alcuni file restano su disco o il setup chiede un riavvio.' 'WARN'
        return 3010
    }
    Write-Log 'Office Click-to-Run rimosso correttamente.' 'OK'
    return 0
}

function Invoke-Install {
    param([string]$SetupPath, [string]$SourceDir, [string]$InstallLanguage = $Language, [switch]$SkipChecks)
    Write-Log '--- INSTALLAZIONE OFFICE ---' 'STEP'
    Write-Log "Prodotto: $Product | Canale: $Channel | Lingua: $Language | Architettura: $Arch bit | App escluse: $(if ($ExcludeApps.Count) { $ExcludeApps -join ', ' } else { '(nessuna)' }) | Product key: $(Get-MaskedKey $ProductKey)"
    if ($Product -match '2019|2021') {
        Write-Log 'ATTENZIONE: Office 2019 (fine supporto 14/10/2025) e Office 2021 (fine supporto 13/10/2026) non ricevono piu'' aggiornamenti di sicurezza.' 'WARN'
    }

    $c2r = Get-OfficeC2R
    if ($c2r -and ($c2r.Prodotti -contains $Product)) {
        Write-Log "$Product risulta gia' installato (versione $($c2r.Versione)): nessuna azione." 'OK'
        return 0
    }
    # Protezione licenze: aggiungere un prodotto a un'installazione esistente riconfigura TUTTI i prodotti
    # (versione, canale, architettura). Si consente solo se la combinazione e' coerente.
    $existing = Get-LicensedProduct $c2r
    # In Migra (SkipChecks) i controlli sono gia' stati fatti e il vecchio prodotto e' stato appena rimosso
    if ($existing.Count -gt 0 -and -not $SkipChecks) {
        Write-Log "Prodotti Click-to-Run gia' presenti: $($existing -join ', ')." 'WARN'
        $newFamily = Get-ProductFamily $Product
        $newKind = if ($Product -match 'Volume$') { 'Volume' } else { 'Retail' }
        foreach ($e in $existing) {
            $eFamily = Get-ProductFamily $e
            $eKind = if ($e -match 'Volume$') { 'Volume' } else { 'Retail' }
            $visioProjectOnM365 = ($Product -match '^(Visio|Project)' -and $newKind -eq 'Volume' -and $eFamily -eq 'M365')
            if ($eFamily -ne $newFamily -and -not $visioProjectOnM365) {
                Stop-Script 12 "$Product (versione $newFamily) non puo' essere installato accanto a $e (versione $eFamily): ODT riconfigurerebbe il prodotto esistente e la sua licenza. Usa l'azione Migra per sostituirlo. Nulla e' stato modificato."
            }
            if ($eKind -ne $newKind -and -not $visioProjectOnM365) {
                Stop-Script 12 "$Product ($newKind) non puo' essere installato accanto a $e ($eKind): combinazione Retail/Volume non supportata. Nulla e' stato modificato."
            }
        }
        $wantPlatform = if ($Arch -eq '64') { 'x64' } else { 'x86' }
        if ($c2r.Piattaforma -and $c2r.Piattaforma -ne $wantPlatform) {
            if ($ArchExplicit) {
                Stop-Script 12 "Office installato a $($c2r.Piattaforma), richiesto ${wantPlatform}: cambiare architettura reinstallerebbe tutti i prodotti. Usa Migra o imposta architettura coerente. Nulla e' stato modificato."
            }
            $script:Arch = if ($c2r.Piattaforma -eq 'x86') { '32' } else { '64' }
            Write-Log "Architettura non indicata: uso quella gia' installata ($($c2r.Piattaforma))." 'OK'
        }
    }
    $msi = Get-OfficeMsi
    if ($msi.Count -gt 0 -and -not $RemoveMsiFlag) {
        Write-Log "Presenti Office MSI ($($msi.Count)): possono bloccare l'installazione. Valuta 'rimuoviMsi'." 'WARN'
    }

    # Se non e' stata passata una copia locale, riusa quella eventualmente lasciata da un Migra interrotto da riavvio
    if (-not $SourceDir) {
        $candidate = Get-SourceDir -Lang (Get-DownloadLanguage)
        if (Test-SourceComplete -Dir $candidate) {
            Write-Log "Trovata copia locale completa di $Product`: installo da $candidate senza riscaricare." 'OK'
            $SourceDir = $candidate
            $InstallLanguage = Get-DownloadLanguage
        }
    }

    if (-not $SkipChecks) {
        $freeGb = Get-FreeSpaceGb
        $minGb = if ($SourceDir) { 4 } else { 6 }
        if ($freeGb -lt $minGb) { Stop-Script 9 "Spazio libero insufficiente su $($env:SystemDrive): $freeGb GB (minimo consigliato $minGb GB)." }
        Write-Log "Spazio libero su $($env:SystemDrive): $freeGb GB."
        if (-not (Test-OfficeAppsClosed)) { Stop-Script 8 'Installazione annullata: chiudere le app Office o abilitare chiudiAppOffice.' }
        if (-not $Simula) { Assert-OperatingConditions }
    }

    $esc = { param($v) [Security.SecurityElement]::Escape([string]$v) }
    $addAttr = "OfficeClientEdition=`"$Arch`" Channel=`"$(& $esc $Channel)`""
    if ($SourceDir) { $addAttr = "SourcePath=`"$(& $esc $SourceDir)`" " + $addAttr }
    $pidAttr = ''
    if ($ProductKey) { $pidAttr = " PIDKEY=`"$(& $esc $ProductKey)`"" }
    $excludeXml = ($ExcludeApps | ForEach-Object { "      <ExcludeApp ID=`"$(& $esc $_)`" />" }) -join "`r`n"
    $removeMsiXml = if ($RemoveMsiFlag) { "`r`n  <RemoveMSI />" } else { '' }
    $forceValue = if ($ForzaChiusura) { 'TRUE' } else { 'FALSE' }
    $autoActivate = if ($ProductKey) { '1' } else { '0' }
    $xml = @"
<Configuration>
  <Add $addAttr>
    <Product ID="$(& $esc $Product)"$pidAttr>
      <Language ID="$(& $esc $InstallLanguage)" />
$excludeXml
    </Product>
  </Add>$removeMsiXml
  <Updates Enabled="TRUE" Channel="$(& $esc $Channel)" />
  <Display Level="None" AcceptEULA="TRUE" />
  <Property Name="FORCEAPPSHUTDOWN" Value="$forceValue" />
  <Property Name="AUTOACTIVATE" Value="$autoActivate" />
  <Logging Level="Standard" Path="$(& $esc $WorkDir)" />
</Configuration>
"@
    $xmlForLog = $xml
    if ($ProductKey) { $xmlForLog = $xml.Replace($ProductKey, (Get-MaskedKey $ProductKey)) }

    if ($Simula) {
        Write-Log '[SIMULAZIONE] Eseguirei ODT con questa configurazione:' 'SIM'
        foreach ($l in ($xmlForLog -split "`r?`n")) { if ($l.Trim()) { Write-Log "    $l" 'SIM' } }
        return 0
    }

    $setup = $SetupPath
    if (-not $setup) { $setup = Get-OdtSetup }
    if (-not $setup) { Stop-Script 4 'Impossibile ottenere un Office Deployment Tool valido e firmato. Imposta la variabile urlOdt con un link aggiornato.' }
    $null = New-Item -ItemType Directory -Path $WorkDir -Force
    $cfg = Join-Path $WorkDir 'install.xml'
    Save-OdtXml -Xml $xml -Path $cfg
    foreach ($l in ($xmlForLog -split "`r?`n")) { if ($l.Trim()) { Write-Log "    $l" } }

    if ($SourceDir) { Write-Log "Installazione dalla copia locale $SourceDir in corso..." 'STEP' }
    else { Write-Log 'Download e installazione in corso (diversi GB, puo'' richiedere 10-40 minuti)...' 'STEP' }
    $code = Invoke-Odt -SetupPath $setup -ConfigPath $cfg
    Write-Log "ODT terminato con exit code $code."
    Save-OdtLogs
    # Il file di configurazione puo' contenere la product key: va sempre eliminato.
    Remove-WorkDir

    if ($code -ne 0 -and $code -ne 3010) {
        if ($SourceDir) { Write-Log "La copia locale resta in ${SourceDir}: rilanciando Migra (o Installa) verra' riusata." 'WARN' }
        Stop-Script 5 "Installazione fallita (exit $code). Consulta i log ODT in $LogDir."
    }

    Start-Sleep -Seconds 5
    $after = Get-OfficeC2R
    if (-not $after -or -not ($after.Prodotti -contains $Product)) {
        if ($SourceDir) { Write-Log "La copia locale resta in ${SourceDir}: rilanciando Migra (o Installa) verra' riusata." 'WARN' }
        Stop-Script 6 "Setup terminato ma $Product non risulta registrato. Consulta i log ODT in $LogDir."
    }
    if ($SourceDir) { Remove-SourceDir -Dir $SourceDir }
    if (-not (Test-OfficeBinariesPresent)) {
        Write-Log 'Prodotto registrato ma eseguibili principali non trovati (possibile per prodotti senza Word/Excel, es. Visio/Project).' 'WARN'
    }
    Write-Log "$Product installato (versione $($after.Versione), piattaforma $($after.Piattaforma))." 'OK'
    Write-PostInstallLicense
    if ($code -eq 3010) { return 3010 }
    return 0
}

function Invoke-Migrate {
    # Ordine pensato per non lasciare mai il PC senza Office per un problema prevedibile:
    #   1. controlli in sola lettura  2. ODT firmato  3. download completo del nuovo Office in locale
    #   4. SOLO ORA: disinstallazione e installazione dalla copia locale, poi rimozione della vecchia chiave.
    Write-Log '=== MIGRAZIONE: fase 1/4 - controlli preliminari (nessuna modifica) ===' 'STEP'
    $c2r = Get-OfficeC2R
    $installed = @()
    if ($c2r) { $installed = @($c2r.Prodotti) }
    $wantPlatform = if ($Arch -eq '64') { 'x64' } else { 'x86' }
    if ($installed.Count -eq 1 -and $installed[0] -ieq $Product) {
        if (-not $c2r.Piattaforma -or $c2r.Piattaforma -eq $wantPlatform -or -not $ArchExplicit) {
            Write-Log "$Product ($($c2r.Piattaforma)) e' gia' l'unico prodotto installato: niente da migrare." 'OK'
            return 0
        }
        Write-Log "Stesso prodotto $Product, cambio architettura $($c2r.Piattaforma) -> ${wantPlatform}: la licenza verra' mantenuta." 'STEP'
    }
    $licensed = Get-LicensedProduct $c2r
    if ($licensed.Count -gt 1) {
        Stop-Script 12 "Sul PC ci sono piu' prodotti con licenza ($($licensed -join ', ')). Migra li rimuoverebbe tutti, comprese licenze separate come Visio/Project. Gestiscili prima singolarmente. Nulla e' stato modificato."
    }
    if ($installed.Count -gt 0) { Write-Log "Da sostituire: $($installed -join ', ') -> $Product" }
    else { Write-Log "Nessun Office Click-to-Run presente: verra' solo installato $Product." 'WARN' }

    # Le chiavi da rimuovere vengono "congelate" adesso: cosi' TUTTE non potra' mai colpire la chiave del nuovo Office.
    $oldKeys = @()
    if ($Last5) {
        if ($Last5 -ine 'TUTTE' -and $Last5 -notmatch '^[A-Za-z0-9]{5}$') { Stop-Script 3 "Valore 'ultimeCinqueCifre' non valido: '$Last5'." }
        $lic = Get-OfficeLicense
        # Mai rimuovere la chiave della licenza che servira' al prodotto da installare (es. reinstallazione o cambio architettura)
        $keep = @($lic | Where-Object { Test-LicenseBelongsToProduct $_ $Product })
        foreach ($k in $keep) { Write-Log "Chiave $($k.Ultime5) mantenuta: appartiene a $Product, che verra' reinstallato." 'OK' }
        $removable = @($lic | Where-Object { -not (Test-LicenseBelongsToProduct $_ $Product) })
        if ($Last5 -ieq 'TUTTE') { $oldKeys = @($removable | ForEach-Object { $_.Ultime5 }) }
        elseif (@($removable | Where-Object { $_.Ultime5 -ieq $Last5 }).Count -gt 0) { $oldKeys = @($Last5) }
        elseif (@($keep | Where-Object { $_.Ultime5 -ieq $Last5 }).Count -gt 0) { Write-Log "La chiave $Last5 non verra' rimossa." 'WARN' }
        elseif ($lic.Count -gt 0) {
            Write-Log "Chiavi Office presenti: $((@($lic | ForEach-Object { $_.Ultime5 })) -join ', ')"
            Stop-Script 10 "La chiave '$Last5' non e' installata su questo PC. Migrazione annullata, nulla e' stato modificato."
        }
        if ($oldKeys.Count -gt 0) { Write-Log "Chiavi da rimuovere a migrazione completata: $($oldKeys -join ', ')" }
        else { Write-Log 'Nessuna chiave Office presente: nulla da rimuovere a fine migrazione.' }
    }
    else { Write-Log 'ultimeCinqueCifre vuoto: la vecchia chiave non verra'' rimossa.' 'WARN' }

    $freeGb = Get-FreeSpaceGb
    if ($freeGb -lt 10) { Stop-Script 9 "Spazio libero insufficiente su $($env:SystemDrive): $freeGb GB (per Migra servono almeno 10 GB: copia locale + installazione). Nulla e' stato modificato." }
    Write-Log "Spazio libero su $($env:SystemDrive): $freeGb GB." 'OK'

    if (-not (Test-OfficeAppsClosed)) { Stop-Script 8 'Migrazione annullata: chiudere le app Office o abilitare chiudiAppOffice. Nulla e'' stato modificato.' }
    if (-not $Simula) {
        Assert-OperatingConditions
        Save-LicenseSnapshot -Reason 'PrimaMigrazione'
    }

    $msi = Get-OfficeMsi
    if ($msi.Count -gt 0 -and -not $RemoveMsiFlag) { Write-Log "Presenti Office MSI ($($msi.Count)): valuta 'rimuoviMsi'." 'WARN' }

    Write-Log '=== MIGRAZIONE: fase 2/4 - Office Deployment Tool ===' 'STEP'
    $setup = Get-OdtSetup
    if (-not $setup) { Stop-Script 4 'ODT non ottenibile o non firmato. Migrazione annullata, nulla e'' stato modificato.' }

    $lang = Get-DownloadLanguage
    $sourceDir = Get-SourceDir -Lang $lang
    Write-Log '=== MIGRAZIONE: fase 3/4 - download del nuovo Office in locale ===' 'STEP'
    if ($Simula) {
        Write-Log "[SIMULAZIONE] Scaricherei $Product ($Channel, x$Arch, $lang) in $sourceDir." 'SIM'
        Write-Log '[SIMULAZIONE] ODT verificato e raggiungibile: il download reale non viene eseguito.' 'SIM'
    }
    else {
        if (-not (Invoke-OfficeDownload -SetupPath $setup -SourceDir $sourceDir -Lang $lang)) {
            Remove-SourceDir -Dir $sourceDir
            Remove-WorkDir
            Stop-Script 5 "Download del nuovo Office fallito. Migrazione annullata: l'Office attuale NON e' stato toccato."
        }
    }

    Write-Log '=== MIGRAZIONE: fase 4/4 - sostituzione ===' 'STEP'
    $u = Invoke-Uninstall -SetupPath $setup
    if ($u -eq 3010 -and -not $Simula) {
        Remove-WorkDir
        Stop-Script 3010 "Vecchio Office rimosso ma serve un riavvio. Dopo il riavvio rilancia Migra con le stesse variabili: usera' la copia locale in $sourceDir senza riscaricare e completera' installazione e rimozione chiave."
    }
    if ($Simula) {
        Write-Log "[SIMULAZIONE] Installerei dalla copia locale $sourceDir con questa configurazione:" 'SIM'
    }
    $result = Invoke-Install -SetupPath $setup -SourceDir $sourceDir -InstallLanguage $lang -SkipChecks
    Remove-WorkDir

    # Rimozione della vecchia chiave SOLO a installazione riuscita: se qualcosa fallisce prima,
    # il vecchio Office (se ancora presente) resta con la sua licenza.
    if ($oldKeys.Count -gt 0) {
        Write-Log '--- RIMOZIONE VECCHIA CHIAVE ---' 'STEP'
        $licNow = Get-OfficeLicense
        $targets = @($licNow | Where-Object { ($oldKeys -contains $_.Ultime5) -and -not (Test-LicenseBelongsToProduct $_ $Product) })
        if ($targets.Count -eq 0) { Write-Log "Le chiavi $($oldKeys -join ', ') non sono piu' presenti (rimosse con la disinstallazione)." 'OK' }
        else { Remove-OfficeKeyTarget -Targets $targets }
    }
    return $result
}

# ==========================================================================================
# 5. MAIN
# ==========================================================================================
try {
    Initialize-Logging
}
catch {
    Write-Host "Impossibile creare la cartella log in $LogDir : $($_.Exception.Message) - proseguo solo con output a video."
}

Write-Log "=== AVVIO $ScriptName v$ScriptVersion ($ScriptDate) ===" 'STEP'
Write-Log "Host: $env:COMPUTERNAME | Utente: $([Security.Principal.WindowsIdentity]::GetCurrent().Name) | PS $($PSVersionTable.PSVersion) | 64 bit: $([Environment]::Is64BitProcess)"
Write-Log "Log: $LogFile"

try {
    # --- Privilegi ---
    $principal = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
    if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
        Stop-Script 2 'Lo script richiede privilegi di amministratore o SYSTEM (in NinjaOne: Run As = System).'
    }

    # --- Esecuzione singola ---
    $script:Mutex = New-Object System.Threading.Mutex($false, 'Global\OfficeManagerNinjaOne')
    try { $script:HasMutex = $script:Mutex.WaitOne(0) }
    catch [System.Threading.AbandonedMutexException] { $script:HasMutex = $true }
    if (-not $script:HasMutex) { Stop-Script 7 "Un'altra esecuzione di $ScriptName e' gia' in corso su questo PC." }

    # --- TLS 1.2 per sistemi datati ---
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    } catch { Write-Log 'Impossibile forzare TLS 1.2.' 'WARN' }

    # --- Risoluzione impostazioni (parametri > variabili NinjaOne > predefiniti) ---
    $Action         = Resolve-Setting $Azione              'azione'              $null
    $Last5          = Resolve-Setting $UltimeCinqueCifre   'ultimeCinqueCifre'   $null
    $Product        = Resolve-Setting $ProdottoOffice      'prodottoOffice'      'Rileva'
    $ChannelInput   = Resolve-Setting $CanaleAggiornamento 'canaleAggiornamento' $null
    $Language       = Resolve-Setting $Lingua              'lingua'              'it-it'
    $Arch           = Resolve-Setting $Architettura        'architettura'        'Rileva'
    # NinjaOne passa sempre il valore predefinito di un dropdown: per questo "nessuna scelta" si esprime con Rileva/Auto
    $ArchExplicit   = ($Arch -notmatch '^(?i)(Rileva|Auto)$')
    if (-not $ArchExplicit) {
        $c2rArch = Get-OfficeC2R
        if ($c2rArch -and $c2rArch.Piattaforma -eq 'x86') { $Arch = '32' } else { $Arch = '64' }
    }
    $ExcludeRaw     = Resolve-Setting $AppEscluse          'appEscluse'          'OneDrive,Lync'
    $ProductKey     = Resolve-Setting $ChiaveProdotto      'chiaveProdotto'      $null
    $CustomField    = Resolve-Setting $CampoPersonalizzato 'campoPersonalizzato' $null
    $OdtUrlCustom   = Resolve-Setting $UrlOdt              'urlOdt'              $null
    $ForzaChiusura  = Resolve-Flag $ChiudiAppOffice.IsPresent 'chiudiAppOffice'
    $RemoveMsiFlag  = Resolve-Flag $RimuoviMsi.IsPresent      'rimuoviMsi'
    $Simula         = Resolve-Flag $Simulazione.IsPresent     'simulazione'

    # --- Validazione ---
    $validActions = @('Audit', 'RimuoviChiave', 'Disinstalla', 'Installa', 'Migra')
    # Sinonimi con i nomi dei vecchi script separati
    $aliases = @{ 'Recupera' = 'Audit'; 'RecuperaLicenza' = 'Audit'; 'Disattiva' = 'RimuoviChiave'; 'DisattivaLicenza' = 'RimuoviChiave' }
    foreach ($k in $aliases.Keys) { if ($Action -ieq $k) { $Action = $aliases[$k] } }
    if (-not $Action) { Stop-Script 3 "Azione non specificata. Imposta la variabile 'azione' ($($validActions -join ', '))." }
    $match = $validActions | Where-Object { $_ -ieq $Action } | Select-Object -First 1
    if (-not $match) { Stop-Script 3 "Azione '$Action' non valida. Valori ammessi: $($validActions -join ', ')." }
    $Action = $match

    if ($Product -ieq 'Rileva') {
        if ($Action -in @('Installa', 'Migra')) {
            $detected = Resolve-DetectedProduct
            if (-not $detected) {
                Stop-Script 3 "prodottoOffice = Rileva, ma sul PC non c'e' una licenza o un prodotto Office univoco. Indica il Product ID (es. HomeBusiness2019Retail, ProPlus2021Volume)."
            }
            $Product = $detected
        }
        else { $Product = 'HomeBusiness2024Retail' }   # non usato da Audit/RimuoviChiave/Disinstalla
    }
    if ($Product -notmatch '^[A-Za-z0-9]+(Retail|Volume)$') {
        Stop-Script 3 "Product ID '$Product' non valido (es. HomeBusiness2019Retail, ProPlus2021Volume, HomeBusiness2024Retail, O365BusinessRetail)."
    }
    if ($ChannelInput) { $Channel = $ChannelInput }
    elseif ($Product -match '2024Volume$') { $Channel = 'PerpetualVL2024' }
    elseif ($Product -match '2021Volume$') { $Channel = 'PerpetualVL2021' }
    elseif ($Product -match '2019Volume$') { $Channel = 'PerpetualVL2019' }
    else { $Channel = 'Current' }
    $validChannels = @('Current', 'CurrentPreview', 'BetaChannel', 'MonthlyEnterprise', 'SemiAnnual', 'SemiAnnualPreview',
                       'PerpetualVL2019', 'PerpetualVL2021', 'PerpetualVL2024')
    $chMatch = $validChannels | Where-Object { $_ -ieq $Channel } | Select-Object -First 1
    if (-not $chMatch) { Stop-Script 3 "Canale '$Channel' non valido. Valori ammessi: $($validChannels -join ', ')." }
    $Channel = $chMatch
    if ($Product -match 'Volume$' -and $Channel -notmatch '^PerpetualVL') {
        Write-Log "Prodotto Volume con canale '$Channel': per le LTSC/Volume Microsoft richiede il canale PerpetualVL corrispondente." 'WARN'
    }

    if ($Language -notmatch '^(MatchOS|MatchInstalled|MatchPreviousMSI|[a-zA-Z]{2,3}(-[a-zA-Z0-9]{2,4}){1,2})$') {
        Stop-Script 3 "Lingua '$Language' non valida (es. it-it, en-us, MatchOS)."
    }
    if ($Arch -notin @('64', '32')) { Stop-Script 3 "Architettura '$Arch' non valida (64 o 32)." }

    $ExcludeApps = @()
    foreach ($a in ($ExcludeRaw -split '[,\s]+' | Where-Object { $_ })) {
        $ok = $ValidExcludeIds | Where-Object { $_ -ieq $a } | Select-Object -First 1
        if ($ok) { $ExcludeApps += $ok } else { Write-Log "App da escludere '$a' sconosciuta: ignorata. Valori: $($ValidExcludeIds -join ', ')." 'WARN' }
    }
    if ($ProductKey) {
        $ProductKey = $ProductKey.ToUpperInvariant()
        if ($ProductKey -notmatch '^([A-Z0-9]{5}-){4}[A-Z0-9]{5}$') { Stop-Script 3 'Product key in formato non valido (atteso XXXXX-XXXXX-XXXXX-XXXXX-XXXXX).' }
    }
    if ($OdtUrlCustom -and $OdtUrlCustom -notmatch '^https://(download\.microsoft\.com|officecdn\.microsoft\.com)/') {
        Stop-Script 3 "urlOdt deve puntare a https://download.microsoft.com/ o https://officecdn.microsoft.com/."
    }

    Write-Log "Azione: $Action$(if ($Simula) { ' (SIMULAZIONE: nessuna modifica verra'' applicata)' })" 'STEP'

    Write-Log ("Impostazioni: prodotto=$Product canale=$Channel lingua=$Language arch=$Arch escluse=$($ExcludeApps -join ',') " +
               "ultimeCinqueCifre=$(if ($Last5) { $Last5 } else { '-' }) chiave=$(Get-MaskedKey $ProductKey) chiudiApp=$ForzaChiusura " +
               "rimuoviMsi=$RemoveMsiFlag campo=$(if ($CustomField) { $CustomField } else { '-' }) urlOdt=$(if ($OdtUrlCustom) { 'personalizzato' } else { '-' })")

    $pending = Test-PendingReboot
    if ($pending.Count -gt 0) { Write-Log "Riavvio di Windows in sospeso ($($pending -join ', ')): puo' interferire con installazione/disinstallazione." 'WARN' }

    # --- Esecuzione ---
    $exitCode = 0
    switch ($Action) {
        'Audit'         { Invoke-Audit }
        'RimuoviChiave' { Invoke-RemoveKey }
        'Disinstalla'   { $exitCode = Invoke-Uninstall }
        'Installa'      { $exitCode = Invoke-Install }
        'Migra'         { $exitCode = Invoke-Migrate }
    }

    if ($exitCode -eq 3010) { Stop-Script 3010 'Operazione completata: e'' necessario un riavvio (lo script non riavvia mai il PC).' }
    Stop-Script 0 'Operazione completata con successo.'
}
catch {
    Write-Log "Errore non gestito: $($_.Exception.Message)" 'ERRORE'
    Write-Log "Posizione: $($_.InvocationInfo.PositionMessage -replace "`r?`n", ' ')" 'ERRORE'
    # Salva i log ODT e cancella la cartella di lavoro (il file XML puo' contenere la product key)
    try { Save-OdtLogs; Remove-WorkDir } catch { $null = $_ }
    Stop-Script 1 ''
}
