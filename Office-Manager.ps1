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
      Ripara         Riparazione Rapida (sul posto) o Completa (riscarica Office).
      Diagnostica    Controlli in sola lettura con consigli: servizio, file, licenze, rete, spazio, arresti anomali.
      AttivaChiave   Inserisce la propria chiave regolare in un Office gia' installato e lo attiva.
      AzzeraAttivazione      Azzera l'attivazione di Microsoft 365 degli utenti connessi (procedura documentata da Microsoft).
      Aggiorna               Avvia subito l'aggiornamento di Office.
      CambiaCanale           Cambia canale di aggiornamento (solo Microsoft 365).
      CambiaVersione         Porta Office a una versione precisa e la blocca (es. ritorno alla precedente).
      SospendiAggiornamenti  Sospende gli aggiornamenti automatici.
      RiprendiAggiornamenti  Li riprende e toglie l'eventuale blocco di versione.
      AggiungiLingua / RimuoviLingua   Lingue di Office, senza reinstallare.
      ModificaApp            Aggiunge o toglie singole app della suite (nuovo elenco in appEscluse).
      RimuoviProdotto        Rimuove un solo prodotto (es. Visio) lasciando gli altri.
      PulisciResidui         Rimuove tutto Office o una sola versione, con chiavi e residui.
      PreparaOffline         Scarica Office in una cartella (anche di rete) per installarlo poi senza Internet.

    Non contiene attivatori, server KMS o altri modi per aggirare le licenze.
    Per usarlo con finestre e pulsanti: Office-Manager-GUI.ps1 (questo script resta il motore).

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
      azione               Dropdown: una delle azioni elencate sopra   (obbligatoria)
      ultimeCinqueCifre    Ultimi 5 caratteri della chiave da rimuovere, oppure TUTTE
      prodottoOffice       Product ID ODT (es. HomeBusiness2019Retail, ProPlus2021Volume) oppure Rileva.
                           Predefinito: Rileva = stesso prodotto della licenza presente sul PC
      canaleAggiornamento  Canale ODT. Vuoto = automatico (Retail/M365 -> Current, Volume -> PerpetualVLxxxx)
      lingua               Lingua (es. it-it, en-us, MatchOS). Predefinito: it-it
      architettura         Rileva, 64 oppure 32. Predefinito: Rileva = quella di Office gia' installato, altrimenti 64
      appEscluse           App da escludere separate da virgola, oppure Nessuna. Predefinito: OneDrive,Lync
      chiaveProdotto       Product key opzionale (XXXXX-XXXXX-XXXXX-XXXXX-XXXXX). Mai scritta nei log
      chiudiAppOffice      Checkbox: chiude forzatamente le app Office aperte (rischio perdita dati)
      rimuoviMsi           Checkbox: in installazione rimuove le vecchie versioni MSI di Office
      campoPersonalizzato  Nome di un Custom Field NinjaOne (testo) dove scrivere il riepilogo licenze
      urlOdt               URL alternativo dell'Office Deployment Tool (solo download.microsoft.com
                           o officecdn.microsoft.com)
      simulazione          Checkbox: mostra le operazioni senza eseguirle
      linguaMessaggi       Lingua di messaggi e registro: Auto (quella di Windows), Italiano oppure English. Se manca:
                           italiano come SYSTEM, altrimenti la lingua di Windows
      tipoRiparazione      Rapida oppure Completa (Ripara). Predefinito: Rapida
      versioneOffice       Versione completa 16.0.xxxxx.xxxxx (CambiaVersione)
      linguaModifica       Lingua da aggiungere o togliere, es. en-us (AggiungiLingua, RimuoviLingua)
      versionePulizia      Tutte, M365, 2024, 2021, 2019, 2016, 2013, 2010, 2007 (PulisciResidui)
      cartellaOffline      Cartella dei pacchetti offline, es. D:/Office oppure //server/office (barre dritte: NinjaOne
                           non accetta quelle rovesciate). Obbligatoria con PreparaOffline; con Installa e Migra
                           usa il pacchetto invece di scaricare. Come SYSTEM serve l'accesso dell'account computer

    ENGLISH
    Single script to manage Microsoft Office Click-to-Run: audit, license keys you own, install, migrate, repair, updates,
    languages, apps, cleanup and offline packages. It contains no activators or ways around licensing.
    Messages follow the Windows language, or -MessageLanguage English / the NinjaOne variable linguaMessaggi = English.
    As SYSTEM (NinjaOne) the default stays Italian, so existing automations keep working.
    Every parameter has an English alias and every action an English name, for example:
      -Action Audit | RemoveKey | Uninstall | Install | Migrate | Repair | Diagnose | ActivateKey | ResetActivation | Update |
              ChangeChannel | ChangeVersion | PauseUpdates | ResumeUpdates | AddLanguage | RemoveLanguage | ChangeApps |
              RemoveProduct | DeepClean | PrepareOffline
      -LastFive -Product -Channel -OfficeLanguage -Architecture -ExcludedApps -ProductKey -CustomField -OdtUrl -RepairType
      -OfficeVersion -ChangeLanguage -CleanVersion -OfflineFolder -MessageLanguage -CloseOfficeApps -RemoveMsi -DryRun
    NinjaOne variable names stay in Italian. Full guide, including exit codes: README.en.md

.PARAMETER Azione
    Una delle azioni elencate nella descrizione. / One of the actions listed in the description.

.EXAMPLE
    .\Office-Manager.ps1 -Azione Audit

.EXAMPLE
    .\Office-Manager.ps1 -Azione RimuoviChiave -UltimeCinqueCifre 7KXYZ -Simulazione

.EXAMPLE
    .\Office-Manager.ps1 -Azione Migra -UltimeCinqueCifre TUTTE -ProdottoOffice HomeBusiness2024Retail -ChiudiAppOffice

.EXAMPLE
    .\Office-Manager.ps1 -Action Migrate -Product HomeBusiness2024Retail -MessageLanguage English -DryRun

.NOTES
    Nome:      Office-Manager.ps1
    Versione:  3.2.0
    Data:      2026-12-23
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
      15    Office non installato: azione non applicabile
      16    Rimozione di un Office MSI non riuscita con lo strumento Microsoft Get Help
      17    Operazione avviata ma non confermata entro il tempo previsto
      18    Chiave non accettata o attivazione non riuscita
      3010  Completato, riavvio necessario per finalizzare

    CHANGELOG
      3.2.0 - 2026-12-23
        Aggiunto:   OfficeManager.exe, programma unico con interfaccia e motore (cartella programma).
                    Messaggi e registro in italiano o inglese: parametro e variabile linguaMessaggi.
                    Nomi inglesi per azioni, parametri e valori, accanto a quelli italiani che non cambiano.
        Added:      OfficeManager.exe, a single program with interface and engine (programma folder).
                    Messages and log in Italian or English: linguaMessaggi parameter and variable.
                    English names for actions, parameters and values, next to the Italian ones, which do not change.
      3.1.0 - 2026-12-23
        Aggiunto:   PreparaOffline e variabile cartellaOffline: Office si scarica una volta e si installa da una cartella.
        Modificato: AzzeraAttivazione non usa piu' Get Help (guasto): esegue i passaggi manuali documentati da Microsoft
                    per tutti gli utenti connessi, quindi funziona anche come SYSTEM. Le altre licenze non si toccano.
                    PulisciResidui rimuove anche una sola versione Click-to-Run, con le sue chiavi. Get Help resta solo
                    per gli Office MSI.
      3.0.0 - 2026-12-23
        Aggiunto:   14 azioni: Ripara, Diagnostica, AttivaChiave, AzzeraAttivazione, Aggiorna, CambiaCanale,
                    CambiaVersione, SospendiAggiornamenti, RiprendiAggiornamenti, AggiungiLingua, RimuoviLingua,
                    ModificaApp, RimuoviProdotto, PulisciResidui. Interfaccia grafica separata (Office-Manager-GUI.ps1).
                    Audit mostra canale, lingue e licenze Microsoft 365 dell'utente e salva stato.json.
        Corretto:   dalla 2.1.0 lo script non si avviava per errori di sintassi ("$variabile:" nelle stringhe).
                    Installa con chiaveProdotto su un prodotto gia' installato terminava con successo ignorando la chiave.
                    Visio/Project in abbonamento venivano rifiutati accanto a Microsoft 365.
        Sicurezza:  la cartella dati in ProgramData non e' piu' scrivibile dagli utenti normali.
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
    [ValidateSet('Audit', 'RimuoviChiave', 'Disinstalla', 'Installa', 'Migra',
                 'Ripara', 'Diagnostica', 'AttivaChiave', 'AzzeraAttivazione', 'Aggiorna', 'CambiaCanale', 'CambiaVersione',
                 'SospendiAggiornamenti', 'RiprendiAggiornamenti', 'AggiungiLingua', 'RimuoviLingua', 'ModificaApp',
                 'RimuoviProdotto', 'PulisciResidui', 'PreparaOffline',
                 'Recupera', 'Disattiva',
                 'RemoveKey', 'Uninstall', 'Install', 'Migrate', 'Repair', 'Diagnose', 'ActivateKey', 'ResetActivation', 'Update',
                 'ChangeChannel', 'ChangeVersion', 'PauseUpdates', 'ResumeUpdates', 'AddLanguage', 'RemoveLanguage', 'ChangeApps',
                 'RemoveProduct', 'DeepClean', 'PrepareOffline')]
    [Alias('Action')][string]$Azione,
    [Alias('LastFive')][string]$UltimeCinqueCifre,
    [Alias('Product')][string]$ProdottoOffice,
    [Alias('Channel')][string]$CanaleAggiornamento,
    [Alias('OfficeLanguage')][string]$Lingua,
    [Alias('Architecture')][string]$Architettura,
    [Alias('ExcludedApps')][string]$AppEscluse,
    [Alias('ProductKey')][string]$ChiaveProdotto,
    [Alias('CustomField')][string]$CampoPersonalizzato,
    [Alias('OdtUrl')][string]$UrlOdt,
    [Alias('RepairType')][string]$TipoRiparazione,
    [Alias('OfficeVersion')][string]$VersioneOffice,
    [Alias('ChangeLanguage')][string]$LinguaModifica,
    [Alias('CleanVersion')][string]$VersionePulizia,
    [Alias('OfflineFolder')][string]$CartellaOffline,
    [Alias('MessageLanguage')][string]$LinguaMessaggi,
    [Alias('CloseOfficeApps')][switch]$ChiudiAppOffice,
    [Alias('RemoveMsi')][switch]$RimuoviMsi,
    [Alias('DryRun')][switch]$Simulazione
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'   # la barra di avanzamento rallenta enormemente Invoke-WebRequest in PS 5.1

$ScriptName    = 'Office-Manager'
$ScriptVersion = '3.2.0'
$ScriptDate    = '2026-12-23'

# ==========================================================================================
# LINGUA DEI MESSAGGI: ogni testo sta nel codice in italiano e in inglese, uno accanto all'altro
# ==========================================================================================
$MessageLanguage = $LinguaMessaggi
if ([string]::IsNullOrWhiteSpace($MessageLanguage)) { $MessageLanguage = [Environment]::GetEnvironmentVariable('linguaMessaggi') }
$English = switch -Regex ([string]$MessageLanguage) {
    '^\s*(en|en-..|English|Inglese)\s*$'  { $true; break }
    '^\s*(it|it-..|Italian|Italiano)\s*$' { $false; break }
    # Senza una scelta, come SYSTEM (NinjaOne) resta l'italiano di sempre: automazioni e campi gia' in uso non cambiano
    '^\s*$' { ([Security.Principal.WindowsIdentity]::GetCurrent().User.Value -ne 'S-1-5-18') -and ((Get-UICulture).TwoLetterISOLanguageName -ne 'it'); break }
    default { (Get-UICulture).TwoLetterISOLanguageName -ne 'it' }
}

function T {
    param([string]$Italian, [string]$InEnglish)
    if ($English) { return $InEnglish }
    return $Italian
}

# I valori interni, stato.json compreso, restano in italiano in entrambe le lingue: si traducono solo quando si mostrano
$ShownNames = @{
    'Senza licenza' = 'Unlicensed'; 'Attivato' = 'Activated'; 'Periodo di tolleranza (OOB)' = 'Grace period (OOB)'
    'Periodo di tolleranza (OOT)' = 'Grace period (OOT)'; 'Periodo di tolleranza (non originale)' = 'Grace period (non-genuine)'
    'Notifica (non attivato)' = 'Notification (not activated)'; 'Periodo di tolleranza esteso' = 'Extended grace period'
    'Abbonamento' = 'Subscription'; 'Sconosciuto' = 'Unknown'; 'Altro' = 'Other'; 'Rapida' = 'Quick'; 'Completa' = 'Full'; 'N/D' = 'N/A'
    'UtenteConnesso' = 'LoggedOnUser'; 'ProprietarioReg' = 'RegisteredOwner'; 'Produttore' = 'Manufacturer'; 'Modello' = 'Model'
    'SerialeBIOS' = 'BIOSSerial'; 'SistemaOperativo' = 'OperatingSystem'; 'IndirizzoMAC' = 'MACAddress'; 'IndirizzoIP' = 'IPAddress'
    'Piattaforma' = 'Platform'; 'Versione' = 'Version'; 'Canale' = 'Channel'; 'AggiornamentiAttivi' = 'UpdatesEnabled'
    'VersioneBloccata' = 'PinnedVersion'; 'PercorsoInstall' = 'InstallPath'; 'ERRORE' = 'ERROR'
}
$ActionNames = [ordered]@{
    Audit = 'Audit'; RimuoviChiave = 'RemoveKey'; Disinstalla = 'Uninstall'; Installa = 'Install'; Migra = 'Migrate'; Ripara = 'Repair'
    Diagnostica = 'Diagnose'; AttivaChiave = 'ActivateKey'; AzzeraAttivazione = 'ResetActivation'; Aggiorna = 'Update'
    CambiaCanale = 'ChangeChannel'; CambiaVersione = 'ChangeVersion'; SospendiAggiornamenti = 'PauseUpdates'; RiprendiAggiornamenti = 'ResumeUpdates'
    AggiungiLingua = 'AddLanguage'; RimuoviLingua = 'RemoveLanguage'; ModificaApp = 'ChangeApps'; RimuoviProdotto = 'RemoveProduct'
    PulisciResidui = 'DeepClean'; PreparaOffline = 'PrepareOffline'
}

function Get-Shown {
    param([AllowNull()][string]$Value)
    if ($English -and $Value) {
        if ($ShownNames.ContainsKey($Value)) { return $ShownNames[$Value] }
        return ($Value -replace '^Sconosciuto \(', 'Unknown (')
    }
    return $Value
}

function Get-ActionName {
    param([string]$Name)
    if ($English -and $ActionNames.Contains($Name)) { return $ActionNames[$Name] }
    return $Name
}

# ==========================================================================================
# 0. RILANCIO A 64 BIT (NinjaOne/GPO possono avviare PowerShell a 32 bit)
# ==========================================================================================
if ([Environment]::Is64BitOperatingSystem -and -not [Environment]::Is64BitProcess -and $PSCommandPath) {
    $ps64 = Join-Path $env:WINDIR 'sysnative\WindowsPowerShell\v1.0\powershell.exe'
    if (Test-Path -LiteralPath $ps64) {
        Write-Host (T "PowerShell a 32 bit rilevato: rilancio a 64 bit..." "32-bit PowerShell detected: relaunching in 64-bit...")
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
$WindowsAppId    = '55c92734-d682-4d71-983e-d6ec3f16059f'   # ApplicationID licenze Windows
$C2RRootKey      = 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun'
$C2RConfigKey    = "$C2RRootKey\Configuration"
$C2RToolsDir     = Join-Path $env:CommonProgramFiles 'Microsoft Shared\ClickToRun'
$StateFile       = Join-Path $BaseDir 'stato.json'
$GetHelpUrl      = 'https://aka.ms/SaRA_EnterpriseVersionFiles'   # link ufficiale Microsoft, sempre all'ultima versione
$ChannelGuids    = @{
    '492350f6-3a01-4f97-b9c0-c7c6ddf67d60' = 'Current'
    '64256afe-f5d9-4f86-8936-8840a6a4f5be' = 'CurrentPreview'
    '5440fd1f-7ecb-4221-8110-145efaa6372f' = 'BetaChannel'
    '55336b82-a18d-4dd6-b5f6-9e5095c314a6' = 'MonthlyEnterprise'
    '7ffbc6bf-bc32-4f92-8982-f9dd17fd3114' = 'SemiAnnual'
    'b8f9b850-328d-4355-9145-c59439a0c4cf' = 'SemiAnnualPreview'
    'f2e724c1-748f-4b47-8fb8-8e0d210e9208' = 'PerpetualVL2019'
    '5030841d-c919-4594-8d2d-84ae4f96e58e' = 'PerpetualVL2021'
    '7983bac0-e531-40cf-be00-fd24fe66619c' = 'PerpetualVL2024'
}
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
    $line = '[{0}] [{1,-6}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), (Get-Shown $Level), $Message
    # Write-Host: in NinjaOne finisce nell'output dell'attivita'; non inquina i valori di ritorno delle funzioni.
    Write-Host $line
    if ($script:LogReady) {
        try { Add-Content -LiteralPath $LogFile -Value $line -Encoding UTF8 } catch { $script:LogReady = $false }
    }
}

function Write-Block {
    param([Parameter(Mandatory = $true)][AllowNull()]$InputObject)
    if ($null -eq $InputObject) { return }
    $shown = [ordered]@{}
    foreach ($p in $InputObject.PSObject.Properties) { $shown[(Get-Shown $p.Name)] = $(if ($p.Value -is [string]) { Get-Shown $p.Value } else { $p.Value }) }
    $text = ([pscustomobject]$shown | Format-List | Out-String -Width 200).Trim()
    foreach ($l in ($text -split "`r?`n")) { Write-Log "    $l" }
}

function Stop-Script {
    param([int]$Code, [string]$Message)
    if ($Message) {
        if ($Code -eq 0) { Write-Log $Message 'OK' }
        elseif ($Code -eq 3010) { Write-Log $Message 'WARN' }
        else { Write-Log $Message 'ERRORE' }
    }
    Write-Log (T "=== FINE $ScriptName v$ScriptVersion - codice di uscita $Code ===" "=== END $ScriptName v$ScriptVersion - exit code $Code ===") 'STEP'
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

function Protect-BaseDir {
    # Da questa cartella si avviano eseguibili come SYSTEM: gli utenti normali possono leggerla ma non scriverci
    # (per impostazione predefinita in ProgramData chiunque puo' creare file).
    try {
        $acl = New-Object System.Security.AccessControl.DirectorySecurity
        $acl.SetAccessRuleProtection($true, $false)
        $acl.SetOwner((New-Object System.Security.Principal.SecurityIdentifier('S-1-5-32-544')))
        foreach ($rule in @(@('S-1-5-18', 'FullControl'), @('S-1-5-32-544', 'FullControl'), @('S-1-5-32-545', 'ReadAndExecute'))) {
            $sid = New-Object System.Security.Principal.SecurityIdentifier($rule[0])
            $acl.AddAccessRule((New-Object System.Security.AccessControl.FileSystemAccessRule($sid, $rule[1], 'ContainerInherit,ObjectInherit', 'None', 'Allow')))
        }
        (Get-Item -LiteralPath $BaseDir -Force).SetAccessControl($acl)
    }
    catch { Write-Log (T "Permessi di $BaseDir non aggiornati (non critico): $($_.Exception.Message)" "Permissions of $BaseDir not updated (not critical): $($_.Exception.Message)") 'WARN' }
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
        default { throw (T "Valore non valido per '$EnvName': '$envValue' (atteso true/false)." "Invalid value for '$EnvName': '$envValue' (expected true/false).") }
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
    if ([string]::IsNullOrWhiteSpace($Key) -or $Key.Length -lt 5) { return (T '(nessuna)' '(none)') }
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
        if ($cs.UserName) { $info.UtenteConnesso = $cs.UserName } else { $info.UtenteConnesso = (T '(nessuna sessione interattiva)' '(no interactive session)') }
        $info.ProprietarioReg = $cs.PrimaryOwnerName
        $info.Produttore      = $cs.Manufacturer
        $info.Modello         = $cs.Model
    } catch { Write-Log (T "Win32_ComputerSystem non leggibile: $($_.Exception.Message)" "Win32_ComputerSystem not readable: $($_.Exception.Message)") 'WARN' }
    try {
        $info.SerialeBIOS = (Get-CimInstance -ClassName Win32_BIOS).SerialNumber
    } catch { Write-Log (T "Win32_BIOS non leggibile: $($_.Exception.Message)" "Win32_BIOS not readable: $($_.Exception.Message)") 'WARN' }
    try {
        $os = Get-CimInstance -ClassName Win32_OperatingSystem
        $info.SistemaOperativo = "$($os.Caption) $($os.Version) ($($os.OSArchitecture))"
    } catch { Write-Log (T "Win32_OperatingSystem non leggibile: $($_.Exception.Message)" "Win32_OperatingSystem not readable: $($_.Exception.Message)") 'WARN' }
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
    } catch { Write-Log (T "Scheda di rete non leggibile: $($_.Exception.Message)" "Network adapter not readable: $($_.Exception.Message)") 'WARN' }
    return [pscustomobject]$info
}

function Get-OfficeC2R {
    if (-not (Test-Path -LiteralPath $C2RConfigKey)) { return $null }
    $ids = Get-RegValue $C2RConfigKey 'ProductReleaseIds'
    $installPath = Get-RegValue 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun' 'InstallPath'
    $productList = @()
    if ($ids) { $productList = @(([string]$ids).Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
    # Canale: prima quello impostato (UpdateChannel), poi quello di origine (CDNBaseUrl)
    $canale = ''
    foreach ($u in @((Get-RegValue $C2RConfigKey 'UpdateChannel'), (Get-RegValue $C2RConfigKey 'CDNBaseUrl'))) {
        if (-not $canale -and [string]$u -match '([0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12})') {
            $canale = [string]$ChannelGuids[$Matches[1].ToLowerInvariant()]
        }
    }
    $excluded = @()
    foreach ($prod in $productList) {
        $raw = [string](Get-RegValue $C2RConfigKey "$prod.ExcludedApps")
        foreach ($a in ($raw -split ',' | Where-Object { $_.Trim() })) { $excluded += [pscustomobject]@{ Prodotto = $prod; App = $a.Trim() } }
    }
    return [pscustomobject]@{
        Prodotti        = $productList
        Piattaforma     = Get-RegValue $C2RConfigKey 'Platform'
        Versione        = Get-RegValue $C2RConfigKey 'VersionToReport'
        CanaleUpdate    = Get-RegValue $C2RConfigKey 'UpdateChannel'
        CDNBaseUrl      = Get-RegValue $C2RConfigKey 'CDNBaseUrl'
        PercorsoInstall = $installPath
        Canale              = $canale
        AggiornamentiAttivi = ([string](Get-RegValue $C2RConfigKey 'UpdatesEnabled') -ine 'False')
        VersioneBloccata    = [string](Get-RegValue $C2RConfigKey 'UpdateToVersion')
        AppEscluse          = $excluded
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
    if ($ids.Count -eq 1) { Write-Log (T "Prodotto rilevato dalla licenza: $($ids[0])" "Product detected from the license: $($ids[0])") 'OK'; return $ids[0] }
    if ($ids.Count -gt 1) { Write-Log (T "Piu' licenze Office presenti ($($ids -join ', ')): impossibile scegliere da sola." "Several Office licenses found ($($ids -join ', ')): cannot choose one automatically.") 'WARN'; return $null }
    $licensed = Get-LicensedProduct (Get-OfficeC2R)
    if ($licensed.Count -eq 1) { Write-Log (T "Prodotto rilevato dall'installazione: $($licensed[0])" "Product detected from the installation: $($licensed[0])") 'OK'; return $licensed[0] }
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
    if (-not (Test-Path -LiteralPath $cscript)) { throw (T 'cscript.exe non presente (VBScript rimosso o disabilitato).' 'cscript.exe not present (VBScript removed or disabled).') }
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
        Write-Log (T "Ripiego ospp.vbs non utilizzabile: $($_.Exception.Message)" "ospp.vbs fallback not usable: $($_.Exception.Message)") 'WARN'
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
    if ($Simula) { Write-Log (T "[SIMULAZIONE] Scriverei nel Custom Field '$Name': $Value" "[DRY RUN] Would write to the Custom Field '$Name': $Value") 'SIM'; return }
    try {
        if (Get-Command -Name 'Ninja-Property-Set' -ErrorAction SilentlyContinue) {
            Ninja-Property-Set $Name $Value | Out-Null
            Write-Log (T "Custom Field NinjaOne '$Name' aggiornato." "NinjaOne Custom Field '$Name' updated.") 'OK'
        }
        else {
            Write-Log (T "Cmdlet NinjaOne non disponibile (script non eseguito dall'agente NinjaOne?): Custom Field non aggiornato." "NinjaOne cmdlet not available (script not run by the NinjaOne agent?): Custom Field not updated.") 'WARN'
        }
    }
    catch { Write-Log (T "Impossibile aggiornare il Custom Field '$Name': $($_.Exception.Message)" "Could not update the Custom Field '$Name': $($_.Exception.Message)") 'WARN' }
}

# ==========================================================================================
# 3. OFFICE DEPLOYMENT TOOL
# ==========================================================================================
function Test-MicrosoftSignature {
    param([string]$Path, [long]$MinimumBytes = 100KB)
    if (-not (Test-Path -LiteralPath $Path)) { return $false }
    if ((Get-Item -LiteralPath $Path).Length -lt $MinimumBytes) { return $false }
    $sig = Get-AuthenticodeSignature -FilePath $Path
    if ($sig.Status -ne [System.Management.Automation.SignatureStatus]::Valid) {
        Write-Log (T "Firma non valida su '$Path' (stato: $($sig.Status))." "Invalid signature on '$Path' (status: $($sig.Status)).") 'WARN'
        return $false
    }
    if ($sig.SignerCertificate.Subject -notmatch 'O=Microsoft Corporation') {
        Write-Log (T "File firmato da un soggetto inatteso: $($sig.SignerCertificate.Subject)" "File signed by an unexpected party: $($sig.SignerCertificate.Subject)") 'WARN'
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
        Write-Log (T "Estrazione ODT fallita (exit $($p.ExitCode))." "ODT extraction failed (exit $($p.ExitCode)).") 'WARN'
        return $null
    }
    return $setup
}

function Get-OdtSetup {
    $null = New-Item -ItemType Directory -Path $WorkDir -Force
    if ($OfflineRoot -and $Action -ne 'PreparaOffline') {
        # Prima si copia e poi si verifica la firma: nella cartella condivisa il file potrebbe cambiare nel frattempo
        $packaged = Join-Path $OfflineRoot 'setup.exe'
        if (Test-Path -LiteralPath $packaged) {
            $setup = Join-Path $WorkDir 'setup.exe'
            Copy-Item -LiteralPath $packaged -Destination $setup -Force
            if (Test-MicrosoftSignature -Path $setup) { Write-Log (T 'Uso ODT del pacchetto offline (firma verificata).' 'Using the ODT from the offline package (signature verified).') 'OK'; return $setup }
            Remove-Item -LiteralPath $setup -Force
        }
    }
    $sources = New-Object System.Collections.Generic.List[object]

    if ($OdtUrlCustom) { $sources.Add(@{ Nome = (T 'URL personalizzato (urlOdt)' 'Custom URL (urlOdt)'); Url = $OdtUrlCustom; Pagina = $false }) }
    $sources.Add(@{ Nome = (T 'Pagina ufficiale Microsoft Download Center' 'Official Microsoft Download Center page'); Url = $OdtPageUrl; Pagina = $true })
    $sources.Add(@{ Nome = (T 'Office CDN (setup.exe diretto)' 'Office CDN (direct setup.exe)'); Url = $OdtCdnSetupUrl; Pagina = $false })
    $sources.Add(@{ Nome = (T 'Link di riserva storico' 'Older fallback link'); Url = $OdtLegacyUrl; Pagina = $false })

    foreach ($s in $sources) {
        Write-Log (T "ODT - tentativo: $($s.Nome)" "ODT - trying: $($s.Nome)") 'STEP'
        try {
            $url = $s.Url
            if ($s.Pagina) {
                $page = Invoke-WebRequest -Uri $url -UseBasicParsing -TimeoutSec 60 `
                    -UserAgent ([Microsoft.PowerShell.Commands.PSUserAgent]::Chrome) -ErrorAction Stop
                $rx = 'https:(?:\\?/){2}download\.microsoft\.com(?:\\?/)download(?:\\?/)[^"''\s<>]+?officedeploymenttool_[0-9\-]+\.exe'
                $m = [regex]::Match($page.Content, $rx)
                if (-not $m.Success) { Write-Log (T 'Link non trovato nella pagina (struttura cambiata o pagina anti-bot).' 'Link not found in the page (layout changed or anti-bot page).') 'WARN'; continue }
                $url = $m.Value -replace '\\/', '/'
                Write-Log (T "Link estratto: $url" "Extracted link: $url")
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
                } catch { Write-Log (T "Cache ODT non aggiornata: $($_.Exception.Message)" "ODT cache not updated: $($_.Exception.Message)") 'WARN' }
                $ver = (Get-Item -LiteralPath $setup).VersionInfo.FileVersion
                Write-Log (T "ODT pronto (setup.exe versione $ver)." "ODT ready (setup.exe version $ver).") 'OK'
                return $setup
            }
        }
        catch {
            Write-Log (T "Fonte non disponibile: $($_.Exception.Message)" "Source not available: $($_.Exception.Message)") 'WARN'
        }
    }

    # Ultimo ripiego: copia in cache di un'esecuzione precedente riuscita
    $cached = Join-Path $CacheDir 'setup.exe'
    if (Test-MicrosoftSignature -Path $cached) {
        $setup = Join-Path $WorkDir 'setup.exe'
        Copy-Item -LiteralPath $cached -Destination $setup -Force
        Write-Log (T "Uso l'ODT in cache locale (versione $((Get-Item -LiteralPath $setup).VersionInfo.FileVersion))." "Using the locally cached ODT (version $((Get-Item -LiteralPath $setup).VersionInfo.FileVersion)).") 'WARN'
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
        Write-Log (T "Lingua '$Language' convertita in '$osLang' (lingua di Windows) per la copia locale." "Language '$Language' converted to '$osLang' (Windows language) for the local copy.")
        return $osLang
    }
    return $Language.ToLowerInvariant()
}

function Get-SourceDir {
    param([string]$Lang)
    $root = if ($OfflineRoot) { $OfflineRoot } else { $SourceRoot }
    return Join-Path $root ('{0}_{1}_x{2}_{3}' -f $Product, $Channel, $Arch, $Lang)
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
    # I pacchetti offline appartengono a chi li ha preparati: si eliminano solo le copie temporanee
    if ($Dir -and $Dir.StartsWith("$SourceRoot\", [StringComparison]::OrdinalIgnoreCase) -and (Test-Path -LiteralPath $Dir)) {
        Remove-Item -LiteralPath $Dir -Recurse -Force -ErrorAction SilentlyContinue
        Write-Log (T "Copia locale di Office eliminata: $Dir" "Local copy of Office deleted: $Dir")
    }
}

function Invoke-OfficeDownload {
    # Scarica il nuovo Office in una cartella locale PRIMA di toccare l'installazione esistente.
    # Con -Refresh si aggiorna una copia esistente: ODT scarica solo i file mancanti.
    param([string]$SetupPath, [string]$SourceDir, [string]$Lang, [switch]$Refresh)
    if (-not $Refresh -and (Test-SourceComplete -Dir $SourceDir)) {
        Write-Log (T "Copia locale gia' presente e completa: $SourceDir (nessun nuovo download)." "Complete local copy already present: $SourceDir (nothing to download).") 'OK'
        return $true
    }
    if (-not $Refresh -and (Test-Path -LiteralPath $SourceDir)) { Remove-Item -LiteralPath $SourceDir -Recurse -Force -ErrorAction SilentlyContinue }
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
    Write-Log (T "Download di $Product in $SourceDir (diversi GB, puo' richiedere 10-40 minuti)..." "Downloading $Product to $SourceDir (several GB, may take 10-40 minutes)...") 'STEP'
    $code = Invoke-Odt -SetupPath $SetupPath -ConfigPath $cfg -Mode 'download'
    Write-Log (T "Download ODT terminato con exit code $code." "ODT download finished with exit code $code.")
    if ($code -ne 0) { Save-OdtLogs; return $false }
    Set-Content -LiteralPath (Join-Path $SourceDir 'download.ok') -Value "$Product $Channel x$Arch $Lang $(Get-Date -Format s)" -Encoding ASCII
    if (-not (Test-SourceComplete -Dir $SourceDir)) {
        Remove-Item -LiteralPath (Join-Path $SourceDir 'download.ok') -Force -ErrorAction SilentlyContinue
        Write-Log (T 'Download terminato ma la copia locale risulta incompleta.' 'Download finished but the local copy is incomplete.') 'ERRORE'
        Save-OdtLogs
        return $false
    }
    Write-Log (T 'Copia locale di Office scaricata e verificata.' 'Local copy of Office downloaded and verified.') 'OK'
    return $true
}

function Get-MissingPackageText {
    param([string]$Dir)
    $ready = @(Get-ChildItem -LiteralPath $OfflineRoot -Directory -ErrorAction SilentlyContinue | Where-Object { Test-SourceComplete -Dir $_.FullName } | ForEach-Object { $_.Name })
    return (T "Pacchetto offline mancante o incompleto: $Dir. Pacchetti pronti: $(if ($ready.Count) { $ready -join ', ' } else { 'nessuno' }). Preparalo con PreparaOffline e le stesse scelte. Nulla e' stato modificato." "Offline package missing or incomplete: $Dir. Packages ready: $(if ($ready.Count) { $ready -join ', ' } else { 'none' }). Prepare it with PrepareOffline and the same choices. Nothing was changed.")
}

function Invoke-PrepareOffline {
    Write-Log (T '--- PREPARAZIONE PACCHETTO OFFLINE ---' '--- PREPARING OFFLINE PACKAGE ---') 'STEP'
    if (-not $OfflineRoot) { Stop-Script 3 (T "Specifica 'cartellaOffline', es. D:/Office oppure //server/office." "Set 'cartellaOffline', e.g. D:/Office or //server/office.") }
    $lang = Get-DownloadLanguage
    $dir = Get-SourceDir -Lang $lang
    Write-Log (T "Pacchetto: $Product, canale $Channel, $Arch bit, lingua $lang -> $dir" "Package: $Product, channel $Channel, $Arch bit, language $lang -> $dir")
    if ($OfflineRoot -match '^[A-Za-z]:') {
        $drive = New-Object IO.DriveInfo($OfflineRoot.Substring(0, 1))
        if (-not $drive.IsReady) { Stop-Script 3 (T "L'unita' $($drive.Name) non e' disponibile. Le unita' di rete mappate non si vedono come amministratore: usa //server/cartella." "Drive $($drive.Name) is not available. Mapped network drives are not visible to administrators: use //server/folder.") }
        $freeGb = [math]::Round($drive.AvailableFreeSpace / 1GB, 1)
        if ($freeGb -lt 6) { Stop-Script 9 (T "Spazio libero insufficiente su $($drive.Name) $freeGb GB (minimo 6 GB)." "Not enough free space on $($drive.Name) $freeGb GB (at least 6 GB needed).") }
    }
    if ($Simula) { Write-Log (T '[SIMULAZIONE] Scaricherei il pacchetto. Nulla viene installato su questo PC.' '[DRY RUN] Would download the package. Nothing gets installed on this PC.') 'SIM'; return }
    try { $null = New-Item -ItemType Directory -Path $OfflineRoot -Force -ErrorAction Stop }
    catch { Stop-Script 3 (T "Cartella $OfflineRoot non utilizzabile: $($_.Exception.Message)" "Folder $OfflineRoot not usable: $($_.Exception.Message)") }
    $setup = Get-OdtSetup
    if (-not $setup) { Stop-Script 4 (T 'Impossibile ottenere un Office Deployment Tool valido e firmato. Imposta la variabile urlOdt con un link aggiornato.' 'Could not get a valid, signed Office Deployment Tool. Set the urlOdt variable to an up-to-date link.') }
    if (-not (Invoke-OfficeDownload -SetupPath $setup -SourceDir $dir -Lang $lang -Refresh)) { Remove-WorkDir; Stop-Script 5 (T "Download non riuscito. Rilancia l'azione: riprende dai file mancanti." "Download failed. Run the action again: it resumes from the missing files.") }
    Copy-Item -LiteralPath $setup -Destination (Join-Path $OfflineRoot 'setup.exe') -Force
    Remove-WorkDir
    $size = [math]::Round((Get-ChildItem -LiteralPath $dir -Recurse -File | Measure-Object -Property Length -Sum).Sum / 1GB, 1)
    Write-Log (T "Pacchetto pronto in $dir ($size GB). Sugli altri PC usa Installa o Migra con la stessa cartellaOffline e le stesse scelte." "Package ready in $dir ($size GB). On the other PCs use Install or Migrate with the same cartellaOffline and the same choices.") 'OK'
}

function Save-OdtLogs {
    # Conserva i log ODT nella cartella Logs prima della pulizia
    try {
        $dest = Join-Path $LogDir "ODT_$RunStamp"
        $logs = @(Get-ChildItem -LiteralPath $WorkDir -Filter '*.log' -File -ErrorAction SilentlyContinue)
        if ($logs.Count -gt 0) {
            $null = New-Item -ItemType Directory -Path $dest -Force
            $logs | Copy-Item -Destination $dest -Force
            Write-Log (T "Log ODT salvati in: $dest" "ODT logs saved in: $dest")
        }
    } catch { Write-Log (T "Impossibile salvare i log ODT: $($_.Exception.Message)" "Could not save the ODT logs: $($_.Exception.Message)") 'WARN' }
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
        Write-Log (T "App Office aperte ($($running -join ', ')): verranno chiuse forzatamente (FORCEAPPSHUTDOWN)." "Office apps open ($($running -join ', ')): they will be force-closed (FORCEAPPSHUTDOWN).") 'WARN'
        return $true
    }
    Write-Log (T "App Office aperte: $($running -join ', '). Abilita 'chiudiAppOffice' o riprova quando l'utente le ha chiuse." "Office apps open: $($running -join ', '). Enable 'chiudiAppOffice' or try again when the user has closed them.") 'ERRORE'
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
        Write-Log (T "Istantanea licenze salvata: $path" "License snapshot saved: $path")
        Get-ChildItem -LiteralPath $dir -Filter 'Licenze_*.json' -File -ErrorAction SilentlyContinue |
            Sort-Object LastWriteTime -Descending | Select-Object -Skip 100 | Remove-Item -Force -ErrorAction SilentlyContinue
    }
    catch { Write-Log (T "Istantanea licenze non salvata (non critico): $($_.Exception.Message)" "License snapshot not saved (not critical): $($_.Exception.Message)") 'WARN' }
}

function Assert-OperatingConditions {
    # Condizioni per operazioni lunghe (disinstallazione/installazione): alimentazione e aggiornamenti Office.
    try {
        $bat = @(Get-CimInstance -ClassName Win32_Battery -ErrorAction Stop)
        $onBattery = @($bat | Where-Object { $_.BatteryStatus -eq 1 })
        if ($onBattery.Count -gt 0) {
            $charge = ($onBattery | Select-Object -First 1).EstimatedChargeRemaining
            Stop-Script 13 (T "PC alimentato a batteria (carica $charge%): collega l'alimentatore e riprova. Un'interruzione a meta' lascerebbe Office danneggiato. Nulla e' stato modificato." "PC running on battery (charge $charge%): plug in the power supply and try again. An interruption halfway would leave Office broken. Nothing was changed.")
        }
    } catch { Write-Log (T "Stato batteria non leggibile (non critico): $($_.Exception.Message)" "Battery status not readable (not critical): $($_.Exception.Message)") 'WARN' }

    $deadline = (Get-Date).AddMinutes(10)
    $warned = $false
    while (@(Get-Process -Name 'OfficeC2RClient' -ErrorAction SilentlyContinue).Count -gt 0) {
        if ((Get-Date) -gt $deadline) {
            Stop-Script 14 (T "Un aggiornamento/riparazione di Office e' in corso da oltre 10 minuti. Riprova piu' tardi. Nulla e' stato modificato." "An Office update/repair has been running for over 10 minutes. Try again later. Nothing was changed.")
        }
        if (-not $warned) { Write-Log (T "Aggiornamento di Office in corso (OfficeC2RClient): attendo che termini (max 10 minuti)..." "Office update in progress (OfficeC2RClient): waiting for it to finish (max 10 minutes)...") 'WARN'; $warned = $true }
        Start-Sleep -Seconds 30
    }
}

function Write-LicenseRemovalWarning {
    param([object[]]$Targets)
    $installedList = Get-LicensedProduct (Get-OfficeC2R)
    $installedFamilies = @($installedList | ForEach-Object { Get-ProductFamily $_ })
    foreach ($t in $Targets) {
        switch ($t.Tipo) {
            'Volume MAK'  { Write-Log (T "Chiave $($t.Ultime5) e' MAK: per riattivare servira' la chiave completa e verra' consumata un'altra attivazione MAK." "Key $($t.Ultime5) is a MAK: reactivating will need the full key and will use up another MAK activation.") 'WARN' }
            'Volume KMS'  { Write-Log (T "Chiave $($t.Ultime5) e' una chiave client KMS (pubblica): si reinstalla senza costi." "Key $($t.Ultime5) is a KMS client key (public): it can be reinstalled at no cost.") }
            'Retail'      { Write-Log (T "Chiave $($t.Ultime5) e' Retail: dal PC si leggono solo gli ultimi 5 caratteri. Assicurati di avere la chiave completa o l'account Microsoft associato." "Key $($t.Ultime5) is Retail: only the last 5 characters can be read from the PC. Make sure you have the full key or the associated Microsoft account.") 'WARN' }
            'Abbonamento' { Write-Log (T "Chiave $($t.Ultime5) e' in abbonamento: si riattiva con l'accesso dell'utente a Microsoft 365." "Key $($t.Ultime5) is a subscription: it reactivates when the user signs in to Microsoft 365.") }
            default       { Write-Log (T "Chiave $($t.Ultime5): tipo di licenza '$($t.Tipo)'." "Key $($t.Ultime5): license type '$(Get-Shown $t.Tipo)'.") 'WARN' }
        }
        if ($t.Nome -match 'Office\s?(\d{2})') {
            $lf = '20' + $Matches[1]
            $match = @($installedFamilies | Where-Object { $_ -eq $lf -or ($lf -eq '2016' -and $_ -eq 'M365') })
            if ($match.Count -gt 0) { Write-Log (T "Il prodotto Office $lf a cui appartiene la chiave $($t.Ultime5) e' ancora installato: restera' senza licenza." "The Office $lf product that key $($t.Ultime5) belongs to is still installed: it will be left without a license.") 'WARN' }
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
        if ($m.Count -eq 0) { Write-Log (T "La chiave fornita (...$k5) non risulta installata: verifica che corrisponda al prodotto $Product." "The key provided (...$k5) does not appear as installed: check that it matches product $Product.") 'WARN' }
        elseif ($m[0].Stato -ne 'Attivato') { Write-Log (T "Chiave ...$k5 installata, stato: $($m[0].Stato). L'attivazione puo' completarsi al primo avvio o quando il PC e' online." "Key ...$k5 installed, status: $(Get-Shown $m[0].Stato). Activation may complete at first launch or when the PC is online.") 'WARN' }
        else { Write-Log (T "Chiave ...$k5 installata e attivata." "Key ...$k5 installed and activated.") 'OK' }
    }
    elseif ($Product -match 'Volume$') {
        $vol = @($lic | Where-Object { $_.Tipo -like 'Volume*' })
        if ($vol.Count -gt 0) { foreach ($v in $vol) { Write-Log (T "Licenza volume: $($v.Nome) - ...$($v.Ultime5) - $($v.Stato)" "Volume license: $($v.Nome) - ...$($v.Ultime5) - $(Get-Shown $v.Stato)") } }
        else { Write-Log (T 'Nessuna licenza volume rilevata: attivazione da completare con il metodo previsto dal contratto (KMS aziendale o MAK).' 'No volume license detected: complete activation with the method set by your agreement (organization KMS or MAK).') 'WARN' }
    }
    else {
        Write-Log (T "Licenza: l'utente attivera' $Product al primo avvio con l'account Microsoft associato alla licenza (o inserendo la chiave)." "License: the user will activate $Product at first launch with the Microsoft account linked to the license (or by entering the key).")
    }
}

function Invoke-Audit {
    Save-OfficeState
    Write-Log (T '--- AUDIT: identikit macchina ---' '--- AUDIT: machine details ---') 'STEP'
    Write-Block (Get-HardwareInfo)

    Write-Log (T '--- AUDIT: installazioni Office ---' '--- AUDIT: Office installations ---') 'STEP'
    $c2r = Get-OfficeC2R
    if ($c2r -and $c2r.Prodotti.Count -gt 0) {
        Write-Log "Click-to-Run: $($c2r.Prodotti -join ', ')" 'OK'
        Write-Block ($c2r | Select-Object Piattaforma, Versione, Canale, AggiornamentiAttivi, VersioneBloccata, CDNBaseUrl, PercorsoInstall)
        $langList = Get-OfficeLanguage
        if ($langList.Count -gt 0) { Write-Log (T "    Lingue: $((@($langList | ForEach-Object { $_.Lingua } | Select-Object -Unique)) -join ', ')" "    Languages: $((@($langList | ForEach-Object { $_.Lingua } | Select-Object -Unique)) -join ', ')") }
    }
    else { Write-Log (T 'Nessun prodotto Office Click-to-Run installato.' 'No Office Click-to-Run product installed.') }

    $msi = Get-OfficeMsi
    if ($msi.Count -gt 0) {
        Write-Log (T "Rilevate installazioni Office/Visio/Project non Click-to-Run (probabile MSI): $($msi.Count)" "Non Click-to-Run Office/Visio/Project installations found (probably MSI): $($msi.Count)") 'WARN'
        foreach ($m in $msi) { Write-Log "    $($m.Nome) $($m.Versione) [$($m.Chiave)]" }
    }

    Write-Log (T '--- AUDIT: licenze Office ---' '--- AUDIT: Office licenses ---') 'STEP'
    $vnextList = Get-VNextLicense
    foreach ($v in $vnextList) {
        $parts = @($v.PSObject.Properties | Where-Object { $_.Name -in @('Product', 'LicenseState', 'Type', 'Email') } | ForEach-Object { $_.Value })
        Write-Log (T "Licenza Microsoft 365 (accesso utente): $($parts -join ' - ')" "Microsoft 365 license (user sign-in): $($parts -join ' - ')") 'OK'
    }
    $lic = Get-OfficeLicense
    if ($lic.Count -eq 0) {
        Write-Log (T 'Nessuna chiave Office installata. Nota: Microsoft 365 con licenza utente/dispositivo (vNext) non usa chiavi e come SYSTEM non e'' visibile.' 'No Office key installed. Note: Microsoft 365 with a user/device license (vNext) does not use keys and is not visible as SYSTEM.')
        Set-NinjaField -Name $CustomField -Value (T "Nessuna chiave Office - $(Get-Date -Format 'yyyy-MM-dd HH:mm')" "No Office key - $(Get-Date -Format 'yyyy-MM-dd HH:mm')")
        return
    }
    $summary = @()
    foreach ($l in $lic) {
        Write-Log (T "Licenza : $($l.Nome)" "License : $($l.Nome)") 'OK'
        Write-Log (T "    Descrizione        : $($l.Descrizione)" "    Description        : $($l.Descrizione)")
        Write-Log (T "    Ultimi 5 caratteri : $($l.Ultime5)" "    Last 5 characters  : $($l.Ultime5)")
        Write-Log (T "    Stato              : $($l.Stato)" "    Status             : $(Get-Shown $l.Stato)")
        Write-Log (T "    Tipo               : $($l.Tipo)" "    Type               : $(Get-Shown $l.Tipo)")
        Write-Log (T "    Fonte              : $($l.Fonte)" "    Source             : $($l.Fonte)")
        if ($l.ProdottoId) { Write-Log (T "    Product ID         : $($l.ProdottoId)  (da usare in prodottoOffice per reinstallare)" "    Product ID         : $($l.ProdottoId)  (use it in prodottoOffice to reinstall)") }
        $short = if ($l.ProdottoId) { $l.ProdottoId } else { ($l.Nome -split ',')[0].Trim() }
        $summary += (T "$short - $($l.Tipo) - $($l.Ultime5) - $($l.Stato)" "$short - $(Get-Shown $l.Tipo) - $($l.Ultime5) - $(Get-Shown $l.Stato)")
    }
    # Coerenza tra prodotto installato e licenza (es. ProPlus2021Volume installato con chiave Retail: non si attiva)
    $installedIds = Get-LicensedProduct $c2r
    foreach ($l in $lic) {
        if (-not $l.ProdottoId) { continue }
        $sameFamily = @($installedIds | Where-Object { (Get-ProductFamily $_) -eq (Get-ProductFamily $l.ProdottoId) })
        if ($sameFamily.Count -gt 0 -and -not ($installedIds -contains $l.ProdottoId)) {
            Write-Log (T "INCOERENZA: licenza $($l.ProdottoId) ma installato $($sameFamily -join ', '). Il prodotto installato potrebbe non attivarsi con questa licenza." "MISMATCH: license $($l.ProdottoId) but $($sameFamily -join ', ') is installed. The installed product may not activate with this license.") 'WARN'
        }
    }
    $eos = @($lic | Where-Object { (Get-LicenseFamily $_.Nome) -in @('2016', '2019', '2021') -and $_.Tipo -ne 'Abbonamento' })
    if ($eos.Count -gt 0) {
        Write-Log (T 'Nota: licenze Office 2016/2019/2021 fuori supporto Microsoft (niente piu'' aggiornamenti di sicurezza). Restano valide e utilizzabili: conserva le chiavi complete.' 'Note: Office 2016/2019/2021 licenses are out of Microsoft support (no more security updates). They remain valid and usable: keep the full keys.') 'WARN'
    }
    Write-Log (T 'Usa gli ultimi 5 caratteri per identificare la licenza nel tuo registro acquisti o nell''account Microsoft.' 'Use the last 5 characters to find the license in your purchase records or in your Microsoft account.')
    Set-NinjaField -Name $CustomField -Value (($summary -join ' / ') + " - $(Get-Date -Format 'yyyy-MM-dd HH:mm')")
}

function Remove-OfficeKeyTarget {
    param([object[]]$Targets)
    Write-LicenseRemovalWarning -Targets $Targets
    if (-not $Simula) { Save-LicenseSnapshot -Reason 'PrimaRimozioneChiave' }
    $ospp = $null
    foreach ($t in $Targets) {
        Write-Log (T "Rimozione chiave $($t.Ultime5) [$($t.Nome)] tramite $($t.Fonte)..." "Removing key $($t.Ultime5) [$($t.Nome)] through $($t.Fonte)...")
        if ($Simula) { Write-Log (T "[SIMULAZIONE] Rimuoverei la chiave $($t.Ultime5)." "[DRY RUN] Would remove key $($t.Ultime5).") 'SIM'; continue }
        try {
            if ($t.Cim) {
                $r = Invoke-CimMethod -InputObject $t.Cim -MethodName UninstallProductKey -ErrorAction Stop
                if ($r -and ($r.PSObject.Properties.Name -contains 'ReturnValue') -and $r.ReturnValue -ne 0) {
                    throw (T "UninstallProductKey ha restituito $($r.ReturnValue)" "UninstallProductKey returned $($r.ReturnValue)")
                }
            }
            else {
                if (-not $ospp) { $ospp = Get-OsppPath }
                $out = Invoke-Ospp -OsppPath $ospp -Arguments "/unpkey:$($t.Ultime5)"
                foreach ($o in $out) { if ($o.Trim()) { Write-Log "    ospp: $o" } }
            }
        }
        catch { Write-Log (T "Errore durante la rimozione di $($t.Ultime5): $($_.Exception.Message)" "Error while removing $($t.Ultime5): $($_.Exception.Message)") 'ERRORE' }
    }
    if ($Simula) { return }

    # Aggiorna lo stato del servizio licenze e verifica
    try {
        $svc = Get-CimInstance -ClassName SoftwareLicensingService -ErrorAction Stop
        $null = Invoke-CimMethod -InputObject $svc -MethodName RefreshLicenseStatus -ErrorAction Stop
    } catch { Write-Log (T "RefreshLicenseStatus non riuscito (non critico): $($_.Exception.Message)" "RefreshLicenseStatus failed (not critical): $($_.Exception.Message)") 'WARN' }
    Start-Sleep -Seconds 3

    $after = Get-OfficeLicense
    $still = @($after | Where-Object { $k = $_.Ultime5; @($Targets | Where-Object { $_.Ultime5 -ieq $k }).Count -gt 0 })
    if ($still.Count -gt 0) {
        Stop-Script 11 (T "Verifica fallita: chiavi ancora presenti: $((@($still | ForEach-Object { $_.Ultime5 })) -join ', ')." "Verification failed: keys still present: $((@($still | ForEach-Object { $_.Ultime5 })) -join ', ').")
    }
    Write-Log (T "Chiave/i rimossa/e e verificata/e: $((@($Targets | ForEach-Object { $_.Ultime5 })) -join ', ')." "Key(s) removed and verified: $((@($Targets | ForEach-Object { $_.Ultime5 })) -join ', ').") 'OK'
}

function Invoke-RemoveKey {
    Write-Log (T '--- RIMOZIONE CHIAVE OFFICE ---' '--- REMOVING OFFICE KEY ---') 'STEP'
    if ([string]::IsNullOrWhiteSpace($Last5)) { Stop-Script 3 (T "Specifica 'ultimeCinqueCifre' (5 caratteri) oppure TUTTE." "Set 'ultimeCinqueCifre' (5 characters) or ALL.") }
    $all = ($Last5 -ieq 'TUTTE')
    if (-not $all -and $Last5 -notmatch '^[A-Za-z0-9]{5}$') { Stop-Script 3 (T "Valore 'ultimeCinqueCifre' non valido: '$Last5' (servono 5 caratteri alfanumerici o TUTTE)." "Invalid 'ultimeCinqueCifre' value: '$Last5' (5 alphanumeric characters or ALL needed).") }

    $lic = Get-OfficeLicense
    if ($lic.Count -eq 0) {
        Write-Log (T 'Nessuna chiave Office presente sul PC: niente da rimuovere.' 'No Office key on this PC: nothing to remove.') 'OK'
        return
    }
    if ($all) { $targets = @($lic) } else { $targets = @($lic | Where-Object { $_.Ultime5 -ieq $Last5 }) }
    if ($targets.Count -eq 0) {
        Write-Log (T "Chiavi Office presenti: $((@($lic | ForEach-Object { $_.Ultime5 })) -join ', ')" "Office keys present: $((@($lic | ForEach-Object { $_.Ultime5 })) -join ', ')")
        Stop-Script 10 (T "La chiave '$Last5' non e' installata su questo PC. Verifica i 5 caratteri (vedi elenco sopra)." "Key '$Last5' is not installed on this PC. Check the 5 characters (see the list above).")
    }

    Remove-OfficeKeyTarget -Targets $targets
    Write-Log (T 'Nota: la rimozione locale non notifica Microsoft. Per le licenze retail legate a un account Microsoft, la disponibilita'' su un altro PC dipende dalle regole di attivazione Microsoft.' 'Note: removing the key locally does not notify Microsoft. For retail licenses linked to a Microsoft account, use on another PC depends on Microsoft''s activation rules.')
}

function Invoke-Uninstall {
    param([string]$SetupPath)
    Write-Log (T '--- DISINSTALLAZIONE OFFICE CLICK-TO-RUN ---' '--- UNINSTALLING OFFICE CLICK-TO-RUN ---') 'STEP'
    $c2r = Get-OfficeC2R
    $msi = Get-OfficeMsi
    if ($msi.Count -gt 0) {
        Write-Log (T "Presenti installazioni non Click-to-Run (MSI) che ODT con Remove All NON rimuove: $((@($msi | ForEach-Object { $_.Nome })) -join '; ')" "Non Click-to-Run (MSI) installations found, which ODT Remove All does NOT remove: $((@($msi | ForEach-Object { $_.Nome })) -join '; ')") 'WARN'
        Write-Log (T "Per rimuoverle usa l'azione Installa/Migra con 'rimuoviMsi' oppure il Pannello di controllo." "To remove them use Install/Migrate with 'rimuoviMsi', or Control Panel.") 'WARN'
    }
    if (-not $c2r -or $c2r.Prodotti.Count -eq 0) {
        if (Test-OfficeBinariesPresent) { Write-Log (T 'Nessun prodotto C2R registrato ma file di Office ancora presenti: procedo comunque con ODT.' 'No C2R product registered but Office files are still there: going ahead with ODT anyway.') 'WARN' }
        else { Write-Log (T 'Nessun Office Click-to-Run installato: niente da disinstallare.' 'No Office Click-to-Run installed: nothing to uninstall.') 'OK'; return 0 }
    }
    else {
        Write-Log (T "Prodotti da rimuovere: $($c2r.Prodotti -join ', ')" "Products to remove: $($c2r.Prodotti -join ', ')")
        $licensedNow = Get-LicensedProduct $c2r
        $extra = @($licensedNow | Where-Object { $_ -match '^(Visio|Project)' })
        if ($extra.Count -gt 0) { Write-Log (T "ATTENZIONE: verranno rimossi anche $($extra -join ', '), che hanno una licenza separata." "WARNING: $($extra -join ', ') will also be removed, and they have a separate license.") 'WARN' }
    }

    if (-not (Test-OfficeAppsClosed)) { Stop-Script 8 (T 'Disinstallazione annullata per non far perdere dati all''utente.' 'Uninstall cancelled to avoid losing the user''s data.') }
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
        Write-Log (T '[SIMULAZIONE] Eseguirei ODT con questa configurazione:' '[DRY RUN] Would run ODT with this configuration:') 'SIM'
        foreach ($l in ($xml -split "`r?`n")) { Write-Log "    $l" 'SIM' }
        return 0
    }

    $setup = $SetupPath
    if (-not $setup) { $setup = Get-OdtSetup }
    if (-not $setup) { Stop-Script 4 (T 'Impossibile ottenere un Office Deployment Tool valido e firmato. Imposta la variabile urlOdt con un link aggiornato.' 'Could not get a valid, signed Office Deployment Tool. Set the urlOdt variable to an up-to-date link.') }
    $null = New-Item -ItemType Directory -Path $WorkDir -Force
    $cfg = Join-Path $WorkDir 'remove.xml'
    Save-OdtXml -Xml $xml -Path $cfg

    Write-Log (T 'Disinstallazione in corso, attendere...' 'Uninstalling, please wait...') 'STEP'
    $code = Invoke-Odt -SetupPath $setup -ConfigPath $cfg
    Write-Log (T "ODT terminato con exit code $code." "ODT finished with exit code $code.")
    Save-OdtLogs
    if ($code -ne 0 -and $code -ne 3010) {
        Stop-Script 5 (T "Disinstallazione fallita (exit $code). Consulta i log ODT in $LogDir." "Uninstall failed (exit $code). See the ODT logs in $LogDir.")
    }

    Start-Sleep -Seconds 5
    $after = Get-OfficeC2R
    $leftProducts = ($after -and $after.Prodotti.Count -gt 0)
    $leftFiles = Test-OfficeBinariesPresent
    if (-not $SetupPath) { Remove-WorkDir }
    if ($leftProducts) { Stop-Script 6 (T "Prodotti ancora registrati dopo la disinstallazione: $($after.Prodotti -join ', ')." "Products still registered after uninstalling: $($after.Prodotti -join ', ').") }
    if ($leftFiles -or $code -eq 3010) {
        Write-Log (T 'Prodotti rimossi ma alcuni file restano su disco o il setup chiede un riavvio.' 'Products removed, but some files remain on disk or setup asks for a restart.') 'WARN'
        return 3010
    }
    Write-Log (T 'Office Click-to-Run rimosso correttamente.' 'Office Click-to-Run removed successfully.') 'OK'
    return 0
}

function Invoke-Install {
    param([string]$SetupPath, [string]$SourceDir, [string]$InstallLanguage = $Language, [switch]$SkipChecks)
    Write-Log (T '--- INSTALLAZIONE OFFICE ---' '--- INSTALLING OFFICE ---') 'STEP'
    Write-Log (T "Prodotto: $Product | Canale: $Channel | Lingua: $Language | Architettura: $Arch bit | App escluse: $(if ($ExcludeApps.Count) { $ExcludeApps -join ', ' } else { '(nessuna)' }) | Product key: $(Get-MaskedKey $ProductKey)" "Product: $Product | Channel: $Channel | Language: $Language | Architecture: $Arch bit | Excluded apps: $(if ($ExcludeApps.Count) { $ExcludeApps -join ', ' } else { '(none)' }) | Product key: $(Get-MaskedKey $ProductKey)")
    if ($Product -match '2019|2021') {
        Write-Log (T 'ATTENZIONE: Office 2019 (fine supporto 14/10/2025) e Office 2021 (fine supporto 13/10/2026) non ricevono piu'' aggiornamenti di sicurezza.' 'WARNING: Office 2019 (end of support 14 Oct 2025) and Office 2021 (end of support 13 Oct 2026) no longer receive security updates.') 'WARN'
    }

    $c2r = Get-OfficeC2R
    if ($c2r -and ($c2r.Prodotti -contains $Product)) {
        if ($ProductKey) {
            Write-Log (T "$Product risulta gia' installato (versione $($c2r.Versione)): inserisco solo la chiave." "$Product is already installed (version $($c2r.Versione)): only adding the key.") 'OK'
            Invoke-ActivateKey
            return 0
        }
        Write-Log (T "$Product risulta gia' installato (versione $($c2r.Versione)): nessuna azione." "$Product is already installed (version $($c2r.Versione)): nothing to do.") 'OK'
        return 0
    }
    # Protezione licenze: aggiungere un prodotto a un'installazione esistente riconfigura TUTTI i prodotti
    # (versione, canale, architettura). Si consente solo se la combinazione e' coerente.
    $existing = Get-LicensedProduct $c2r
    # In Migra (SkipChecks) i controlli sono gia' stati fatti e il vecchio prodotto e' stato appena rimosso
    if ($existing.Count -gt 0 -and -not $SkipChecks) {
        Write-Log (T "Prodotti Click-to-Run gia' presenti: $($existing -join ', ')." "Click-to-Run products already present: $($existing -join ', ').") 'WARN'
        $newFamily = Get-ProductFamily $Product
        $newKind = if ($Product -match 'Volume$') { 'Volume' } else { 'Retail' }
        foreach ($e in $existing) {
            $eFamily = Get-ProductFamily $e
            $eKind = if ($e -match 'Volume$') { 'Volume' } else { 'Retail' }
            # VisioProRetail e ProjectProRetail sono anche i Product ID degli abbonamenti Visio/Project
            $visioProjectOnM365 = ($Product -match '^(Visio|Project)' -and $eFamily -eq 'M365' -and ($newKind -eq 'Volume' -or $newFamily -eq '2016'))
            if ($eFamily -ne $newFamily -and -not $visioProjectOnM365) {
                Stop-Script 12 (T "$Product (versione $newFamily) non puo' essere installato accanto a $e (versione $eFamily): ODT riconfigurerebbe il prodotto esistente e la sua licenza. Usa l'azione Migra per sostituirlo. Nulla e' stato modificato." "$Product (version $newFamily) cannot be installed next to $e (version $eFamily): ODT would reconfigure the existing product and its license. Use Migrate to replace it. Nothing was changed.")
            }
            if ($eKind -ne $newKind -and -not $visioProjectOnM365) {
                Stop-Script 12 (T "$Product ($newKind) non puo' essere installato accanto a $e ($eKind): combinazione Retail/Volume non supportata. Nulla e' stato modificato." "$Product ($newKind) cannot be installed next to $e ($eKind): mixing Retail and Volume is not supported. Nothing was changed.")
            }
        }
        $wantPlatform = if ($Arch -eq '64') { 'x64' } else { 'x86' }
        if ($c2r.Piattaforma -and $c2r.Piattaforma -ne $wantPlatform) {
            if ($ArchExplicit) {
                Stop-Script 12 (T "Office installato a $($c2r.Piattaforma), richiesto ${wantPlatform}: cambiare architettura reinstallerebbe tutti i prodotti. Usa Migra o imposta architettura coerente. Nulla e' stato modificato." "Office installed as $($c2r.Piattaforma), ${wantPlatform} requested: changing architecture would reinstall every product. Use Migrate or set a matching architecture. Nothing was changed.")
            }
            $script:Arch = if ($c2r.Piattaforma -eq 'x86') { '32' } else { '64' }
            Write-Log (T "Architettura non indicata: uso quella gia' installata ($($c2r.Piattaforma))." "Architecture not set: using the installed one ($($c2r.Piattaforma)).") 'OK'
        }
    }
    $msi = Get-OfficeMsi
    if ($msi.Count -gt 0 -and -not $RemoveMsiFlag) {
        Write-Log (T "Presenti Office MSI ($($msi.Count)): possono bloccare l'installazione. Valuta 'rimuoviMsi'." "MSI Office found ($($msi.Count)): it may block the installation. Consider 'rimuoviMsi'.") 'WARN'
    }

    # Se non e' stata passata una copia locale, riusa quella eventualmente lasciata da un Migra interrotto da riavvio
    if (-not $SourceDir) {
        $candidate = Get-SourceDir -Lang (Get-DownloadLanguage)
        if (Test-SourceComplete -Dir $candidate) {
            Write-Log (T "Trovata copia locale completa di $Product`: installo da $candidate senza riscaricare." "Complete local copy of $Product found: installing from $candidate without downloading again.") 'OK'
            $SourceDir = $candidate
            $InstallLanguage = Get-DownloadLanguage
        }
        elseif ($OfflineRoot) { Stop-Script 3 (Get-MissingPackageText $candidate) }
    }

    if (-not $SkipChecks) {
        $freeGb = Get-FreeSpaceGb
        $minGb = if ($SourceDir) { 4 } else { 6 }
        if ($freeGb -lt $minGb) { Stop-Script 9 (T "Spazio libero insufficiente su $($env:SystemDrive): $freeGb GB (minimo consigliato $minGb GB)." "Not enough free space on $($env:SystemDrive) $freeGb GB (recommended minimum $minGb GB).") }
        Write-Log (T "Spazio libero su $($env:SystemDrive): $freeGb GB." "Free space on $($env:SystemDrive) $freeGb GB.")
        if (-not (Test-OfficeAppsClosed)) { Stop-Script 8 (T 'Installazione annullata: chiudere le app Office o abilitare chiudiAppOffice.' 'Installation cancelled: close the Office apps or enable chiudiAppOffice.') }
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
        Write-Log (T '[SIMULAZIONE] Eseguirei ODT con questa configurazione:' '[DRY RUN] Would run ODT with this configuration:') 'SIM'
        foreach ($l in ($xmlForLog -split "`r?`n")) { if ($l.Trim()) { Write-Log "    $l" 'SIM' } }
        return 0
    }

    $setup = $SetupPath
    if (-not $setup) { $setup = Get-OdtSetup }
    if (-not $setup) { Stop-Script 4 (T 'Impossibile ottenere un Office Deployment Tool valido e firmato. Imposta la variabile urlOdt con un link aggiornato.' 'Could not get a valid, signed Office Deployment Tool. Set the urlOdt variable to an up-to-date link.') }
    $null = New-Item -ItemType Directory -Path $WorkDir -Force
    $cfg = Join-Path $WorkDir 'install.xml'
    Save-OdtXml -Xml $xml -Path $cfg
    foreach ($l in ($xmlForLog -split "`r?`n")) { if ($l.Trim()) { Write-Log "    $l" } }

    if ($SourceDir) { Write-Log (T "Installazione dalla copia locale $SourceDir in corso..." "Installing from the local copy $SourceDir...") 'STEP' }
    else { Write-Log (T 'Download e installazione in corso (diversi GB, puo'' richiedere 10-40 minuti)...' 'Downloading and installing (several GB, may take 10-40 minutes)...') 'STEP' }
    $code = Invoke-Odt -SetupPath $setup -ConfigPath $cfg
    Write-Log (T "ODT terminato con exit code $code." "ODT finished with exit code $code.")
    Save-OdtLogs
    # Il file di configurazione puo' contenere la product key: va sempre eliminato.
    Remove-WorkDir

    if ($code -ne 0 -and $code -ne 3010) {
        if ($SourceDir) { Write-Log (T "La copia locale resta in ${SourceDir}: rilanciando Migra (o Installa) verra' riusata." "The local copy stays in ${SourceDir}: it will be reused when you run Migrate (or Install) again.") 'WARN' }
        Stop-Script 5 (T "Installazione fallita (exit $code). Consulta i log ODT in $LogDir." "Installation failed (exit $code). See the ODT logs in $LogDir.")
    }

    Start-Sleep -Seconds 5
    $after = Get-OfficeC2R
    if (-not $after -or -not ($after.Prodotti -contains $Product)) {
        if ($SourceDir) { Write-Log (T "La copia locale resta in ${SourceDir}: rilanciando Migra (o Installa) verra' riusata." "The local copy stays in ${SourceDir}: it will be reused when you run Migrate (or Install) again.") 'WARN' }
        Stop-Script 6 (T "Setup terminato ma $Product non risulta registrato. Consulta i log ODT in $LogDir." "Setup finished but $Product is not registered. See the ODT logs in $LogDir.")
    }
    if ($SourceDir) { Remove-SourceDir -Dir $SourceDir }
    if (-not (Test-OfficeBinariesPresent)) {
        Write-Log (T 'Prodotto registrato ma eseguibili principali non trovati (possibile per prodotti senza Word/Excel, es. Visio/Project).' 'Product registered but main executables not found (possible for products without Word/Excel, e.g. Visio/Project).') 'WARN'
    }
    Write-Log (T "$Product installato (versione $($after.Versione), piattaforma $($after.Piattaforma))." "$Product installed (version $($after.Versione), platform $($after.Piattaforma)).") 'OK'
    Write-PostInstallLicense
    if ($code -eq 3010) { return 3010 }
    return 0
}

function Invoke-Migrate {
    # Ordine pensato per non lasciare mai il PC senza Office per un problema prevedibile:
    #   1. controlli in sola lettura  2. ODT firmato  3. download completo del nuovo Office in locale
    #   4. SOLO ORA: disinstallazione e installazione dalla copia locale, poi rimozione della vecchia chiave.
    Write-Log (T '=== MIGRAZIONE: fase 1/4 - controlli preliminari (nessuna modifica) ===' '=== MIGRATION: step 1/4 - preliminary checks (no changes) ===') 'STEP'
    $c2r = Get-OfficeC2R
    $installed = @()
    if ($c2r) { $installed = @($c2r.Prodotti) }
    $wantPlatform = if ($Arch -eq '64') { 'x64' } else { 'x86' }
    if ($installed.Count -eq 1 -and $installed[0] -ieq $Product) {
        if (-not $c2r.Piattaforma -or $c2r.Piattaforma -eq $wantPlatform -or -not $ArchExplicit) {
            Write-Log (T "$Product ($($c2r.Piattaforma)) e' gia' l'unico prodotto installato: niente da migrare." "$Product ($($c2r.Piattaforma)) is already the only installed product: nothing to migrate.") 'OK'
            return 0
        }
        Write-Log (T "Stesso prodotto $Product, cambio architettura $($c2r.Piattaforma) -> ${wantPlatform}: la licenza verra' mantenuta." "Same product $Product, architecture change $($c2r.Piattaforma) -> ${wantPlatform}: the license will be kept.") 'STEP'
    }
    $licensed = Get-LicensedProduct $c2r
    if ($licensed.Count -gt 1) {
        Stop-Script 12 (T "Sul PC ci sono piu' prodotti con licenza ($($licensed -join ', ')). Migra li rimuoverebbe tutti, comprese licenze separate come Visio/Project. Gestiscili prima singolarmente. Nulla e' stato modificato." "This PC has several licensed products ($($licensed -join ', ')). Migrate would remove them all, including separate licenses such as Visio/Project. Handle them one by one first. Nothing was changed.")
    }
    if ($installed.Count -gt 0) { Write-Log (T "Da sostituire: $($installed -join ', ') -> $Product" "To replace: $($installed -join ', ') -> $Product") }
    else { Write-Log (T "Nessun Office Click-to-Run presente: verra' solo installato $Product." "No Office Click-to-Run found: only $Product will be installed.") 'WARN' }

    # Le chiavi da rimuovere vengono "congelate" adesso: cosi' TUTTE non potra' mai colpire la chiave del nuovo Office.
    $oldKeys = @()
    if ($Last5) {
        if ($Last5 -ine 'TUTTE' -and $Last5 -notmatch '^[A-Za-z0-9]{5}$') { Stop-Script 3 (T "Valore 'ultimeCinqueCifre' non valido: '$Last5'." "Invalid 'ultimeCinqueCifre' value: '$Last5'.") }
        $lic = Get-OfficeLicense
        # Mai rimuovere la chiave della licenza che servira' al prodotto da installare (es. reinstallazione o cambio architettura)
        $keep = @($lic | Where-Object { Test-LicenseBelongsToProduct $_ $Product })
        foreach ($k in $keep) { Write-Log (T "Chiave $($k.Ultime5) mantenuta: appartiene a $Product, che verra' reinstallato." "Key $($k.Ultime5) kept: it belongs to $Product, which will be reinstalled.") 'OK' }
        $removable = @($lic | Where-Object { -not (Test-LicenseBelongsToProduct $_ $Product) })
        if ($Last5 -ieq 'TUTTE') { $oldKeys = @($removable | ForEach-Object { $_.Ultime5 }) }
        elseif (@($removable | Where-Object { $_.Ultime5 -ieq $Last5 }).Count -gt 0) { $oldKeys = @($Last5) }
        elseif (@($keep | Where-Object { $_.Ultime5 -ieq $Last5 }).Count -gt 0) { Write-Log (T "La chiave $Last5 non verra' rimossa." "Key $Last5 will not be removed.") 'WARN' }
        elseif ($lic.Count -gt 0) {
            Write-Log (T "Chiavi Office presenti: $((@($lic | ForEach-Object { $_.Ultime5 })) -join ', ')" "Office keys present: $((@($lic | ForEach-Object { $_.Ultime5 })) -join ', ')")
            Stop-Script 10 (T "La chiave '$Last5' non e' installata su questo PC. Migrazione annullata, nulla e' stato modificato." "Key '$Last5' is not installed on this PC. Migration cancelled, nothing was changed.")
        }
        if ($oldKeys.Count -gt 0) { Write-Log (T "Chiavi da rimuovere a migrazione completata: $($oldKeys -join ', ')" "Keys to remove once the migration is done: $($oldKeys -join ', ')") }
        else { Write-Log (T 'Nessuna chiave Office presente: nulla da rimuovere a fine migrazione.' 'No Office key present: nothing to remove at the end of the migration.') }
    }
    else { Write-Log (T 'ultimeCinqueCifre vuoto: la vecchia chiave non verra'' rimossa.' 'ultimeCinqueCifre is empty: the old key will not be removed.') 'WARN' }

    $freeGb = Get-FreeSpaceGb
    if ($freeGb -lt 10) { Stop-Script 9 (T "Spazio libero insufficiente su $($env:SystemDrive): $freeGb GB (per Migra servono almeno 10 GB: copia locale + installazione). Nulla e' stato modificato." "Not enough free space on $($env:SystemDrive) $freeGb GB (Migrate needs at least 10 GB: local copy + installation). Nothing was changed.") }
    Write-Log (T "Spazio libero su $($env:SystemDrive): $freeGb GB." "Free space on $($env:SystemDrive) $freeGb GB.") 'OK'

    if (-not (Test-OfficeAppsClosed)) { Stop-Script 8 (T 'Migrazione annullata: chiudere le app Office o abilitare chiudiAppOffice. Nulla e'' stato modificato.' 'Migration cancelled: close the Office apps or enable chiudiAppOffice. Nothing was changed.') }
    if (-not $Simula) {
        Assert-OperatingConditions
        Save-LicenseSnapshot -Reason 'PrimaMigrazione'
    }

    $msi = Get-OfficeMsi
    if ($msi.Count -gt 0 -and -not $RemoveMsiFlag) { Write-Log (T "Presenti Office MSI ($($msi.Count)): valuta 'rimuoviMsi'." "MSI Office found ($($msi.Count)): consider 'rimuoviMsi'.") 'WARN' }

    Write-Log (T '=== MIGRAZIONE: fase 2/4 - Office Deployment Tool ===' '=== MIGRATION: step 2/4 - Office Deployment Tool ===') 'STEP'
    $setup = Get-OdtSetup
    if (-not $setup) { Stop-Script 4 (T 'ODT non ottenibile o non firmato. Migrazione annullata, nulla e'' stato modificato.' 'ODT not available or not signed. Migration cancelled, nothing was changed.') }

    $lang = Get-DownloadLanguage
    $sourceDir = Get-SourceDir -Lang $lang
    if ($OfflineRoot -and -not (Test-SourceComplete -Dir $sourceDir)) { Remove-WorkDir; Stop-Script 3 (Get-MissingPackageText $sourceDir) }
    Write-Log (T '=== MIGRAZIONE: fase 3/4 - download del nuovo Office in locale ===' '=== MIGRATION: step 3/4 - downloading the new Office locally ===') 'STEP'
    if ($Simula) {
        Write-Log (T "[SIMULAZIONE] Scaricherei $Product ($Channel, x$Arch, $lang) in $sourceDir." "[DRY RUN] Would download $Product ($Channel, x$Arch, $lang) to $sourceDir.") 'SIM'
        Write-Log (T '[SIMULAZIONE] ODT verificato e raggiungibile: il download reale non viene eseguito.' '[DRY RUN] ODT verified and reachable: the real download is not performed.') 'SIM'
    }
    else {
        if (-not (Invoke-OfficeDownload -SetupPath $setup -SourceDir $sourceDir -Lang $lang)) {
            Remove-SourceDir -Dir $sourceDir
            Remove-WorkDir
            Stop-Script 5 (T "Download del nuovo Office fallito. Migrazione annullata: l'Office attuale NON e' stato toccato." "Download of the new Office failed. Migration cancelled: the current Office was NOT touched.")
        }
    }

    Write-Log (T '=== MIGRAZIONE: fase 4/4 - sostituzione ===' '=== MIGRATION: step 4/4 - replacement ===') 'STEP'
    $u = Invoke-Uninstall -SetupPath $setup
    if ($u -eq 3010 -and -not $Simula) {
        Remove-WorkDir
        Stop-Script 3010 (T "Vecchio Office rimosso ma serve un riavvio. Dopo il riavvio rilancia Migra con le stesse variabili: usera' la copia locale in $sourceDir senza riscaricare e completera' installazione e rimozione chiave." "Old Office removed, but a restart is needed. After restarting, run Migrate again with the same variables: it will use the local copy in $sourceDir without downloading again and will finish the installation and key removal.")
    }
    if ($Simula) {
        Write-Log (T "[SIMULAZIONE] Installerei dalla copia locale $sourceDir con questa configurazione:" "[DRY RUN] Would install from the local copy $sourceDir with this configuration:") 'SIM'
    }
    $result = Invoke-Install -SetupPath $setup -SourceDir $sourceDir -InstallLanguage $lang -SkipChecks
    Remove-WorkDir

    # Rimozione della vecchia chiave SOLO a installazione riuscita: se qualcosa fallisce prima,
    # il vecchio Office (se ancora presente) resta con la sua licenza.
    if ($oldKeys.Count -gt 0) {
        Write-Log (T '--- RIMOZIONE VECCHIA CHIAVE ---' '--- REMOVING OLD KEY ---') 'STEP'
        $licNow = Get-OfficeLicense
        $targets = @($licNow | Where-Object { ($oldKeys -contains $_.Ultime5) -and -not (Test-LicenseBelongsToProduct $_ $Product) })
        if ($targets.Count -eq 0) { Write-Log (T "Le chiavi $($oldKeys -join ', ') non sono piu' presenti (rimosse con la disinstallazione)." "Keys $($oldKeys -join ', ') are no longer present (removed by the uninstall).") 'OK' }
        else { Remove-OfficeKeyTarget -Targets $targets }
    }
    return $result
}

# ==========================================================================================
# 4b. MANUTENZIONE: strumenti comuni
# ==========================================================================================
function Get-RequiredC2R {
    # Le azioni di manutenzione hanno senso solo su un Office Click-to-Run gia' installato.
    $c2r = Get-OfficeC2R
    if (-not $c2r -or $c2r.Prodotti.Count -eq 0) {
        Stop-Script 15 (T "Nessun Office Click-to-Run installato su questo PC: l'azione '$Action' non e' applicabile. Nulla e' stato modificato." "No Office Click-to-Run installed on this PC: action '$(Get-ActionName $Action)' does not apply. Nothing was changed.")
    }
    return $c2r
}

function Get-RequiredChannel {
    param($C2R)
    if ($ChannelInput) { return $Channel }
    if ($C2R.Canale) { return $C2R.Canale }
    Stop-Script 3 (T "Canale di Office non riconosciuto ($($C2R.CDNBaseUrl)). Indicalo in canaleAggiornamento. Nulla e' stato modificato." "Office channel not recognized ($($C2R.CDNBaseUrl)). Set it in canaleAggiornamento. Nothing was changed.")
}

function ConvertTo-XmlValue {
    param([AllowNull()][string]$Value)
    return [Security.SecurityElement]::Escape([string]$Value)
}

function Invoke-OdtChange {
    # Esegue una configurazione ODT su un Office esistente. Restituisce 0 o 3010, altrimenti termina lo script.
    param([string]$Body, [string]$Description)
    $forceValue = if ($ForzaChiusura) { 'TRUE' } else { 'FALSE' }
    $xml = @"
<Configuration>
$Body
  <Display Level="None" AcceptEULA="TRUE" />
  <Property Name="FORCEAPPSHUTDOWN" Value="$forceValue" />
  <Logging Level="Standard" Path="$(ConvertTo-XmlValue $WorkDir)" />
</Configuration>
"@
    if ($Simula) {
        $null = [xml]$xml
        Write-Log (T "[SIMULAZIONE] $Description. Eseguirei ODT con questa configurazione:" "[DRY RUN] $Description. Would run ODT with this configuration:") 'SIM'
        foreach ($l in ($xml -split "`r?`n")) { if ($l.Trim()) { Write-Log "    $l" 'SIM' } }
        return 0
    }
    $setup = Get-OdtSetup
    if (-not $setup) { Stop-Script 4 (T 'Impossibile ottenere un Office Deployment Tool valido e firmato. Imposta la variabile urlOdt con un link aggiornato.' 'Could not get a valid, signed Office Deployment Tool. Set the urlOdt variable to an up-to-date link.') }
    $cfg = Join-Path $WorkDir 'modifica.xml'
    Save-OdtXml -Xml $xml -Path $cfg
    foreach ($l in ($xml -split "`r?`n")) { if ($l.Trim()) { Write-Log "    $l" } }
    Write-Log (T "$Description in corso, attendere..." "$Description in progress, please wait...") 'STEP'
    $code = Invoke-Odt -SetupPath $setup -ConfigPath $cfg
    Write-Log (T "ODT terminato con exit code $code." "ODT finished with exit code $code.")
    Save-OdtLogs
    Remove-WorkDir
    if ($code -ne 0 -and $code -ne 3010) { Stop-Script 5 (T "$Description non riuscita (ODT exit $code). Consulta i log ODT in $LogDir." "$Description failed (ODT exit $code). See the ODT logs in $LogDir.") }
    return $code
}

function Get-C2RBusyProcess {
    # Processi di Office che stanno lavorando (il servizio "OfficeClickToRun.exe /service" e' sempre attivo e non conta)
    return , @(Get-CimInstance -ClassName Win32_Process -Filter "Name = 'OfficeC2RClient.exe' OR Name = 'OfficeClickToRun.exe'" -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -ieq 'OfficeC2RClient.exe' -or ([string]$_.CommandLine -notmatch '/service') })
}

function Wait-C2RIdle {
    # Le operazioni Click-to-Run proseguono in background: si considera finito dopo 3 controlli consecutivi a riposo.
    # Con -RequireOffice si aspetta anche che Office sia di nuovo registrato: la riparazione completa prima disinstalla
    # e poi reinstalla, e tra le due fasi puo' restare ferma anche piu' di 30 secondi.
    param([int]$TimeoutMinutes = 90, [switch]$RequireOffice)
    $deadline = (Get-Date).AddMinutes($TimeoutMinutes)
    $idle = 0
    $ticks = 0
    while ($true) {
        if ($idle -ge 3) {
            if (-not $RequireOffice) { return $true }
            $now = Get-OfficeC2R
            if ($now -and $now.Prodotti.Count -gt 0 -and $now.Versione -and (Test-Path -LiteralPath (Join-Path ([string]$now.PercorsoInstall) 'root'))) { return $true }
            if ($idle -ge 60) { return $true }   # fermo da 10 minuti: non riprendera', l'esito lo valuta chi ha chiamato
        }
        if ((Get-Date) -gt $deadline) { return $false }
        Start-Sleep -Seconds 10
        $busyList = Get-C2RBusyProcess
        $scenario = Get-RegValue $C2RRootKey 'ExecutingScenario'
        if ($busyList.Count -gt 0 -or $scenario) { $idle = 0 } else { $idle++ }
        $ticks++
        if ($ticks % 12 -eq 0) { Write-Log (T "Ancora in corso$(if ($scenario) { " ($scenario)" })... trascorsi $([int]($ticks / 6)) minuti." "Still running$(if ($scenario) { " ($scenario)" })... $([int]($ticks / 6)) minutes elapsed.") }
    }
}

function Invoke-C2RTool {
    # Avvia uno strumento Click-to-Run gia' presente sul PC, dopo averne verificato la firma, e ne attende la fine.
    param([string]$ExeName, [string]$Arguments, [int]$TimeoutMinutes = 90, [switch]$RequireOffice)
    $exe = Join-Path $C2RToolsDir $ExeName
    if ($Simula) { Write-Log (T "[SIMULAZIONE] Eseguirei: `"$exe`" $Arguments" "[DRY RUN] Would run: `"$exe`" $Arguments") 'SIM'; return 0 }
    if (-not (Test-MicrosoftSignature -Path $exe)) { Stop-Script 6 (T "$ExeName mancante o non firmato da Microsoft in $C2RToolsDir. Prova la riparazione completa o Migra." "$ExeName missing or not signed by Microsoft in $C2RToolsDir. Try a full repair or Migrate.") }
    Write-Log (T "Eseguo: $ExeName $Arguments" "Running: $ExeName $Arguments") 'STEP'
    $p = Start-Process -FilePath $exe -ArgumentList $Arguments -PassThru -WindowStyle Hidden
    $null = $p.Handle   # necessario in PS 5.1 per poter leggere ExitCode
    if (-not (Wait-C2RIdle -TimeoutMinutes $TimeoutMinutes -RequireOffice:$RequireOffice)) {
        Stop-Script 17 (T "$ExeName e' ancora in esecuzione dopo $TimeoutMinutes minuti: continuera' in background. Ricontrolla piu' tardi con Audit." "$ExeName is still running after $TimeoutMinutes minutes: it will continue in the background. Check again later with Audit.")
    }
    if (-not $p.HasExited) { return 0 }
    Write-Log (T "$ExeName terminato con exit code $($p.ExitCode)." "$ExeName finished with exit code $($p.ExitCode).")
    return [int]$p.ExitCode
}

function Assert-MaintenanceReady {
    # Controlli comuni prima di modificare un Office installato
    if (-not (Test-OfficeAppsClosed)) { Stop-Script 8 (T "Operazione annullata: chiudere le app Office o abilitare chiudiAppOffice. Nulla e' stato modificato." "Operation cancelled: close the Office apps or enable chiudiAppOffice. Nothing was changed.") }
    if (-not $Simula) { Assert-OperatingConditions }
}

function Get-UpdatePolicy {
    # Criteri aziendali (GPO/Intune e Cloud Update) che prevalgono sulle impostazioni locali
    $found = @()
    foreach ($p in @('HKLM:\SOFTWARE\Policies\Microsoft\office\16.0\common\officeupdate',
                     'HKLM:\SOFTWARE\Policies\Microsoft\cloud\office\16.0\Common\officeupdate')) {
        foreach ($n in @('updatebranch', 'enableautomaticupdates', 'updatetargetversion', 'updatepath')) {
            $v = Get-RegValue $p $n
            if ($null -ne $v -and [string]$v -ne '') { $found += "$n=$v" }
        }
    }
    return , $found
}

function Write-UpdatePolicyWarning {
    $policyList = Get-UpdatePolicy
    if ($policyList.Count -gt 0) {
        Write-Log (T "Criteri aziendali sugli aggiornamenti presenti ($($policyList -join ', ')): prevalgono su questa impostazione e potrebbero annullarla." "Company update policies found ($($policyList -join ', ')): they override this setting and may undo it.") 'WARN'
    }
}

# ==========================================================================================
# 4c. LICENZE
# ==========================================================================================
function Get-ErrorHex {
    # Estrae il codice 0x........ da un errore CIM/WMI
    param($ErrorRecord)
    $text = "$($ErrorRecord.Exception.Message) $($ErrorRecord.FullyQualifiedErrorId)"
    if ($text -match '(?i)0x[0-9a-f]{8}') { return $Matches[0].ToUpperInvariant().Replace('0X', '0x') }
    $h = $ErrorRecord.Exception.HResult
    if ($h) { return '0x{0:X8}' -f $h }
    return ''
}

function Convert-ActivationError {
    param([string]$Hex)
    switch ($Hex) {
        '0xC004F050' { (T 'la chiave non e'' valida: ricontrolla i caratteri' 'the key is not valid: check the characters') }
        '0xC004F069' { (T 'la chiave appartiene a un''edizione di Office diversa da quella installata' 'the key belongs to a different Office edition from the installed one') }
        '0xC004C001' { (T 'il server di attivazione non riconosce la chiave' 'the activation server does not recognize the key') }
        '0xC004C003' { (T 'la chiave e'' stata bloccata da Microsoft: rivolgiti a chi l''ha venduta' 'the key has been blocked by Microsoft: contact the seller') }
        '0xC004C008' { (T 'la chiave ha raggiunto il numero massimo di attivazioni' 'the key has reached its maximum number of activations') }
        '0xC004C020' { (T 'la chiave MAK ha esaurito le attivazioni disponibili' 'the MAK key has no activations left') }
        '0xC004F074' { (T 'nessun server KMS aziendale raggiungibile: serve la rete dell''organizzazione' 'no organization KMS server reachable: the organization network is needed') }
        '0xC004F038' { (T 'il server KMS aziendale non ha ancora abbastanza PC registrati' 'the organization KMS server does not have enough registered PCs yet') }
        default      { (T 'consulta il codice nella documentazione Microsoft' 'look up the code in the Microsoft documentation') }
    }
}

function Get-WindowsKeyTail {
    try {
        $w = Get-CimInstance -ClassName SoftwareLicensingProduct -Filter "ApplicationID = '$WindowsAppId' AND PartialProductKey IS NOT NULL" -ErrorAction Stop | Select-Object -First 1
        if ($w) { return [string]$w.PartialProductKey }
    } catch { $null = $_ }
    return ''
}

function Invoke-ActivateKey {
    # Inserisce una chiave regolare in un Office gia' installato e chiede l'attivazione ai server Microsoft
    # (o al server KMS gia' configurato dall'organizzazione). Non imposta mai server KMS.
    Write-Log (T '--- INSERIMENTO E ATTIVAZIONE CHIAVE OFFICE ---' '--- ADDING AND ACTIVATING OFFICE KEY ---') 'STEP'
    if (-not $ProductKey) { Stop-Script 3 (T "Specifica 'chiaveProdotto' con la tua chiave completa." "Set 'chiaveProdotto' to your full key.") }
    $c2r = Get-OfficeC2R
    $msi = Get-OfficeMsi
    if ((-not $c2r -or $c2r.Prodotti.Count -eq 0) -and $msi.Count -eq 0) { Stop-Script 15 (T "Nessun Office installato: usa Installa con la chiave. Nulla e' stato modificato." "No Office installed: use Install with the key. Nothing was changed.") }
    $k5 = $ProductKey.Substring($ProductKey.Length - 5)
    $lic = Get-OfficeLicense
    $current = @($lic | Where-Object { $_.Ultime5 -ieq $k5 })
    if ($current.Count -gt 0 -and $current[0].Stato -eq 'Attivato') {
        Write-Log (T "La chiave ...$k5 e' gia' installata e attivata: nessuna azione." "Key ...$k5 is already installed and activated: nothing to do.") 'OK'
        return
    }
    if ($Simula) { Write-Log (T "[SIMULAZIONE] Inserirei la chiave $(Get-MaskedKey $ProductKey) e chiederei l'attivazione." "[DRY RUN] Would add key $(Get-MaskedKey $ProductKey) and request activation.") 'SIM'; return }
    Save-LicenseSnapshot -Reason 'PrimaInserimentoChiave'

    if ($current.Count -eq 0) {
        $winBefore = Get-WindowsKeyTail
        try {
            $svc = Get-CimInstance -ClassName SoftwareLicensingService -ErrorAction Stop
            $null = Invoke-CimMethod -InputObject $svc -MethodName InstallProductKey -Arguments @{ ProductKey = $ProductKey } -ErrorAction Stop
            $null = Invoke-CimMethod -InputObject $svc -MethodName RefreshLicenseStatus -ErrorAction Stop
        }
        catch {
            $hex = Get-ErrorHex $_
            Stop-Script 18 (T "Chiave ...$k5 non accettata ($hex): $(Convert-ActivationError $hex). Le chiavi Retail 2019 e successive di solito vanno prima riscattate su setup.office.com con un account Microsoft." "Key ...$k5 not accepted ($hex): $(Convert-ActivationError $hex). Retail 2019 and later keys usually have to be redeemed first on setup.office.com with a Microsoft account.")
        }
        Start-Sleep -Seconds 3
        $winAfter = Get-WindowsKeyTail
        if ($winBefore -and $winAfter -ne $winBefore) {
            Stop-Script 18 (T "ATTENZIONE: la chiave ...$k5 e' di Windows, non di Office, e ha sostituito quella di Windows (...$winBefore). Reinserisci la chiave di Windows da Impostazioni > Attivazione." "WARNING: key ...$k5 is for Windows, not for Office, and has replaced the Windows one (...$winBefore). Enter the Windows key again in Settings > Activation.")
        }
        $lic = Get-OfficeLicense
        $current = @($lic | Where-Object { $_.Ultime5 -ieq $k5 })
        if ($current.Count -eq 0) { Stop-Script 18 (T "La chiave ...$k5 non risulta tra le licenze Office dopo l'inserimento." "Key ...$k5 does not appear among the Office licenses after adding it.") }
        Write-Log (T "Chiave ...$k5 inserita: $($current[0].Nome)." "Key ...$k5 added: $($current[0].Nome).") 'OK'
    }
    foreach ($t in $current) {
        if (-not $t.Cim) { continue }
        try { $null = Invoke-CimMethod -InputObject $t.Cim -MethodName Activate -ErrorAction Stop }
        catch {
            $hex = Get-ErrorHex $_
            Stop-Script 18 (T "Chiave ...$k5 inserita ma attivazione non riuscita ($hex): $(Convert-ActivationError $hex)." "Key ...$k5 added but activation failed ($hex): $(Convert-ActivationError $hex).")
        }
    }
    $lic = Get-OfficeLicense
    $final = @($lic | Where-Object { $_.Ultime5 -ieq $k5 })
    if ($final.Count -gt 0 -and $final[0].Stato -eq 'Attivato') { Write-Log (T "Office attivato con la chiave ...$k5." "Office activated with key ...$k5.") 'OK' }
    else { Stop-Script 18 (T "Chiave ...$k5 inserita, ma lo stato non risulta ancora Attivato. Riprova con il PC collegato a Internet." "Key ...$k5 added, but the status is not Activated yet. Try again with the PC connected to the Internet.") }
}

function Get-VNextLicense {
    # Licenze Microsoft 365 basate sull'accesso (vNext): si leggono con lo script ufficiale vnextdiag.ps1.
    # Appartengono al singolo utente: come SYSTEM non sono visibili.
    $result = @()
    $diagScript = $null
    foreach ($r in (@($env:ProgramFiles, ${env:ProgramFiles(x86)}) | Where-Object { $_ } | Select-Object -Unique)) {
        foreach ($sub in @('Microsoft Office\Office16\vnextdiag.ps1', 'Microsoft Office\root\Office16\vnextdiag.ps1')) {
            $p = Join-Path $r $sub
            if (-not $diagScript -and (Test-Path -LiteralPath $p)) { $diagScript = $p }
        }
    }
    if (-not $diagScript) { return , $result }
    if ((Get-AuthenticodeSignature -FilePath $diagScript).Status -ne [System.Management.Automation.SignatureStatus]::Valid) {
        Write-Log (T "vnextdiag.ps1 non ha una firma valida: ignorato." "vnextdiag.ps1 does not have a valid signature: ignored.") 'WARN'
        return , $result
    }
    try {
        $ErrorActionPreference = 'Continue'
        $ps = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
        $lines = @(& $ps -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $diagScript -action list 2>&1 | ForEach-Object { "$_" })
    }
    catch { Write-Log (T "vnextdiag.ps1 non eseguibile: $($_.Exception.Message)" "vnextdiag.ps1 could not run: $($_.Exception.Message)") 'WARN'; return , $result }
    $cur = $null
    foreach ($line in $lines) {
        if ($line -match '^\s*"?(Type|Product|LicenseState|Email|TenantId|LicenseId|Expiry)"?\s*:\s*"?([^",]*)"?,?\s*$') {
            $name = $Matches[1]; $value = $Matches[2].Trim()
            if ($null -eq $cur -or $cur.Contains($name)) {
                if ($null -ne $cur -and $cur.Contains('Product')) { $result += [pscustomobject]$cur }
                $cur = [ordered]@{}
            }
            $cur[$name] = $value
        }
    }
    if ($null -ne $cur -and $cur.Contains('Product')) { $result += [pscustomobject]$cur }
    return , $result
}

# ==========================================================================================
# 4d. STRUMENTO MICROSOFT GET HELP (riga di comando)
# ==========================================================================================
function Invoke-GetHelp {
    # Scarica ogni volta lo strumento: Microsoft fa scadere ogni versione dopo 90 giorni.
    # Restituisce il codice di risultato documentato (es. 0, 68, 80), oppure -1 se gli argomenti sono rifiutati
    # e -2 se finisce senza dichiarare alcun risultato: il codice del processo resta 0 anche quando va in errore.
    # Alcune versioni rifiutano opzioni che la documentazione indica (-CloseOffice, -OfficeVersion) ma escono con 0:
    # in quel caso si riprova con gli argomenti di ripiego, se il chiamante li ritiene equivalenti.
    param([string]$Arguments, [string]$Fallback = '')
    $dir = Join-Path $WorkDir 'GetHelp'
    if ($Simula) { Write-Log (T "[SIMULAZIONE] Scaricherei lo strumento Microsoft Get Help ed eseguirei: GetHelpCmd.exe $Arguments" "[DRY RUN] Would download the Microsoft Get Help tool and run: GetHelpCmd.exe $Arguments") 'SIM'; return 0 }
    $null = New-Item -ItemType Directory -Path $dir -Force
    $zip = Join-Path $WorkDir 'gethelp.zip'
    try {
        Write-Log (T 'Scarico lo strumento ufficiale Microsoft Get Help...' 'Downloading the official Microsoft Get Help tool...') 'STEP'
        Invoke-Download -Url $GetHelpUrl -OutFile $zip
        Expand-Archive -LiteralPath $zip -DestinationPath $dir -Force
    }
    catch { Remove-WorkDir; Stop-Script 16 (T "Strumento Microsoft Get Help non scaricabile: $($_.Exception.Message). Nulla e' stato modificato." "Microsoft Get Help tool could not be downloaded: $($_.Exception.Message). Nothing was changed.") }
    $exe = Get-ChildItem -LiteralPath $dir -Recurse -Filter 'GetHelpCmd.exe' -File | Select-Object -First 1
    if (-not $exe -or -not (Test-MicrosoftSignature -Path $exe.FullName -MinimumBytes 10KB)) {
        Remove-WorkDir
        Stop-Script 16 (T "GetHelpCmd.exe mancante o non firmato da Microsoft. Nulla e' stato modificato." "GetHelpCmd.exe missing or not signed by Microsoft. Nothing was changed.")
    }
    $outFile = Join-Path $WorkDir 'gethelp_out.txt'
    $code = -1
    foreach ($attempt in @($Arguments, $Fallback)) {
        if (-not $attempt) { continue }
        Write-Log (T "Eseguo: GetHelpCmd.exe $attempt (puo' richiedere diversi minuti)" "Running: GetHelpCmd.exe $attempt (may take several minutes)") 'STEP'
        $p = Start-Process -FilePath $exe.FullName -ArgumentList $attempt -WorkingDirectory $exe.DirectoryName -Wait -PassThru -WindowStyle Hidden -RedirectStandardOutput $outFile
        $code = -2
        $out = @(Get-Content -LiteralPath $outFile -ErrorAction SilentlyContinue)
        if (($out -join ' ') -match 'Invalid command line') {
            Write-Log (T 'Questa versione di Get Help rifiuta gli argomenti documentati.' 'This version of Get Help rejects its documented arguments.') 'WARN'
            $code = -1
            continue
        }
        foreach ($l in $out) { if ("$l".Trim()) { Write-Log "    gethelp: $l" } }
        # I codici sono documentati come testo mostrato a video, es. "80: Successful run"
        foreach ($l in $out) { if ($l -match '^\s*(\d{2})\s*[:\-]') { $code = [int]$Matches[1] } }
        break
    }
    if ($code -ge 0) { Write-Log (T "Get Help terminato con codice $code." "Get Help finished with code $code.") }
    else { Write-Log (T "Get Help non ha confermato il risultato (codice del processo: $($p.ExitCode))." "Get Help did not confirm the result (process code: $($p.ExitCode)).") 'WARN' }
    Remove-WorkDir
    return $code
}

function Invoke-ResetActivation {
    Write-Log (T '--- AZZERAMENTO ATTIVAZIONE MICROSOFT 365 ---' '--- RESETTING MICROSOFT 365 ACTIVATION ---') 'STEP'
    $c2r = Get-RequiredC2R
    if (@($c2r.Prodotti | Where-Object { $_ -match '^O365' }).Count -eq 0) {
        Stop-Script 12 (T "Sul PC non c'e' Microsoft 365 ($($c2r.Prodotti -join ', ')): questo azzeramento vale solo per gli abbonamenti. Nulla e' stato modificato." "Microsoft 365 is not on this PC ($($c2r.Prodotti -join ', ')): this reset only applies to subscriptions. Nothing was changed.")
    }
    if (-not (Test-OfficeAppsClosed)) { Stop-Script 8 (T "Azzeramento annullato: chiudere le app Office o abilitare chiudiAppOffice. Nulla e' stato modificato." "Reset cancelled: close the Office apps or enable chiudiAppOffice. Nothing was changed.") }
    if (-not $Simula) {
        Save-LicenseSnapshot -Reason 'PrimaAzzeramento'
        if ($ForzaChiusura) { Stop-OfficeApp }
    }
    $lic = Get-OfficeLicense
    $subscription = @($lic | Where-Object { $_.Tipo -eq 'Abbonamento' })
    if ($subscription.Count -gt 0) { Remove-OfficeKeyTarget -Targets $subscription }
    $left = Clear-UserActivation
    if ($Simula) { return }
    if ($left -gt 0) { Stop-Script 6 (T "Azzeramento incompleto: $left elementi non eliminati (vedi sopra). Riavvia il PC e riprova." "Reset incomplete: $left items not deleted (see above). Restart the PC and try again.") }
    Write-DeviceJoinNote
    Write-Log (T "Attivazione azzerata: apri un'app Office e accedi con l'account che ha la licenza." "Activation reset: open an Office app and sign in with the account that has the license.") 'OK'
}

function Clear-UserActivation {
    # Passaggi manuali documentati da Microsoft (reset-office-365-proplus-activation-state): token di licenza,
    # chiavi Licensing e Identity, credenziali Office. Vale per gli utenti connessi (il loro registro e' caricato).
    # Restituisce il numero di elementi che non e' stato possibile eliminare.
    $failures = 0
    $sids = @(Get-ChildItem -LiteralPath 'Registry::HKEY_USERS' -ErrorAction SilentlyContinue | ForEach-Object { $_.PSChildName } | Where-Object { $_ -match '^S-1-(5-21|12-1)-[\d-]+$' })
    if ($sids.Count -eq 0) { Write-Log (T "Nessun utente connesso: i dati di accesso di Office si azzerano solo con l'utente collegato a Windows." "No user signed in: Office sign-in data can only be reset while the user is signed in to Windows.") 'WARN' }
    foreach ($sid in $sids) {
        $userProfile = [string](Get-RegValue "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList\$sid" 'ProfileImagePath')
        Write-Log (T "Utente: $(if ($userProfile) { Split-Path $userProfile -Leaf } else { $sid })" "User: $(if ($userProfile) { Split-Path $userProfile -Leaf } else { $sid })")
        $targets = @()
        if ($userProfile) {
            foreach ($sub in @('Licenses', '16.0\Licensing')) { $targets += Join-Path $userProfile "AppData\Local\Microsoft\Office\$sub" }
        }
        foreach ($sub in @('Licensing', 'Identity')) { $targets += "Registry::HKEY_USERS\$sid\Software\Microsoft\Office\16.0\Common\$sub" }
        foreach ($t in $targets) {
            if (-not (Test-Path -LiteralPath $t)) { continue }
            if ($Simula) { Write-Log (T "[SIMULAZIONE] Eliminerei $t" "[DRY RUN] Would delete $t") 'SIM'; continue }
            try {
                if ($t -like 'Registry::*') { Remove-Item -LiteralPath $t -Recurse -Force -ErrorAction Stop }
                else { Remove-UserFolder -Path $t }
                Write-Log (T "    Eliminato: $t" "    Deleted: $t")
            }
            catch { $failures++; Write-Log (T "    Non eliminato: $t ($($_.Exception.Message))" "    Not deleted: $t ($($_.Exception.Message))") 'ERRORE' }
        }
    }
    # Gestione credenziali di Windows: accessibile solo all'utente che esegue lo script
    if ([Security.Principal.WindowsIdentity]::GetCurrent().IsSystem) {
        Write-Log (T "Esecuzione come SYSTEM: le password Office salvate in Gestione credenziali dell'utente non sono raggiungibili. Se Office rientra da solo con l'account sbagliato, eliminale da li'." "Running as SYSTEM: Office passwords saved in the user's Credential Manager cannot be reached. If Office signs back in with the wrong account, delete them there.") 'WARN'
        return $failures
    }
    $cmdkey = Join-Path $env:WINDIR 'System32\cmdkey.exe'
    foreach ($line in @(& $cmdkey /list)) {
        if ($line -notmatch 'target=(MicrosoftOffice\d+_.+?)\s*$') { continue }
        $name = $Matches[1]
        if ($Simula) { Write-Log (T "[SIMULAZIONE] Eliminerei la credenziale salvata $name" "[DRY RUN] Would delete the saved credential $name") 'SIM'; continue }
        $null = & $cmdkey "/delete:$name"
        if ($LASTEXITCODE -eq 0) { Write-Log (T "    Eliminata la credenziale salvata $name" "    Saved credential $name deleted") }
        else { $failures++; Write-Log (T "    Credenziale non eliminata: $name" "    Credential not deleted: $name") 'ERRORE' }
    }
    return $failures
}

function Remove-UserFolder {
    # La cartella e' scrivibile dall'utente e lo script gira con privilegi alti: un collegamento messo al suo posto
    # porterebbe a cancellare altrove, quindi i percorsi che ne contengono uno vengono rifiutati.
    param([string]$Path)
    $dir = New-Object IO.DirectoryInfo($Path)
    for ($d = $dir; $d; $d = $d.Parent) {
        if ($d.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw (T "$($d.FullName) e' un collegamento" "$($d.FullName) is a link") }
    }
    [IO.Directory]::Delete($dir.FullName, $true)   # non segue i collegamenti contenuti nella cartella
}

function Write-DeviceJoinNote {
    # Gli account aziendali collegati a Windows non si toccano: toglierli puo' escludere il PC dalla gestione
    $dsreg = Join-Path $env:WINDIR 'System32\dsregcmd.exe'
    if (-not (Test-Path -LiteralPath $dsreg)) { return }
    if ((@(& $dsreg /status) -join "`n") -match '(AzureAdJoined|WorkplaceJoined)\s*:\s*YES') {
        Write-Log (T "PC collegato a un account aziendale: Office puo' rientrare da solo con quell'account. Non l'ho scollegato. Per farlo: https://learn.microsoft.com/en-us/office/troubleshoot/activation/reset-office-365-proplus-activation-state" "PC joined to an organization account: Office may sign back in with that account on its own. I did not disconnect it. To do so: https://learn.microsoft.com/en-us/office/troubleshoot/activation/reset-office-365-proplus-activation-state") 'WARN'
    }
}

function Invoke-DeepClean {
    Write-Log (T '--- PULIZIA PROFONDA DI OFFICE ---' '--- DEEP CLEANUP OF OFFICE ---') 'STEP'
    $allowed = @('All', 'M365', '2024', '2021', '2019', '2016', '2013', '2010', '2007')
    $target = $allowed | Where-Object { $_ -ieq $CleanVersion } | Select-Object -First 1
    if ($CleanVersion -ieq 'Tutte') { $target = 'All' }
    if (-not $target) { Stop-Script 3 (T "Specifica 'versionePulizia': Tutte, $(($allowed | Where-Object { $_ -ne 'All' }) -join ', '). Nulla e' stato modificato." "Set 'versionePulizia': All, $(($allowed | Where-Object { $_ -ne 'All' }) -join ', '). Nothing was changed.") }
    Write-Log (T "Verra' rimosso Office ($target), compresi residui e attivazioni. I documenti non vengono toccati." "Office ($target) will be removed, including leftovers and activations. Documents are not touched.") 'WARN'
    if (-not (Test-OfficeAppsClosed)) { Stop-Script 8 (T "Pulizia annullata: chiudere le app Office o abilitare chiudiAppOffice. Nulla e' stato modificato." "Cleanup cancelled: close the Office apps or enable chiudiAppOffice. Nothing was changed.") }
    if (-not $Simula) {
        Assert-OperatingConditions
        Save-LicenseSnapshot -Reason 'PrimaPulizia'
        if ($ForzaChiusura) { Stop-OfficeApp }
    }
    $exit = 0
    $c2r = Get-OfficeC2R
    $licensed = Get-LicensedProduct $c2r
    $hasM365 = @($licensed | Where-Object { $_ -match '^O365' }).Count -gt 0
    $chosen = @($licensed | Where-Object { $target -eq 'All' -or (Get-CleanFamily $_ $hasM365) -eq $target })
    $msiList = Get-OfficeMsi
    $msiChosen = @($msiList | Where-Object { $target -eq 'All' -or (Get-MsiFamily $_.Versione) -eq $target })
    $lic = Get-OfficeLicense
    $keys = @($lic | Where-Object { $target -eq 'All' -or (Get-CleanLicenseFamily $_) -eq $target })
    if ($chosen.Count -eq 0 -and $msiChosen.Count -eq 0 -and $keys.Count -eq 0 -and $target -ne 'All') {
        Write-Log (T "Office $target non trovato: niente da pulire. Presenti: $(if ($licensed.Count) { $licensed -join ', ' } else { 'nessun Office Click-to-Run' })." "Office $target not found: nothing to clean up. Present: $(if ($licensed.Count) { $licensed -join ', ' } else { 'no Office Click-to-Run' }).") 'OK'
        return 0
    }

    if ($chosen.Count -gt 0 -and $chosen.Count -eq $licensed.Count) { $exit = Invoke-Uninstall }
    elseif ($chosen.Count -gt 0) {
        Write-Log (T "Rimuovo $($chosen -join ', '). Restano: $((@($licensed | Where-Object { $chosen -notcontains $_ })) -join ', ')." "Removing $($chosen -join ', '). Staying: $((@($licensed | Where-Object { $chosen -notcontains $_ })) -join ', ').")
        $items = ($chosen | ForEach-Object { "    <Product ID=`"$_`" />" }) -join "`r`n"
        $exit = Invoke-OdtChange -Description (T "Rimozione di Office $target" "Removal of Office $target") -Body "  <Remove All=`"FALSE`">`r`n$items`r`n  </Remove>"
        if (-not $Simula) {
            $after = Get-OfficeC2R
            $still = @($chosen | Where-Object { $after -and $after.Prodotti -contains $_ })
            if ($still.Count -gt 0) { Stop-Script 6 (T "Risultano ancora installati: $($still -join ', ')." "Still installed: $($still -join ', ').") }
        }
    }
    if ($keys.Count -gt 0) {
        # La disinstallazione puo' averne gia' tolte alcune
        $licNow = Get-OfficeLicense
        $keysNow = @($licNow | Where-Object { @($keys | ForEach-Object { $_.Ultime5 }) -contains $_.Ultime5 })
        if ($keysNow.Count -gt 0) { Remove-OfficeKeyTarget -Targets $keysNow }
    }
    if ($msiChosen.Count -gt 0) {
        Write-Log (T "Office MSI da rimuovere: $((@($msiChosen | ForEach-Object { $_.Nome })) -join '; ')" "MSI Office to remove: $((@($msiChosen | ForEach-Object { $_.Nome })) -join '; ')")
        $code = Invoke-GetHelp -Arguments "-S OfficeScrubScenario -AcceptEula -OfficeVersion $target" -Fallback $(if ($target -eq 'All') { '-S OfficeScrubScenario -AcceptEula' } else { '' })
        if (-not $Simula) {
            $msiNow = Get-OfficeMsi
            $msiLeft = @($msiNow | Where-Object { @($msiChosen | ForEach-Object { $_.Chiave }) -contains $_.Chiave })
            if ($msiLeft.Count -gt 0) {
                Stop-Script 16 (T "Get Help non ha rimosso $((@($msiLeft | ForEach-Object { $_.Nome })) -join '; ') (codice $code). Toglilo da App installate, oppure usa rimuoviMsi con Installa o Migra." "Get Help did not remove $((@($msiLeft | ForEach-Object { $_.Nome })) -join '; ') (code $code). Remove it from Installed apps, or use rimuoviMsi with Install or Migrate.")
            }
            $exit = 3010
        }
    }
    if ($target -in @('All', 'M365')) {
        $left = Clear-UserActivation
        if ($left -gt 0) { $exit = 3010 }
    }
    if ($target -eq 'All' -and $exit -eq 0 -and -not (Remove-OfficeLeftover)) { $exit = 3010 }
    if (-not $Simula) { Write-Log (T "Pulizia di Office $(if ($target -eq 'All') { '(tutte le versioni)' } else { $target }) completata." "Office cleanup $(if ($target -eq 'All') { '(all versions)' } else { "($target)" }) completed.") 'OK' }
    return $exit
}

function Get-CleanFamily {
    # VisioProRetail e ProjectProRetail, accanto a Microsoft 365, sono di norma gli abbonamenti e non la versione 2016
    param([string]$ProductId, [bool]$HasM365)
    $family = Get-ProductFamily $ProductId
    if ($family -eq '2016' -and $HasM365 -and $ProductId -match '^(Visio|Project)') { return 'M365' }
    return $family
}

function Get-CleanLicenseFamily {
    param($License)
    if ($License.Tipo -eq 'Abbonamento') { return 'M365' }
    return Get-LicenseFamily $License.Nome
}

function Get-MsiFamily {
    param([AllowNull()][string]$Version)
    switch (([string]$Version -split '\.')[0]) { '12' { '2007' } '14' { '2010' } '15' { '2013' } '16' { '2016' } default { '' } }
}

function Remove-OfficeLeftover {
    # Solo la cartella "root", che appartiene unicamente a Click-to-Run, e solo se non resta alcun Office.
    $c2r = Get-OfficeC2R
    $msi = Get-OfficeMsi
    if (-not $Simula -and (($c2r -and $c2r.Prodotti.Count -gt 0) -or $msi.Count -gt 0)) { return $true }
    $clean = $true
    foreach ($r in (@($env:ProgramFiles, ${env:ProgramFiles(x86)}) | Where-Object { $_ } | Select-Object -Unique)) {
        $dir = Join-Path $r 'Microsoft Office\root'
        if (-not (Test-Path -LiteralPath $dir)) { continue }
        if ($Simula) { Write-Log (T "[SIMULAZIONE] Eliminerei i residui in $dir" "[DRY RUN] Would delete leftovers in $dir") 'SIM'; continue }
        try { Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction Stop; Write-Log (T "Residui eliminati: $dir" "Leftovers deleted: $dir") }
        catch { $clean = $false; Write-Log (T "Residui in uso in ${dir}: spariranno rilanciando la pulizia dopo un riavvio." "Leftovers in use in ${dir}: they will go away when you run the cleanup again after a restart.") 'WARN' }
    }
    return $clean
}

function Stop-OfficeApp {
    foreach ($n in (Get-RunningOfficeApp)) {
        Write-Log (T "Chiudo $n." "Closing $n.") 'WARN'
        Stop-Process -Name $n -Force -ErrorAction SilentlyContinue
    }
    Start-Sleep -Seconds 2
}

# ==========================================================================================
# 4e. RIPARAZIONE E DIAGNOSTICA
# ==========================================================================================
function Invoke-Repair {
    Write-Log (T "--- RIPARAZIONE OFFICE ($RepairType) ---" "--- REPAIRING OFFICE ($(Get-Shown $RepairType)) ---") 'STEP'
    $c2r = Get-RequiredC2R
    Assert-MaintenanceReady
    $type = 'QuickRepair'
    if ($RepairType -eq 'Completa') {
        $type = 'FullRepair'
        if (-not (Test-CdnReachable)) { Stop-Script 5 (T "Rete di distribuzione Office non raggiungibile: la riparazione completa riscarica Office. Nulla e' stato modificato." "Office distribution network not reachable: a full repair downloads Office again. Nothing was changed.") }
        $freeGb = Get-FreeSpaceGb
        if ($freeGb -lt 6) { Stop-Script 9 (T "Spazio libero insufficiente su $($env:SystemDrive): $freeGb GB (minimo 6 GB). Nulla e' stato modificato." "Not enough free space on $($env:SystemDrive) $freeGb GB (at least 6 GB needed). Nothing was changed.") }
        if (-not $Simula) { Save-LicenseSnapshot -Reason 'PrimaRiparazione' }
    }
    $culture = Get-RegValue $C2RConfigKey 'ClientCulture'
    if (-not $culture) { $culture = @(Get-OfficeLanguage) | ForEach-Object { $_ } | Select-Object -First 1 -ExpandProperty Lingua }
    if (-not $culture) { Stop-Script 6 (T "Lingua di Office non leggibile dal registro: usa Migra. Nulla e' stato modificato." "Office language not readable from the registry: use Migrate. Nothing was changed.") }
    $force = if ($ForzaChiusura) { 'True' } else { 'False' }
    $code = Invoke-C2RTool -ExeName 'OfficeClickToRun.exe' -Arguments "scenario=Repair platform=$($c2r.Piattaforma) culture=$culture RepairType=$type forceappshutdown=$force DisplayLevel=False" -RequireOffice:($type -eq 'FullRepair')
    if ($Simula) { return 0 }
    if ($code -ne 0 -and $code -ne 3010) { Stop-Script 6 (T "Riparazione terminata con errore ($code)." "Repair finished with an error ($code).") }
    $after = Get-OfficeC2R
    if (-not $after -or $after.Prodotti.Count -eq 0) { Stop-Script 6 (T "Dopo la riparazione Office non risulta piu' registrato. Riavvia il PC e reinstallalo con Installa, prodotto $($c2r.Prodotti -join ', ')." "Office is no longer registered after the repair. Restart the PC and reinstall it with Install, product $($c2r.Prodotti -join ', ').") }
    if (-not $c2r.AggiornamentiAttivi -and $after.AggiornamentiAttivi) { Write-Log (T 'La riparazione ha riattivato gli aggiornamenti, che erano sospesi. Se serve, sospendili di nuovo.' 'The repair turned updates back on, but they were paused. Pause them again if you need to.') 'WARN' }
    Write-Log (T "Riparazione $($RepairType.ToLowerInvariant()) terminata (versione $($after.Versione)). Apri un'app Office per conferma." "$(Get-Shown $RepairType) repair finished (version $($after.Versione)). Open an Office app to confirm.") 'OK'
    return $code
}

function Test-CdnReachable {
    try {
        $null = Invoke-WebRequest -Uri 'https://officecdn.microsoft.com/pr/wsus/setup.exe' -Method Head -UseBasicParsing -TimeoutSec 20 -ErrorAction Stop
        return $true
    }
    catch { return $false }
}

function Get-OfficeDiagnosis {
    # Controlli in sola lettura: ogni voce ha Esito OK / ATTENZIONE / ERRORE e un consiglio.
    $list = New-Object System.Collections.Generic.List[object]
    $add = { param($n, $e, $d) $list.Add([pscustomobject]@{ Controllo = $n; Esito = $e; Dettaglio = $d }) }
    $c2r = Get-OfficeC2R
    $msi = Get-OfficeMsi
    $installed = ($c2r -and $c2r.Prodotti.Count -gt 0)

    if ($installed) { & $add (T 'Office installato' 'Office installed') 'OK' "$($c2r.Prodotti -join ', ') $($c2r.Versione)" }
    elseif ($msi.Count -gt 0) { & $add (T 'Office installato' 'Office installed') 'ATTENZIONE' (T "Solo versioni MSI: $((@($msi | ForEach-Object { $_.Nome })) -join '; ')" "MSI versions only: $((@($msi | ForEach-Object { $_.Nome })) -join '; ')") }
    else { & $add (T 'Office installato' 'Office installed') 'ATTENZIONE' (T 'Nessun Office trovato.' 'No Office found.') }
    if ($installed -and $msi.Count -gt 0) { & $add (T 'Versioni miste' 'Mixed versions') 'ATTENZIONE' (T "Office Click-to-Run e MSI insieme possono entrare in conflitto: $((@($msi | ForEach-Object { $_.Nome })) -join '; ')" "Office Click-to-Run and MSI together may conflict: $((@($msi | ForEach-Object { $_.Nome })) -join '; ')") }

    if ($installed) {
        $svc = Get-Service -Name 'ClickToRunSvc' -ErrorAction SilentlyContinue
        if (-not $svc) { & $add (T 'Servizio Click-to-Run' 'Click-to-Run service') 'ERRORE' (T 'Servizio mancante: prova la riparazione completa.' 'Service missing: try a full repair.') }
        elseif ([string]$svc.StartType -eq 'Disabled') { & $add (T 'Servizio Click-to-Run' 'Click-to-Run service') 'ERRORE' (T 'Servizio disabilitato: Office non si avvia. Riabilitalo in automatico.' 'Service disabled: Office will not start. Set it back to automatic.') }
        else { & $add (T 'Servizio Click-to-Run' 'Click-to-Run service') 'OK' (T "Stato: $($svc.Status)" "Status: $($svc.Status)") }

        $wordLike = @($c2r.Prodotti | Where-Object { $_ -notmatch '^(Visio|Project|LanguagePack|ProofingTools|Access)' }).Count -gt 0
        if ($wordLike -and -not (Test-OfficeBinariesPresent)) { & $add (T 'File dei programmi' 'Program files') 'ERRORE' (T 'Word, Excel, PowerPoint e Outlook non trovati: ripara o reinstalla.' 'Word, Excel, PowerPoint and Outlook not found: repair or reinstall.') }
        else { & $add (T 'File dei programmi' 'Program files') 'OK' (T 'Presenti.' 'Present.') }

        $families = @((Get-LicensedProduct $c2r) | ForEach-Object { $_ } | ForEach-Object { Get-ProductFamily $_ } | Select-Object -Unique)
        $old = @($families | Where-Object { $_ -in @('2016', '2019', '2021') })
        if ($old.Count -gt 0) { & $add (T 'Supporto Microsoft' 'Microsoft support') 'ATTENZIONE' (T "Office $($old -join ', ') non riceve piu' aggiornamenti di sicurezza." "Office $($old -join ', ') no longer receives security updates.") }
        else { & $add (T 'Supporto Microsoft' 'Microsoft support') 'OK' (T 'Versione supportata.' 'Supported version.') }

        if ($c2r.AggiornamentiAttivi) { & $add (T 'Aggiornamenti' 'Updates') 'OK' (T "Attivi, canale $(if ($c2r.Canale) { $c2r.Canale } else { 'non riconosciuto' })." "On, channel $(if ($c2r.Canale) { $c2r.Canale } else { 'not recognized' }).") }
        else { & $add (T 'Aggiornamenti' 'Updates') 'ATTENZIONE' (T 'Sospesi: ricordati di riprenderli.' 'Paused: remember to resume them.') }
        if ($c2r.VersioneBloccata) { & $add (T 'Versione bloccata' 'Pinned version') 'ATTENZIONE' (T "Office resta alla $($c2r.VersioneBloccata) finche' non riprendi gli aggiornamenti." "Office stays on $($c2r.VersioneBloccata) until you resume updates.") }
    }
    $policyList = Get-UpdatePolicy
    if ($policyList.Count -gt 0) { & $add (T 'Criteri aziendali' 'Company policies') 'ATTENZIONE' (T "Gestiscono gli aggiornamenti: $($policyList -join ', ')" "They manage updates: $($policyList -join ', ')") }

    $lic = Get-OfficeLicense
    $bad = @($lic | Where-Object { $_.Stato -ne 'Attivato' })
    if ($bad.Count -gt 0) { & $add (T 'Attivazione' 'Activation') 'ATTENZIONE' (T "Non attivate: $((@($bad | ForEach-Object { "...$($_.Ultime5) ($($_.Stato))" })) -join ', ')" "Not activated: $((@($bad | ForEach-Object { "...$($_.Ultime5) ($(Get-Shown $_.Stato))" })) -join ', ')") }
    elseif ($lic.Count -gt 0) { & $add (T 'Attivazione' 'Activation') 'OK' (T "$($lic.Count) licenza/e attivata/e." "$($lic.Count) license(s) activated.") }
    if ($lic.Count -gt 1) { & $add (T 'Chiavi multiple' 'Multiple keys') 'ATTENZIONE' (T "$($lic.Count) chiavi Office sul PC: quelle vecchie possono causare richieste di attivazione." "$($lic.Count) Office keys on this PC: old ones may cause activation prompts.") }

    if (Test-CdnReachable) { & $add (T 'Rete di distribuzione Office' 'Office distribution network') 'OK' (T 'Raggiungibile.' 'Reachable.') }
    else { & $add (T 'Rete di distribuzione Office' 'Office distribution network') 'ERRORE' (T 'officecdn.microsoft.com non raggiungibile: installazione e aggiornamenti falliranno.' 'officecdn.microsoft.com not reachable: installation and updates will fail.') }

    $freeGb = Get-FreeSpaceGb
    if ($freeGb -lt 10) { & $add (T 'Spazio su disco' 'Disk space') 'ATTENZIONE' (T "$freeGb GB liberi: per installare o migrare ne servono 10." "$freeGb GB free: installing or migrating needs 10.") }
    else { & $add (T 'Spazio su disco' 'Disk space') 'OK' (T "$freeGb GB liberi." "$freeGb GB free.") }

    $pendingList = Test-PendingReboot
    if ($pendingList.Count -gt 0) { & $add (T 'Riavvio di Windows' 'Windows restart') 'ATTENZIONE' (T "In sospeso ($($pendingList -join ', '))." "Pending ($($pendingList -join ', ')).") }
    else { & $add (T 'Riavvio di Windows' 'Windows restart') 'OK' (T 'Non necessario.' 'Not needed.') }

    try {
        $ev = @(Get-WinEvent -FilterHashtable @{ LogName = 'Application'; Id = 1000; StartTime = (Get-Date).AddDays(-7) } -ErrorAction Stop |
            Where-Object { $_.Properties.Count -gt 0 -and [string]$_.Properties[0].Value -match '^(WINWORD|EXCEL|POWERPNT|OUTLOOK|MSACCESS|ONENOTE|VISIO|WINPROJ|OfficeClickToRun)\.EXE$' })
        if ($ev.Count -gt 0) {
            $top = ($ev | Group-Object { [string]$_.Properties[0].Value } | Sort-Object Count -Descending | ForEach-Object { "$($_.Name) x$($_.Count)" }) -join ', '
            & $add (T 'Arresti anomali (7 giorni)' 'Crashes (7 days)') 'ATTENZIONE' $top
        }
        else { & $add (T 'Arresti anomali (7 giorni)' 'Crashes (7 days)') 'OK' (T 'Nessuno.' 'None.') }
    }
    catch { & $add (T 'Arresti anomali (7 giorni)' 'Crashes (7 days)') 'OK' (T 'Nessuno.' 'None.') }   # Get-WinEvent da' errore quando non trova eventi
    return , $list.ToArray()
}

function Invoke-Diagnosis {
    Write-Log (T '--- DIAGNOSTICA OFFICE (sola lettura) ---' '--- OFFICE DIAGNOSTICS (read-only) ---') 'STEP'
    $diag = Get-OfficeDiagnosis
    foreach ($d in $diag) {
        $lvl = switch ($d.Esito) { 'OK' { 'OK' } 'ERRORE' { 'ERRORE' } default { 'WARN' } }
        Write-Log "$($d.Controllo): $($d.Dettaglio)" $lvl
    }
    Save-OfficeState -Diagnosis $diag
    $ko = @($diag | Where-Object { $_.Esito -eq 'ERRORE' }).Count
    $warn = @($diag | Where-Object { $_.Esito -eq 'ATTENZIONE' }).Count
    Write-Log (T "Diagnostica conclusa: $ko problemi, $warn avvisi." "Diagnostics finished: $ko problems, $warn warnings.")
}

function Save-OfficeState {
    # Fotografia JSON dello stato, letta dall'interfaccia grafica
    param([object[]]$Diagnosis = $null)
    try {
        $c2r = Get-OfficeC2R
        $msiList = Get-OfficeMsi
        $licList = Get-OfficeLicense
        $vnextList = Get-VNextLicense
        $langList = Get-OfficeLanguage
        $state = [ordered]@{
            Data        = Get-Date -Format 's'
            Script      = $ScriptVersion
            Hardware    = Get-HardwareInfo
            Office      = $c2r
            Lingue      = @($langList)
            Msi         = @($msiList | Select-Object Nome, Versione)
            Licenze     = @($licList | Select-Object Nome, Tipo, Ultime5, Stato, ProdottoId)
            LicenzeM365 = @($vnextList)
            Diagnosi    = @($Diagnosis | Where-Object { $_ })
        }
        $tmp = "$StateFile.tmp"
        [IO.File]::WriteAllText($tmp, ($state | ConvertTo-Json -Depth 5), (New-Object System.Text.UTF8Encoding($false)))
        Move-Item -LiteralPath $tmp -Destination $StateFile -Force
    }
    catch { Write-Log (T "Stato per l'interfaccia grafica non salvato (non critico): $($_.Exception.Message)" "State for the graphical interface not saved (not critical): $($_.Exception.Message)") 'WARN' }
}

# ==========================================================================================
# 4f. AGGIORNAMENTI
# ==========================================================================================
function Invoke-C2RUpdate {
    param([string]$ToVersion)
    $force = if ($ForzaChiusura) { 'True' } else { 'False' }
    $cmdLine = "/update user displaylevel=False updatepromptuser=False forceappshutdown=$force"
    if ($ToVersion) { $cmdLine += " updatetoversion=$ToVersion" }
    return Invoke-C2RTool -ExeName 'OfficeC2RClient.exe' -Arguments $cmdLine
}

function Invoke-Update {
    Write-Log (T '--- AGGIORNAMENTO OFFICE ---' '--- UPDATING OFFICE ---') 'STEP'
    $c2r = Get-RequiredC2R
    if ($c2r.VersioneBloccata) { Write-Log (T "Versione bloccata alla $($c2r.VersioneBloccata): usa RiprendiAggiornamenti per tornare alla piu' recente." "Version pinned to $($c2r.VersioneBloccata): use ResumeUpdates to go back to the latest one.") 'WARN' }
    Assert-MaintenanceReady
    Write-Log (T "Versione attuale: $($c2r.Versione), canale $($c2r.Canale)." "Current version: $($c2r.Versione), channel $($c2r.Canale).")
    $code = Invoke-C2RUpdate
    if ($Simula) { return 0 }
    $after = Get-OfficeC2R
    if ($after.Versione -ne $c2r.Versione) { Write-Log (T "Office aggiornato: $($c2r.Versione) -> $($after.Versione)." "Office updated: $($c2r.Versione) -> $($after.Versione).") 'OK' }
    elseif ($code -eq 0) { Write-Log (T "Versione invariata ($($after.Versione)): Office e' gia' aggiornato, oppure l'aggiornamento si completera' alla chiusura delle app." "Version unchanged ($($after.Versione)): Office is already up to date, or the update will complete when the apps are closed.") 'OK' }
    else { Stop-Script 6 (T "Aggiornamento non riuscito (codice $code)." "Update failed (code $code).") }
    return 0
}

function Invoke-ChangeChannel {
    Write-Log (T '--- CAMBIO CANALE DI AGGIORNAMENTO ---' '--- CHANGING UPDATE CHANNEL ---') 'STEP'
    if (-not $ChannelInput) { Stop-Script 3 (T "Specifica 'canaleAggiornamento' (es. Current, MonthlyEnterprise, SemiAnnual)." "Set 'canaleAggiornamento' (e.g. Current, MonthlyEnterprise, SemiAnnual).") }
    $c2r = Get-RequiredC2R
    $perpetual = @($c2r.Prodotti | Where-Object { $_ -match '(2019|2021|2024)(Retail|Volume)$' })
    if ($perpetual.Count -gt 0) {
        Stop-Script 12 (T "$($perpetual -join ', '): il canale delle versioni 2019/2021/2024 e' fisso. Il cambio vale solo per Microsoft 365. Nulla e' stato modificato." "$($perpetual -join ', '): the channel of 2019/2021/2024 versions is fixed. It can only be changed for Microsoft 365. Nothing was changed.")
    }
    if ($Channel -match '^PerpetualVL') { Stop-Script 12 (T "Il canale $Channel e' riservato a Office Volume, non a Microsoft 365. Nulla e' stato modificato." "Channel $Channel is reserved for Office Volume, not Microsoft 365. Nothing was changed.") }
    if ($c2r.Canale -eq $Channel) { Write-Log (T "Office e' gia' sul canale $Channel`: nessuna azione." "Office is already on channel ${Channel}: nothing to do.") 'OK'; return 0 }
    Write-UpdatePolicyWarning
    Assert-MaintenanceReady
    Write-Log (T "Canale: $($c2r.Canale) -> $Channel" "Channel: $($c2r.Canale) -> $Channel")
    $enabled = if ($c2r.AggiornamentiAttivi) { 'TRUE' } else { 'FALSE' }
    $code = Invoke-OdtChange -Description (T 'Cambio canale' 'Channel change') -Body "  <Updates Enabled=`"$enabled`" Channel=`"$Channel`" />"
    if ($code -eq 0) { $null = Invoke-C2RUpdate }
    if ($Simula) { return 0 }
    $after = Get-OfficeC2R
    Write-Log (T "Canale impostato: $($after.Canale), versione $($after.Versione). La versione puo' cambiare al prossimo aggiornamento." "Channel set: $($after.Canale), version $($after.Versione). The version may change with the next update.") 'OK'
    return $code
}

function Invoke-ChangeVersion {
    Write-Log (T '--- RITORNO A UNA VERSIONE PRECISA DI OFFICE ---' '--- MOVING OFFICE TO AN EXACT VERSION ---') 'STEP'
    if ($TargetVersion -notmatch '^16\.0\.\d{4,5}\.\d{4,5}$') { Stop-Script 3 (T "Specifica 'versioneOffice' nel formato 16.0.12345.12345 (vedi la cronologia degli aggiornamenti Microsoft)." "Set 'versioneOffice' in the format 16.0.12345.12345 (see the Microsoft update history).") }
    $c2r = Get-RequiredC2R
    if ($c2r.Versione -eq $TargetVersion -and $c2r.VersioneBloccata -eq $TargetVersion) { Write-Log (T "Office e' gia' bloccato alla $TargetVersion`: nessuna azione." "Office is already pinned to ${TargetVersion}: nothing to do.") 'OK'; return 0 }
    Write-UpdatePolicyWarning
    Assert-MaintenanceReady
    if ([version]$TargetVersion -lt [version]$c2r.Versione) {
        Write-Log (T "Ritorno a una versione precedente ($($c2r.Versione) -> $TargetVersion): si perdono le correzioni di sicurezza successive. Riprendi gli aggiornamenti appena possibile." "Going back to an earlier version ($($c2r.Versione) -> $TargetVersion): later security fixes are lost. Resume updates as soon as possible.") 'WARN'
    }
    $code = Invoke-OdtChange -Description (T "Blocco alla versione $TargetVersion" "Pinning to version $TargetVersion") -Body "  <Updates Enabled=`"TRUE`" TargetVersion=`"$TargetVersion`" />"
    if ($code -eq 0) { $null = Invoke-C2RUpdate -ToVersion $TargetVersion }
    if ($Simula) { return 0 }
    $after = Get-OfficeC2R
    if ($after.Versione -ne $TargetVersion) {
        # Un blocco su una versione non disponibile fermerebbe anche gli aggiornamenti di sicurezza: si rimette com'era
        $null = Invoke-OdtChange -Description (T 'Ripristino del blocco precedente' 'Restoring the previous pin') -Body "  <Updates Enabled=`"$(if ($c2r.AggiornamentiAttivi) { 'TRUE' } else { 'FALSE' })`" TargetVersion=`"$($c2r.VersioneBloccata)`" />"
        Stop-Script 3 (T "Office e' rimasto alla $($after.Versione): la $TargetVersion non e' disponibile sul canale $($after.Canale). Cerca una build di quel canale nella cronologia degli aggiornamenti Microsoft. Le impostazioni di aggiornamento sono state rimesse com'erano." "Office stayed on $($after.Versione): $TargetVersion is not available on channel $($after.Canale). Look for a build of that channel in the Microsoft update history. The update settings were put back as they were.")
    }
    Write-Log (T "Office e' ora alla versione $TargetVersion e ci restera' fino a RiprendiAggiornamenti." "Office is now on version $TargetVersion and will stay there until ResumeUpdates.") 'OK'
    return $code
}

function Invoke-UpdateSwitch {
    param([bool]$Enable)
    Write-Log $(if ($Enable) { (T '--- RIPRESA AGGIORNAMENTI OFFICE ---' '--- RESUMING OFFICE UPDATES ---') } else { (T '--- SOSPENSIONE AGGIORNAMENTI OFFICE ---' '--- PAUSING OFFICE UPDATES ---') }) 'STEP'
    $c2r = Get-RequiredC2R
    if ($c2r.AggiornamentiAttivi -eq $Enable -and ($Enable -eq $false -or -not $c2r.VersioneBloccata)) {
        Write-Log (T "Aggiornamenti gia' $(if ($Enable) { 'attivi' } else { 'sospesi' }): nessuna azione." "Updates already $(if ($Enable) { 'on' } else { 'paused' }): nothing to do.") 'OK'
        return 0
    }
    Write-UpdatePolicyWarning
    if ($Enable) { $body = '  <Updates Enabled="TRUE" TargetVersion="" />'; $what = (T 'Ripresa aggiornamenti' 'Resuming updates') }
    else { $body = '  <Updates Enabled="FALSE" />'; $what = (T 'Sospensione aggiornamenti' 'Pausing updates') }
    $code = Invoke-OdtChange -Description $what -Body $body
    if ($Simula) { return 0 }
    $after = Get-OfficeC2R
    if ($after.AggiornamentiAttivi -ne $Enable) { Stop-Script 6 (T "$what non riuscita: l'impostazione non risulta cambiata." "$what failed: the setting did not change.") }
    if (-not $Enable) { Write-Log (T 'Senza aggiornamenti Office resta esposto a falle di sicurezza: riprendili appena possibile.' 'Without updates Office is exposed to security flaws: resume them as soon as possible.') 'WARN' }
    Write-Log (T "$what completata." "$what completed.") 'OK'
    return $code
}

# ==========================================================================================
# 4g. MODIFICHE MIRATE (lingue, app, singoli prodotti)
# ==========================================================================================
function Get-OfficeLanguage {
    # Coppie prodotto/lingua dalle chiavi Uninstall di Click-to-Run, es. "O365BusinessRetail - it-it"
    $root = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall'
    $found = @()
    foreach ($k in (Get-ChildItem -LiteralPath $root -ErrorAction SilentlyContinue)) {
        if ($k.PSChildName -match '^([A-Za-z0-9]+) - ([a-z]{2,3}(-[a-z0-9]{2,4}){1,2})$') {
            $prod = $Matches[1]; $lang = $Matches[2].ToLowerInvariant()
            if ([string]$k.GetValue('UninstallString') -match 'OfficeClickToRun\.exe') {
                $found += [pscustomobject]@{ Prodotto = $prod; Lingua = $lang }
            }
        }
    }
    return , $found
}

function Assert-TargetLanguage {
    if ($TargetLanguage -notmatch '^[a-z]{2,3}(-[a-z0-9]{2,4}){1,2}$') { Stop-Script 3 (T "Specifica 'linguaModifica' (es. en-us, de-de). Nulla e' stato modificato." "Set 'linguaModifica' (e.g. en-us, de-de). Nothing was changed.") }
}

function Invoke-AddLanguage {
    Write-Log (T '--- AGGIUNTA LINGUA A OFFICE ---' '--- ADDING A LANGUAGE TO OFFICE ---') 'STEP'
    Assert-TargetLanguage
    $c2r = Get-RequiredC2R
    $langList = Get-OfficeLanguage
    if (@($langList | Where-Object { $_.Lingua -eq $TargetLanguage }).Count -gt 0) { Write-Log (T "La lingua $TargetLanguage e' gia' installata: nessuna azione." "Language $TargetLanguage is already installed: nothing to do.") 'OK'; return 0 }
    $ch = Get-RequiredChannel $c2r
    Assert-MaintenanceReady
    $edition = if ($c2r.Piattaforma -eq 'x86') { '32' } else { '64' }
    $code = Invoke-OdtChange -Description (T "Aggiunta lingua $TargetLanguage" "Adding language $TargetLanguage") -Body @"
  <Add OfficeClientEdition="$edition" Channel="$ch" Version="MatchInstalled">
    <Product ID="LanguagePack">
      <Language ID="$(ConvertTo-XmlValue $TargetLanguage)" />
    </Product>
  </Add>
"@
    if ($Simula) { return 0 }
    $langList = Get-OfficeLanguage
    if (@($langList | Where-Object { $_.Lingua -eq $TargetLanguage }).Count -eq 0) { Stop-Script 6 (T "La lingua $TargetLanguage non risulta installata: potrebbe non essere supportata da Office." "Language $TargetLanguage does not appear as installed: Office may not support it.") }
    Write-Log (T "Lingua $TargetLanguage aggiunta. Si sceglie in Word: File > Opzioni > Lingua." "Language $TargetLanguage added. Choose it in Word: File > Options > Language.") 'OK'
    return $code
}

function Invoke-RemoveLanguage {
    Write-Log (T '--- RIMOZIONE LINGUA DA OFFICE ---' '--- REMOVING A LANGUAGE FROM OFFICE ---') 'STEP'
    Assert-TargetLanguage
    $null = Get-RequiredC2R
    $langList = Get-OfficeLanguage
    $targets = @($langList | Where-Object { $_.Lingua -eq $TargetLanguage })
    if ($targets.Count -eq 0) { Write-Log (T "La lingua $TargetLanguage non e' installata: nessuna azione." "Language $TargetLanguage is not installed: nothing to do.") 'OK'; return 0 }
    foreach ($t in $targets) {
        if ($t.Prodotto -eq 'LanguagePack') { continue }
        $others = @($langList | Where-Object { $_.Prodotto -eq $t.Prodotto -and $_.Lingua -ne $TargetLanguage })
        if ($others.Count -eq 0) { Stop-Script 12 (T "$TargetLanguage e' l'unica lingua di $($t.Prodotto): rimuoverla disinstallerebbe il prodotto. Aggiungi prima un'altra lingua. Nulla e' stato modificato." "$TargetLanguage is the only language of $($t.Prodotto): removing it would uninstall the product. Add another language first. Nothing was changed.") }
    }
    Assert-MaintenanceReady
    $products = ($targets | ForEach-Object { "    <Product ID=`"$($_.Prodotto)`">`r`n      <Language ID=`"$TargetLanguage`" />`r`n    </Product>" }) -join "`r`n"
    $code = Invoke-OdtChange -Description (T "Rimozione lingua $TargetLanguage" "Removing language $TargetLanguage") -Body "  <Remove All=`"FALSE`">`r`n$products`r`n  </Remove>"
    if ($Simula) { return 0 }
    $langList = Get-OfficeLanguage
    if (@($langList | Where-Object { $_.Lingua -eq $TargetLanguage }).Count -gt 0) { Stop-Script 6 (T "La lingua $TargetLanguage risulta ancora installata." "Language $TargetLanguage is still installed.") }
    Write-Log (T "Lingua $TargetLanguage rimossa." "Language $TargetLanguage removed.") 'OK'
    return $code
}

function Invoke-ChangeApps {
    # Reinvia a ODT lo stesso prodotto con il nuovo elenco di app escluse: le altre vengono aggiunte, quelle escluse rimosse.
    Write-Log (T '--- MODIFICA DELLE APP INSTALLATE ---' '--- CHANGING THE INSTALLED APPS ---') 'STEP'
    $c2r = Get-RequiredC2R
    $suites = @((Get-LicensedProduct $c2r) | ForEach-Object { $_ } | Where-Object { $_ -notmatch '^(Visio|Project)' })
    if ($ProductExplicit) { $suites = @($suites | Where-Object { $_ -ieq $Product }) }
    if ($suites.Count -ne 1) { Stop-Script 3 (T "Indica in 'prodottoOffice' quale prodotto modificare tra quelli installati: $($c2r.Prodotti -join ', '). Nulla e' stato modificato." "Set 'prodottoOffice' to the installed product to change: $($c2r.Prodotti -join ', '). Nothing was changed.") }
    $suite = $suites[0]
    $langList = Get-OfficeLanguage
    $langs = @($langList | Where-Object { $_.Prodotto -eq $suite } | ForEach-Object { $_.Lingua } | Select-Object -Unique)
    if ($langs.Count -eq 0) { Stop-Script 6 (T "Lingue di $suite non leggibili. Nulla e' stato modificato." "Languages of $suite not readable. Nothing was changed.") }
    $before = @($c2r.AppEscluse | Where-Object { $_.Prodotto -eq $suite } | ForEach-Object { $_.App })
    $same = (@($before | ForEach-Object { $_.ToLowerInvariant() } | Sort-Object) -join ',') -eq (@($ExcludeApps | ForEach-Object { $_.ToLowerInvariant() } | Sort-Object) -join ',')
    if ($same) { Write-Log (T "Le app escluse di $suite sono gia' quelle richieste: nessuna azione." "The excluded apps of $suite are already the requested ones: nothing to do.") 'OK'; return 0 }
    Write-Log (T "$suite, app escluse: $(if ($before.Count) { $before -join ', ' } else { '(nessuna)' }) -> $(if ($ExcludeApps.Count) { $ExcludeApps -join ', ' } else { '(nessuna)' })" "$suite, excluded apps: $(if ($before.Count) { $before -join ', ' } else { '(none)' }) -> $(if ($ExcludeApps.Count) { $ExcludeApps -join ', ' } else { '(none)' })")
    $ch = Get-RequiredChannel $c2r
    Assert-MaintenanceReady
    $edition = if ($c2r.Piattaforma -eq 'x86') { '32' } else { '64' }
    # Per la documentazione ODT il nuovo elenco sostituisce il precedente solo se si indicano tutte le lingue installate
    $inner = @($langs | ForEach-Object { "      <Language ID=`"$_`" />" }) + @($ExcludeApps | ForEach-Object { "      <ExcludeApp ID=`"$_`" />" })
    $code = Invoke-OdtChange -Description (T 'Modifica delle app' 'Changing apps') -Body @"
  <Add OfficeClientEdition="$edition" Channel="$ch" Version="MatchInstalled">
    <Product ID="$suite">
$($inner -join "`r`n")
    </Product>
  </Add>
"@
    if ($Simula) { return 0 }
    Write-Log (T "App di $suite aggiornate." "Apps of $suite updated.") 'OK'
    return $code
}

function Invoke-RemoveProduct {
    Write-Log (T '--- RIMOZIONE DI UN SINGOLO PRODOTTO ---' '--- REMOVING A SINGLE PRODUCT ---') 'STEP'
    if (-not $ProductExplicit) { Stop-Script 3 (T "Specifica in 'prodottoOffice' il prodotto da rimuovere (es. VisioPro2021Volume). Nulla e' stato modificato." "Set 'prodottoOffice' to the product to remove (e.g. VisioPro2021Volume). Nothing was changed.") }
    $c2r = Get-RequiredC2R
    $target = $c2r.Prodotti | Where-Object { $_ -ieq $Product } | Select-Object -First 1
    if (-not $target) { Stop-Script 10 (T "$Product non e' installato. Prodotti presenti: $($c2r.Prodotti -join ', '). Nulla e' stato modificato." "$Product is not installed. Products present: $($c2r.Prodotti -join ', '). Nothing was changed.") }
    $licensed = Get-LicensedProduct $c2r
    if (@($licensed | Where-Object { $_ -ine $target }).Count -eq 0) { Stop-Script 12 (T "$target e' l'unico prodotto Office: per toglierlo usa Disinstalla. Nulla e' stato modificato." "$target is the only Office product: use Uninstall to remove it. Nothing was changed.") }
    Assert-MaintenanceReady
    if (-not $Simula) { Save-LicenseSnapshot -Reason 'PrimaRimozioneProdotto' }
    $code = Invoke-OdtChange -Description (T "Rimozione di $target" "Removal of $target") -Body "  <Remove All=`"FALSE`">`r`n    <Product ID=`"$target`" />`r`n  </Remove>"
    if ($Simula) { return 0 }
    $after = Get-OfficeC2R
    if ($after -and ($after.Prodotti -contains $target)) { Stop-Script 6 (T "$target risulta ancora installato." "$target is still installed.") }
    Write-Log (T "$target rimosso. Restano: $(if ($after) { $after.Prodotti -join ', ' }). La sua eventuale chiave si toglie con RimuoviChiave." "$target removed. Staying: $(if ($after) { $after.Prodotti -join ', ' }). Its key, if any, is removed with RemoveKey.") 'OK'
    return $code
}

# ==========================================================================================
# 5. MAIN
# ==========================================================================================
try {
    Initialize-Logging
}
catch {
    Write-Host (T "Impossibile creare la cartella log in $LogDir : $($_.Exception.Message) - proseguo solo con output a video." "Could not create the log folder in $LogDir - $($_.Exception.Message) - continuing with screen output only.")
}

Write-Log (T "=== AVVIO $ScriptName v$ScriptVersion ($ScriptDate) ===" "=== START $ScriptName v$ScriptVersion ($ScriptDate) ===") 'STEP'
Write-Log (T "Host: $env:COMPUTERNAME | Utente: $([Security.Principal.WindowsIdentity]::GetCurrent().Name) | PS $($PSVersionTable.PSVersion) | 64 bit: $([Environment]::Is64BitProcess)" "Host: $env:COMPUTERNAME | User: $([Security.Principal.WindowsIdentity]::GetCurrent().Name) | PS $($PSVersionTable.PSVersion) | 64-bit: $([Environment]::Is64BitProcess)")
Write-Log "Log: $LogFile"

try {
    # --- Privilegi ---
    $principal = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
    if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
        Stop-Script 2 (T 'Lo script richiede privilegi di amministratore o SYSTEM (in NinjaOne: Run As = System).' 'The script needs administrator or SYSTEM privileges (in NinjaOne: Run As = System).')
    }

    Protect-BaseDir

    # --- Esecuzione singola ---
    $script:Mutex = New-Object System.Threading.Mutex($false, 'Global\OfficeManagerNinjaOne')
    try { $script:HasMutex = $script:Mutex.WaitOne(0) }
    catch [System.Threading.AbandonedMutexException] { $script:HasMutex = $true }
    if (-not $script:HasMutex) { Stop-Script 7 (T "Un'altra esecuzione di $ScriptName e' gia' in corso su questo PC." "Another run of $ScriptName is already in progress on this PC.") }

    # --- TLS 1.2 per sistemi datati ---
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    } catch { Write-Log (T 'Impossibile forzare TLS 1.2.' 'Could not enforce TLS 1.2.') 'WARN' }

    # --- Risoluzione impostazioni (parametri > variabili NinjaOne > predefiniti) ---
    $Action         = Resolve-Setting $Azione              'azione'              $null
    $Last5          = Resolve-Setting $UltimeCinqueCifre   'ultimeCinqueCifre'   $null
    $Product        = Resolve-Setting $ProdottoOffice      'prodottoOffice'      'Rileva'
    $ChannelInput   = Resolve-Setting $CanaleAggiornamento 'canaleAggiornamento' $null
    $Language       = Resolve-Setting $Lingua              'lingua'              'it-it'
    $Arch           = Resolve-Setting $Architettura        'architettura'        'Rileva'
    # NinjaOne passa sempre il valore predefinito di un dropdown: per questo "nessuna scelta" si esprime con Rileva/Auto
    $ArchExplicit   = ($Arch -notmatch '^(?i)(Rileva|Auto|Detect)$')
    if (-not $ArchExplicit) {
        $c2rArch = Get-OfficeC2R
        if ($c2rArch -and $c2rArch.Piattaforma -eq 'x86') { $Arch = '32' } else { $Arch = '64' }
    }
    $ExcludeRaw     = Resolve-Setting $AppEscluse          'appEscluse'          'OneDrive,Lync'
    if ($ExcludeRaw -in @('Nessuna', 'None')) { $ExcludeRaw = '' }
    $RepairType     = Resolve-Setting $TipoRiparazione     'tipoRiparazione'     'Rapida'
    $TargetVersion  = Resolve-Setting $VersioneOffice      'versioneOffice'      ''
    $TargetLanguage = (Resolve-Setting $LinguaModifica     'linguaModifica'      '').ToLowerInvariant()
    $CleanVersion   = Resolve-Setting $VersionePulizia     'versionePulizia'     ''
    $OfflineRoot    = (Resolve-Setting $CartellaOffline    'cartellaOffline'     '').Replace('/', '\')
    # Ogni valore si puo' scrivere anche in inglese; da qui in poi il motore usa solo quelli italiani
    if ($Product -ieq 'Detect') { $Product = 'Rileva' }
    if ($Last5 -ieq 'ALL') { $Last5 = 'TUTTE' }
    if ($CleanVersion -ieq 'All') { $CleanVersion = 'Tutte' }
    if ($RepairType -ieq 'Quick') { $RepairType = 'Rapida' } elseif ($RepairType -ieq 'Full') { $RepairType = 'Completa' }
    $ProductExplicit = ($Product -ine 'Rileva')
    $ProductKey     = Resolve-Setting $ChiaveProdotto      'chiaveProdotto'      $null
    $CustomField    = Resolve-Setting $CampoPersonalizzato 'campoPersonalizzato' $null
    $OdtUrlCustom   = Resolve-Setting $UrlOdt              'urlOdt'              $null
    $ForzaChiusura  = Resolve-Flag $ChiudiAppOffice.IsPresent 'chiudiAppOffice'
    $RemoveMsiFlag  = Resolve-Flag $RimuoviMsi.IsPresent      'rimuoviMsi'
    $Simula         = Resolve-Flag $Simulazione.IsPresent     'simulazione'

    # --- Validazione ---
    $validActions = @($ActionNames.Keys)
    # Sinonimi con i nomi dei vecchi script separati
    $aliases = @{ 'Recupera' = 'Audit'; 'RecuperaLicenza' = 'Audit'; 'Disattiva' = 'RimuoviChiave'; 'DisattivaLicenza' = 'RimuoviChiave' }
    foreach ($k in $validActions) { $aliases[$ActionNames[$k]] = $k }
    foreach ($k in @($aliases.Keys)) { if ($Action -ieq $k) { $Action = $aliases[$k] } }
    if ($MessageLanguage -and $MessageLanguage -notmatch '^\s*(Auto|Rileva|Detect|it|it-..|Italian|Italiano|en|en-..|English|Inglese)\s*$') {
        Stop-Script 3 (T "linguaMessaggi '$MessageLanguage' non valida (Auto, Italiano o English)." "Invalid linguaMessaggi '$MessageLanguage' (Auto, Italiano or English).")
    }
    if (-not $Action) { Stop-Script 3 (T "Azione non specificata. Imposta la variabile 'azione' ($($validActions -join ', '))." "Action not set. Set the 'azione' variable ($((@($validActions | ForEach-Object { Get-ActionName $_ })) -join ', ')).") }
    $match = $validActions | Where-Object { $_ -ieq $Action } | Select-Object -First 1
    if (-not $match) { Stop-Script 3 (T "Azione '$Action' non valida. Valori ammessi: $($validActions -join ', ')." "Invalid action '$Action'. Allowed values: $((@($validActions | ForEach-Object { Get-ActionName $_ })) -join ', ').") }
    $Action = $match

    if ($Product -ieq 'Rileva') {
        if ($Action -in @('Installa', 'Migra', 'PreparaOffline')) {
            $detected = Resolve-DetectedProduct
            if (-not $detected) {
                Stop-Script 3 (T "prodottoOffice = Rileva, ma sul PC non c'e' una licenza o un prodotto Office univoco. Indica il Product ID (es. HomeBusiness2019Retail, ProPlus2021Volume)." "prodottoOffice = Detect, but this PC does not have a single Office license or product. Set the Product ID (e.g. HomeBusiness2019Retail, ProPlus2021Volume).")
            }
            $Product = $detected
        }
        else { $Product = 'HomeBusiness2024Retail' }   # non usato dalle altre azioni (vedi $ProductExplicit)
    }
    if ($Product -notmatch '^[A-Za-z0-9]+(Retail|Volume)$') {
        Stop-Script 3 (T "Product ID '$Product' non valido (es. HomeBusiness2019Retail, ProPlus2021Volume, HomeBusiness2024Retail, O365BusinessRetail)." "Invalid Product ID '$Product' (e.g. HomeBusiness2019Retail, ProPlus2021Volume, HomeBusiness2024Retail, O365BusinessRetail).")
    }
    if ($ChannelInput) { $Channel = $ChannelInput }
    elseif ($Product -match '2024Volume$') { $Channel = 'PerpetualVL2024' }
    elseif ($Product -match '2021Volume$') { $Channel = 'PerpetualVL2021' }
    elseif ($Product -match '2019Volume$') { $Channel = 'PerpetualVL2019' }
    else { $Channel = 'Current' }
    $validChannels = @('Current', 'CurrentPreview', 'BetaChannel', 'MonthlyEnterprise', 'SemiAnnual', 'SemiAnnualPreview',
                       'PerpetualVL2019', 'PerpetualVL2021', 'PerpetualVL2024')
    $chMatch = $validChannels | Where-Object { $_ -ieq $Channel } | Select-Object -First 1
    if (-not $chMatch) { Stop-Script 3 (T "Canale '$Channel' non valido. Valori ammessi: $($validChannels -join ', ')." "Invalid channel '$Channel'. Allowed values: $($validChannels -join ', ').") }
    $Channel = $chMatch
    if ($Product -match 'Volume$' -and $Channel -notmatch '^PerpetualVL') {
        Write-Log (T "Prodotto Volume con canale '$Channel': per le LTSC/Volume Microsoft richiede il canale PerpetualVL corrispondente." "Volume product with channel '$Channel': for LTSC/Volume, Microsoft requires the matching PerpetualVL channel.") 'WARN'
    }

    if ($Language -notmatch '^(MatchOS|MatchInstalled|MatchPreviousMSI|[a-zA-Z]{2,3}(-[a-zA-Z0-9]{2,4}){1,2})$') {
        Stop-Script 3 (T "Lingua '$Language' non valida (es. it-it, en-us, MatchOS)." "Invalid language '$Language' (e.g. it-it, en-us, MatchOS).")
    }
    $repairMatch = @('Rapida', 'Completa') | Where-Object { $_ -ieq $RepairType } | Select-Object -First 1
    if (-not $repairMatch) { Stop-Script 3 (T "tipoRiparazione '$RepairType' non valido (Rapida o Completa)." "Invalid tipoRiparazione '$RepairType' (Quick or Full).") }
    $RepairType = $repairMatch
    if ($Arch -notin @('64', '32')) { Stop-Script 3 (T "Architettura '$Arch' non valida (64 o 32)." "Invalid architecture '$Arch' (64 or 32).") }

    $ExcludeApps = @()
    foreach ($a in ($ExcludeRaw -split '[,\s]+' | Where-Object { $_ })) {
        $ok = $ValidExcludeIds | Where-Object { $_ -ieq $a } | Select-Object -First 1
        if ($ok) { $ExcludeApps += $ok } else { Write-Log (T "App da escludere '$a' sconosciuta: ignorata. Valori: $($ValidExcludeIds -join ', ')." "Unknown app to exclude '$a': ignored. Values: $($ValidExcludeIds -join ', ').") 'WARN' }
    }
    if ($ProductKey) {
        $ProductKey = $ProductKey.ToUpperInvariant()
        if ($ProductKey -notmatch '^([A-Z0-9]{5}-){4}[A-Z0-9]{5}$') { Stop-Script 3 (T 'Product key in formato non valido (atteso XXXXX-XXXXX-XXXXX-XXXXX-XXXXX).' 'Product key in an invalid format (expected XXXXX-XXXXX-XXXXX-XXXXX-XXXXX).') }
    }
    if ($OfflineRoot) {
        if ($OfflineRoot -notmatch '^([A-Za-z]:\\|\\\\[^\\]+\\[^\\]+)') { Stop-Script 3 (T "cartellaOffline '$OfflineRoot' non valida: serve un percorso completo, es. D:/Office oppure //server/office." "Invalid cartellaOffline '$OfflineRoot': a full path is needed, e.g. D:/Office or //server/office.") }
        $OfflineRoot = [IO.Path]::GetFullPath($OfflineRoot).TrimEnd('\')
        if ($OfflineRoot -match ':$') { $OfflineRoot += '\' }
    }
    if ($OdtUrlCustom -and $OdtUrlCustom -notmatch '^https://(download\.microsoft\.com|officecdn\.microsoft\.com)/') {
        Stop-Script 3 (T "urlOdt deve puntare a https://download.microsoft.com/ o https://officecdn.microsoft.com/." "urlOdt must point to https://download.microsoft.com/ or https://officecdn.microsoft.com/.")
    }

    Write-Log (T "Azione: $Action$(if ($Simula) { ' (SIMULAZIONE: nessuna modifica verra'' applicata)' })" "Action: $(Get-ActionName $Action)$(if ($Simula) { ' (DRY RUN: no changes will be made)' })") 'STEP'

    Write-Log ((T "Impostazioni: prodotto=$Product canale=$Channel lingua=$Language arch=$Arch escluse=$($ExcludeApps -join ',') " "Settings: product=$Product channel=$Channel language=$Language arch=$Arch excluded=$($ExcludeApps -join ',') ") +
               (T "ultimeCinqueCifre=$(if ($Last5) { $Last5 } else { '-' }) chiave=$(Get-MaskedKey $ProductKey) chiudiApp=$ForzaChiusura " "lastFive=$(if ($Last5) { $Last5 } else { '-' }) key=$(Get-MaskedKey $ProductKey) closeApps=$ForzaChiusura ") +
               (T "rimuoviMsi=$RemoveMsiFlag campo=$(if ($CustomField) { $CustomField } else { '-' }) urlOdt=$(if ($OdtUrlCustom) { 'personalizzato' } else { '-' }) " "removeMsi=$RemoveMsiFlag customField=$(if ($CustomField) { $CustomField } else { '-' }) urlOdt=$(if ($OdtUrlCustom) { 'custom' } else { '-' }) ") +
               "offline=$(if ($OfflineRoot) { $OfflineRoot } else { '-' })")

    $pending = Test-PendingReboot
    if ($pending.Count -gt 0) { Write-Log (T "Riavvio di Windows in sospeso ($($pending -join ', ')): puo' interferire con installazione/disinstallazione." "Windows restart pending ($($pending -join ', ')): it may interfere with installing/uninstalling.") 'WARN' }

    # --- Esecuzione ---
    $exitCode = 0
    switch ($Action) {
        'Audit'         { Invoke-Audit }
        'RimuoviChiave' { Invoke-RemoveKey }
        'Disinstalla'   { $exitCode = Invoke-Uninstall }
        'Installa'      { $exitCode = Invoke-Install }
        'Migra'         { $exitCode = Invoke-Migrate }
        'Ripara'                { $exitCode = Invoke-Repair }
        'Diagnostica'           { Invoke-Diagnosis }
        'AttivaChiave'          { Invoke-ActivateKey }
        'AzzeraAttivazione'     { Invoke-ResetActivation }
        'Aggiorna'              { $exitCode = Invoke-Update }
        'CambiaCanale'          { $exitCode = Invoke-ChangeChannel }
        'CambiaVersione'        { $exitCode = Invoke-ChangeVersion }
        'SospendiAggiornamenti' { $exitCode = Invoke-UpdateSwitch -Enable $false }
        'RiprendiAggiornamenti' { $exitCode = Invoke-UpdateSwitch -Enable $true }
        'AggiungiLingua'        { $exitCode = Invoke-AddLanguage }
        'RimuoviLingua'         { $exitCode = Invoke-RemoveLanguage }
        'ModificaApp'           { $exitCode = Invoke-ChangeApps }
        'RimuoviProdotto'       { $exitCode = Invoke-RemoveProduct }
        'PulisciResidui'        { $exitCode = Invoke-DeepClean }
        'PreparaOffline'        { Invoke-PrepareOffline }
    }

    if ($exitCode -eq 3010) { Stop-Script 3010 (T 'Operazione completata: e'' necessario un riavvio (lo script non riavvia mai il PC).' 'Operation completed: a restart is needed (the script never restarts the PC).') }
    Stop-Script 0 (T 'Operazione completata con successo.' 'Operation completed successfully.')
}
catch {
    Write-Log (T "Errore non gestito: $($_.Exception.Message)" "Unhandled error: $($_.Exception.Message)") 'ERRORE'
    Write-Log (T "Posizione: $($_.InvocationInfo.PositionMessage -replace "`r?`n", ' ')" "Location: $($_.InvocationInfo.PositionMessage -replace "`r?`n", ' ')") 'ERRORE'
    # Salva i log ODT e cancella la cartella di lavoro (il file XML puo' contenere la product key)
    try { Save-OdtLogs; Remove-WorkDir } catch { $null = $_ }
    Stop-Script 1 ''
}
