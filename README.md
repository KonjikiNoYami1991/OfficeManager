# Office Manager

🌐 [English](README.en.md) · **Italiano**

Il coltellino svizzero per **Microsoft Office** su Windows: installazione, migrazione, licenze, aggiornamenti, riparazione, lingue, app e pulizia. Si usa con una [finestra](#interfaccia-grafica), da riga di comando o tramite **NinjaOne RMM**.

Funziona con **Office 2019, 2021 e 2024** (Retail e Volume/LTSC) e con **Microsoft 365 Apps**, non solo con Office 2019 Home & Business.

> ⚖️ **Solo licenze legittime.** Lo script installa Office con l'Office Deployment Tool ufficiale Microsoft, legge e rimuove chiavi già presenti e, se gliene fornisci una, usa una product key regolare. **Non contiene né supporta attivatori, KMS non autorizzati o altri strumenti per aggirare le licenze.** Per usare Office serve sempre una licenza valida.

---

## Sommario

- [Interfaccia grafica](#interfaccia-grafica)
- [Funzionalità](#funzionalità)
- [Lingua](#lingua)
- [Requisiti](#requisiti)
- [Configurazione in NinjaOne](#configurazione-in-ninjaone)
- [Azioni](#azioni)
- [Scenari tipici con licenze 2019 e 2021](#scenari-tipici-con-licenze-2019-e-2021)
- [Product ID e canali](#product-id-e-canali)
- [Uso da riga di comando](#uso-da-riga-di-comando)
- [Codici di uscita](#codici-di-uscita)
- [Log](#log)
- [Protezione delle licenze](#protezione-delle-licenze)
- [Sicurezza](#sicurezza)
- [Limiti noti](#limiti-noti)
- [Esempi](#esempi)
- [Fonti](#fonti)

---

## Interfaccia grafica

Per lavorare direttamente su un PC, senza riga di comando:

1. scarica **`OfficeManager.exe`** dall'[ultima versione](https://github.com/KonjikiNoYami1991/OfficeManager/releases/latest);
2. fai doppio clic e conferma la richiesta di amministratore. Non c'è nulla da installare.

> [!NOTE]
> Il programma non è firmato digitalmente, quindi Windows può mostrare «PC protetto da Windows»: scegli **Ulteriori informazioni** e poi **Esegui comunque**. Se è attivo Controllo intelligente delle app (Windows 11), il programma [può essere bloccato](https://learn.microsoft.com/en-us/windows/apps/package-and-deploy/smartscreen-reputation) senza possibilità di scelta. I criteri aziendali possono fare lo stesso.
>
> Per controllare di avere il file originale, confronta il risultato di `Get-FileHash OfficeManager.exe` con `OfficeManager.exe.sha256`, nella stessa pagina.

In alternativa scarica **Source code (zip)**, estrailo e fai doppio clic su `Avvia-OfficeManager.bat`: si apre la stessa interfaccia.

![Panoramica, tema scuro](docs/img/panoramica-scuro.png)

| Tema chiaro | Tema intermedio |
|---|---|
| ![Installa e sostituisci, tema chiaro](docs/img/installa-chiaro.png) | ![Ripara e controlla, tema intermedio](docs/img/ripara-intermedio.png) |

Ogni operazione che modifica il PC chiede conferma e si può prima provare con **Prova senza modificare**. La finestra non ha una logica propria: usa `Office-Manager.ps1`, che il programma contiene già. In NinjaOne si continua a usare solo lo script, perché lì non c'è un desktop.

<details>
<summary>Com'è fatto il programma e come compilarlo</summary>

`OfficeManager.exe` contiene gli stessi due script di questa pagina, leggibili e non offuscati. All'avvio li copia in una cartella temporanea di `ProgramData` accessibile solo agli amministratori, e la elimina alla chiusura. GitHub lo compila a ogni release dal codice pubblico ([rilascio.yml](.github/workflows/rilascio.yml)).

Per compilarlo da te basta Windows, senza installare altro:

```powershell
powershell -ExecutionPolicy Bypass -File programma\Compila.ps1
```

Il file viene creato nella cartella `uscita`.
</details>

## Funzionalità

| | |
|---|---|
| 🔍 **Audit** | Identikit del PC (produttore, modello, seriale BIOS, MAC/IP, utente connesso), prodotti Office Click-to-Run e MSI, licenze Office con **ultimi 5 caratteri della chiave** e stato di attivazione |
| 🔑 **Rimozione chiave** | Rimuove una chiave specifica (ultimi 5 caratteri) o **TUTTE**, poi verifica che sia sparita davvero |
| 🧹 **Disinstallazione** | Rimuove tutti i prodotti Click-to-Run tramite ODT, segnala eventuali Office MSI rimasti |
| 📦 **Installazione** | Qualsiasi Product ID supportato da ODT, lingua, architettura, app escluse, product key opzionale |
| 🔁 **Migrazione** | Sostituisce il vecchio Office con il nuovo in un'unica esecuzione, scaricando prima il nuovo: se qualcosa va storto prima della sostituzione, il PC non resta senza Office |
| 🩹 **Riparazione e diagnostica** | Riparazione rapida o completa, controllo dello stato con consigli |
| 🔄 **Aggiornamenti** | Aggiorna subito, cambia canale, torna a una versione precisa, sospendi e riprendi |
| ✂️ **Modifiche mirate** | Lingue, singole app e singoli prodotti senza reinstallare tutto |
| 🧽 **Pulizia profonda** | Rimuove tutto Office o una sola versione, con chiavi e residui; azzera l'attivazione di Microsoft 365 |
| 💾 **Installazione offline** | Scarica Office una volta in una cartella, una chiavetta o una condivisione, poi lo installa senza Internet |
| 🧪 **Simulazione** | Mostra cosa farebbe (incluso l'XML di ODT) senza modificare nulla |
| 🏷️ **Custom Field** | Scrive il riepilogo delle licenze in un campo personalizzato NinjaOne |

Accorgimenti per l'uso in produzione:

- **Nessuna dipendenza da VBScript**: le licenze si leggono via CIM (`SoftwareLicensingProduct`). `ospp.vbs` serve solo da ripiego, perché Microsoft sta deprecando VBScript.
- **ODT verificato**: l'Office Deployment Tool si scarica da più fonti Microsoft, con controllo della **firma Authenticode "Microsoft Corporation"** e una cache locale di riserva.
- **Idempotente**: se il prodotto è già installato o la chiave è già assente, lo script non fa nulla.
- **Sicuro per l'utente**: se Word, Excel e simili sono aperti si ferma, a meno che tu non autorizzi esplicitamente la chiusura forzata.
- **Mai riavvii automatici**: se serve un riavvio, lo script lo segnala con il codice `3010`.
- **Robusto**: rilancio automatico a 64 bit, mutex contro le esecuzioni parallele, TLS 1.2 forzato, controllo dello spazio su disco.

## Lingua

| Dove | Come |
|---|---|
| Interfaccia | Segue Windows. Si cambia in **Impostazioni → Lingua** |
| Riga di comando | Segue Windows, oppure `-LinguaMessaggi Italiano` |
| NinjaOne (SYSTEM) | **Italiano, finché non imposti `linguaMessaggi` su `English`**: le automazioni create prima della versione 3.2.0 continuano a leggere gli stessi testi |

Con Windows in una lingua diversa dall'italiano si usa l'inglese. Codici di uscita e `stato.json` sono uguali nelle due lingue. Azioni, parametri e valori si possono scrivere anche in inglese ([elenco](README.en.md#command-line-usage)); le variabili NinjaOne hanno solo il nome italiano.

## Requisiti

- Windows 10/11 o Windows Server 2016 e successivi
- Windows PowerShell 5.1 (quello predefinito di NinjaOne)
- Esecuzione come **SYSTEM** o amministratore
- Per Installa, Disinstalla e Migra: accesso HTTPS a `www.microsoft.com`, `download.microsoft.com`, `officecdn.microsoft.com` e alla CDN di Office

## Configurazione in NinjaOne

1. **Administration → Library → Automation → Add → New Script**
2. Language **PowerShell**, Operating System **Windows**, Architecture **All**, Run As **System**
3. Incolla il contenuto di [`Office-Manager.ps1`](Office-Manager.ps1)
4. Aggiungi le **Script Variables** qui sotto (guida passo passo con tipo, opzioni e predefiniti di ognuna: [`examples/ninjaone-script-variables.md`](examples/ninjaone-script-variables.md)). NinjaOne le passa come variabili d'ambiente: il nome della variabile d'ambiente si ottiene dal nome visualizzato in *camelCase* (es. "Ultime Cinque Cifre" → `$env:ultimeCinqueCifre`). Se usi nomi diversi, controlla che la variabile d'ambiente risultante coincida con quella in tabella. Nei menu a tendina NinjaOne passa sempre il valore predefinito: per questo i predefiniti sono `Rileva`, che lascia decidere allo script.
5. Imposta un **timeout** adeguato: l'installazione scarica diversi GB (consigliati almeno 60 minuti per Installa e Migra).

| Nome variabile (display) | Variabile d'ambiente | Tipo | Valori / predefinito |
|---|---|---|---|
| Azione | `azione` | Dropdown, **obbligatoria** | `Audit`, `RimuoviChiave`, `Disinstalla`, `Installa`, `Migra` (accettati anche `Recupera` = Audit e `Disattiva` = RimuoviChiave) |
| Ultime Cinque Cifre | `ultimeCinqueCifre` | String | 5 caratteri, oppure `TUTTE` |
| Prodotto Office | `prodottoOffice` | Dropdown o String | predefinito `Rileva` (stesso prodotto della licenza presente) |
| Canale Aggiornamento | `canaleAggiornamento` | Dropdown | vuoto = automatico |
| Lingua | `lingua` | String | predefinito `it-it` (anche `MatchOS`) |
| Architettura | `architettura` | Dropdown | `Rileva` (predefinito: quella di Office già installato, altrimenti 64), `64` o `32` |
| App Escluse | `appEscluse` | String | predefinito `OneDrive,Lync` |
| Chiave Prodotto | `chiaveProdotto` | String | opzionale, `XXXXX-XXXXX-XXXXX-XXXXX-XXXXX` |
| Chiudi App Office | `chiudiAppOffice` | Checkbox | chiude Word/Excel aperti (⚠️ possibile perdita di dati) |
| Rimuovi MSI | `rimuoviMsi` | Checkbox | rimuove le vecchie versioni MSI durante l'installazione |
| Campo Personalizzato | `campoPersonalizzato` | String | nome di un Custom Field di tipo testo |
| Url Odt | `urlOdt` | String | link ODT alternativo, solo domini Microsoft |
| Tipo Riparazione | `tipoRiparazione` | Dropdown | `Rapida` (predefinito), `Completa` |
| Versione Office | `versioneOffice` | String | es. `16.0.12345.12345` |
| Lingua Modifica | `linguaModifica` | String | es. `en-us` |
| Versione Pulizia | `versionePulizia` | Dropdown | `Tutte`, `M365`, `2024`, `2021`, `2019`, `2016`, `2013`, `2010`, `2007` |
| Cartella Offline | `cartellaOffline` | String | es. `D:/Office` o `//server/office`, con barre dritte |
| Lingua Messaggi | `linguaMessaggi` | Dropdown | `Italiano` o `English`: lingua dell'output e del registro |
| Simulazione | `simulazione` | Checkbox | nessuna modifica, solo anteprima |

> NinjaOne non accetta alcuni caratteri speciali nelle variabili di testo (tra cui `| & ; $ > < \` ! \`): nessuno dei valori sopra li richiede.

**Consiglio:** crea più voci in libreria che puntano allo stesso script con preset diversi (es. "Office – Audit", "Office – Migra a 2024 H&B"), così i tecnici scelgono soltanto il dispositivo.

## Azioni

### Audit
Non modifica nulla. Ideale come attività pianificata insieme a `campoPersonalizzato`, per avere in NinjaOne l'inventario delle chiavi Office di ogni PC, ad esempio:
`Office 19 - 7KXYZ - Attivato - 2026-11-30 14:30`

### RimuoviChiave
Richiede `ultimeCinqueCifre`. Lo script:
- non fa nulla se sul PC non c'è alcuna chiave Office (esito `0`);
- si ferma con codice `10` ed elenca le chiavi presenti se quella indicata non esiste (così un errore di battitura non passa per un successo);
- con `TUTTE` rimuove ogni chiave Office.

> La rimozione locale **non avvisa Microsoft**. Per le licenze retail associate a un account Microsoft, il trasferimento su un altro PC segue le regole di attivazione di Microsoft.

### Disinstalla
ODT con `<Remove All="TRUE" />`. Rimuove **solo Office Click-to-Run**: le installazioni MSI (Office 2016 e precedenti da DVD o volume) vengono segnalate, non rimosse.

### Installa
Genera la configurazione ODT, la convalida e la esegue. Se il prodotto è già presente, non fa nulla. Se sul PC c'è già Office, installa solo se la combinazione è coerente (vedi [Protezione delle licenze](#protezione-delle-licenze)), altrimenti indica di usare `Migra`. Con `architettura = Rileva` (predefinito) usa quella già installata. Al termine riporta lo stato della licenza. Senza product key, l'utente attiva al primo avvio con l'account Microsoft associato alla licenza.

### Migra
Sostituisce l'Office installato con quello indicato in `prodottoOffice`, in un ordine pensato per **non lasciare mai il PC senza Office** per un problema prevedibile:

| Fase | Cosa fa | Se fallisce |
|---|---|---|
| 1. Controlli | Verifica la chiave indicata, almeno **10 GB** liberi, app Office chiuse. Nessuna modifica | Si ferma, nulla è stato toccato |
| 2. ODT | Scarica l'Office Deployment Tool e ne verifica la firma Microsoft | Si ferma, nulla è stato toccato |
| 3. Download | Scarica **tutto** il nuovo Office in `C:\ProgramData\OfficeManager\Source` | Si ferma, **il vecchio Office resta intatto** |
| 4. Sostituzione | Disinstalla il vecchio Office e installa il nuovo **dalla copia locale**, senza dipendere dalla rete | La copia locale viene conservata: basta rilanciare `Migra` |
| 5. Chiave | Solo a installazione riuscita, rimuove la vecchia chiave (`ultimeCinqueCifre`) | Codice `11` |

- Le chiavi da rimuovere vengono fissate nella fase 1: con `TUTTE`, la chiave del nuovo Office non viene mai toccata.
- Se la disinstallazione richiede un riavvio, lo script si ferma con `3010`: dopo il riavvio basta **rilanciare `Migra` con le stesse variabili**, che riusa la copia locale senza riscaricare.
- Se il nuovo prodotto è già l'unico installato, non fa nulla.
- La copia locale viene eliminata a installazione riuscita, e comunque dopo 7 giorni.
- Con `simulazione` mostra tutte le fasi e verifica anche che ODT sia scaricabile, ma non scarica Office.

**Cosa non fa:** non converte le licenze (una licenza 2019 resta 2019, per il 2024 ne serve una nuova) e non sposta dati: documenti e impostazioni restano nel profilo utente, perché la disinstallazione di Office non li cancella.

### Azioni di manutenzione

Valgono per un Office Click-to-Run già installato. Tutte rispettano `simulazione` e `chiudiAppOffice`.

| Azione | Cosa fa | Variabili |
|---|---|---|
| `Diagnostica` | Controlla servizio, file, licenze, criteri, rete, spazio, riavvii in sospeso e arresti anomali. Sola lettura | |
| `Ripara` | Riparazione `Rapida` (sul posto) o `Completa` (riscarica Office) | `tipoRiparazione` |
| `AttivaChiave` | Inserisce la **tua** chiave in un Office già presente e lo attiva sui server Microsoft | `chiaveProdotto` |
| `AzzeraAttivazione` | Azzera l'attivazione di Microsoft 365 per gli utenti collegati al PC: token, identità, credenziali Office e chiavi in abbonamento. Le altre licenze restano | |
| `Aggiorna` | Avvia subito l'aggiornamento | |
| `CambiaCanale` | Cambia canale (solo Microsoft 365: per 2019/2021/2024 è fisso) | `canaleAggiornamento` |
| `CambiaVersione` | Porta Office a una versione precisa e la tiene ferma, per esempio per tornare indietro | `versioneOffice` |
| `SospendiAggiornamenti`, `RiprendiAggiornamenti` | Ferma e riattiva gli aggiornamenti. Riprendi toglie anche il blocco di versione | |
| `AggiungiLingua`, `RimuoviLingua` | Lingue senza reinstallare. L'ultima lingua non si può togliere | `linguaModifica` |
| `ModificaApp` | Aggiunge o toglie singole app: `appEscluse` è il nuovo elenco completo, `Nessuna` per averle tutte | `appEscluse` |
| `RimuoviProdotto` | Toglie un solo prodotto, per esempio Visio | `prodottoOffice` |
| `PulisciResidui` | Rimuove tutto Office (`Tutte`) o una sola versione, con le sue chiavi. Con `Tutte` toglie anche residui e accessi salvati | `versionePulizia` |
| `PreparaOffline` | Scarica un pacchetto Office senza installare nulla su questo PC. Rilanciandola scarica solo i file nuovi | `cartellaOffline`, `prodottoOffice`, `lingua`, `architettura`, `canaleAggiornamento` |

### Installazione offline

![Pacchetto offline, tema scuro](docs/img/offline-scuro.png)

1. Su un PC con Internet: `PreparaOffline` con `cartellaOffline` e il prodotto scelto.
2. Sugli altri PC: `Installa` o `Migra` con la stessa `cartellaOffline` e gli **stessi** prodotto, lingua, architettura e canale. Se manca il pacchetto giusto lo script si ferma ed elenca quelli pronti.

Dopo l'installazione gli aggiornamenti arrivano da Internet come al solito. Per una cartella di rete usata da NinjaOne (SYSTEM), dai accesso in lettura agli **account computer** del dominio. Solo gli amministratori dovrebbero poter scrivere nella cartella.

## Scenari tipici con licenze 2019 e 2021

Pensati per chi continua a usare Office 2019 Home & Business o Office 2021 Professional Plus perché non ha licenze più recenti. Con `prodottoOffice = Rileva` (predefinito) lo script reinstalla **lo stesso prodotto della licenza presente**, senza rischio di installarne uno diverso.

| Scenario | Come fare |
|---|---|
| **Inventario**: quali PC hanno quale licenza | `Audit` (o `Recupera`) pianificato con `campoPersonalizzato`. Mostra anche il Product ID esatto, es. `HomeBusiness2019Retail` o `ProPlus2021Volume` |
| **Spostare una licenza da un PC vecchio a uno nuovo** | PC vecchio: `Audit`, poi `RimuoviChiave` (o `Disattiva`) con gli ultimi 5 caratteri, poi `Disinstalla`. PC nuovo: `Installa` con il Product ID letto in Audit e, se serve, `chiaveProdotto` |
| **Reinstallare o riparare Office** | `Disinstalla`, poi `Installa` con `Rileva` |
| **Passare da 32 a 64 bit mantenendo la licenza** | `Migra` con `Rileva` e `architettura = 64`: la chiave del prodotto non viene toccata |
| **Passare a Office 2024 quando avrete le licenze** | `Migra` con `prodottoOffice = HomeBusiness2024Retail` (o il prodotto acquistato) e `ultimeCinqueCifre` della vecchia chiave |

> ⚠️ Prima di rimuovere una chiave Retail assicurati di avere la **chiave completa** o l'account Microsoft a cui è associata: dal PC si leggono solo gli ultimi 5 caratteri. Per le chiavi MAK ogni nuova attivazione consuma un'attivazione del contratto.

> ℹ️ Office 2019 e 2021 sono fuori supporto: funzionano e le licenze restano valide, ma non ricevono più aggiornamenti di sicurezza. Lo script lo segnala senza impedire nulla. Microsoft potrebbe smettere di distribuire alcuni Product ID tramite ODT: in quel caso l'installazione fallisce con codice `5` e i log ODT lo indicano.

## Product ID e canali

Il canale si sceglie automaticamente in base al prodotto:

| Product ID (esempi) | Canale automatico |
|---|---|
| `HomeBusiness2024Retail` | `Current` |
| `HomeBusiness2021Retail`, `HomeBusiness2019Retail`, `ProPlus2021Retail` | `Current` |
| `O365BusinessRetail`, `O365ProPlusRetail` (Microsoft 365) | `Current` (modificabile, es. `MonthlyEnterprise`) |
| `ProPlus2024Volume`, `Standard2024Volume` | `PerpetualVL2024` |
| `ProPlus2021Volume`, `Standard2021Volume` | `PerpetualVL2021` |
| `ProPlus2019Volume`, `Standard2019Volume` | `PerpetualVL2019` |

L'elenco completo dei Product ID è nella [documentazione Microsoft](https://learn.microsoft.com/en-us/office365/troubleshoot/installation/product-ids-supported-office-deployment-click-to-run). Un Product ID sbagliato impedisce l'attivazione.

> ⚠️ **Ciclo di vita:** Office 2019 è fuori supporto dal **14/10/2025** e Office 2021 dal **13/10/2026**. Non ricevono più aggiornamenti di sicurezza: lo script lo segnala, e per le nuove installazioni conviene usare Office 2024 o Microsoft 365.

## Uso da riga di comando

Lo script funziona anche fuori da NinjaOne, da un prompt PowerShell con privilegi di amministratore:

```powershell
.\Office-Manager.ps1 -Azione Audit
```

```powershell
.\Office-Manager.ps1 -Azione RimuoviChiave -UltimeCinqueCifre 7KXYZ -Simulazione
```

```powershell
.\Office-Manager.ps1 -Azione Installa -ProdottoOffice ProPlus2024Volume -Lingua it-it -AppEscluse "Lync,Groove"
```

```powershell
.\Office-Manager.ps1 -Azione Migra -UltimeCinqueCifre TUTTE -ProdottoOffice HomeBusiness2024Retail -ChiudiAppOffice
```

I parametri da riga di comando hanno la precedenza sulle variabili d'ambiente.

## Codici di uscita

| Codice | Significato |
|---|---|
| `0` | Completato |
| `1` | Errore non gestito |
| `2` | Privilegi amministrativi mancanti |
| `3` | Parametri non validi |
| `4` | Office Deployment Tool non ottenibile o non firmato |
| `5` | ODT terminato con errore |
| `6` | Verifica post-operazione fallita |
| `7` | Un'altra esecuzione è già in corso |
| `8` | App Office aperte e chiusura forzata non autorizzata |
| `9` | Spazio su disco insufficiente (< 6 GB per Installa, < 10 GB per Migra) |
| `10` | Chiave indicata non trovata |
| `11` | Rimozione della chiave fallita |
| `12` | Bloccato per proteggere le licenze (prodotti, versioni o architettura incompatibili) |
| `13` | PC alimentato a batteria |
| `14` | Aggiornamento o riparazione di Office già in corso |
| `15` | Office non installato: azione non applicabile |
| `16` | Rimozione di un Office MSI non riuscita con lo strumento Microsoft Get Help |
| `17` | Operazione avviata ma non confermata entro il tempo previsto |
| `18` | Chiave non accettata o attivazione non riuscita |
| `3010` | Completato, riavvio necessario |

In NinjaOne puoi usare questi codici nelle condizioni e negli automatismi, ad esempio un'attività di riavvio pianificata se il codice è `3010`.

## Log

- Script: `C:\ProgramData\OfficeManager\Logs\Office-Manager_AAAAMMGG_HHMMSS.log` (vengono conservati gli ultimi 30)
- ODT: `C:\ProgramData\OfficeManager\Logs\ODT_AAAAMMGG_HHMMSS\`
- Cache ODT: `C:\ProgramData\OfficeManager\ODT\setup.exe`
- Copia locale di Office (solo Migra): `C:\ProgramData\OfficeManager\Source\` (eliminata a installazione riuscita o dopo 7 giorni)
- Istantanee delle licenze: `C:\ProgramData\OfficeManager\Licenze\Licenze_AAAAMMGG_HHMMSS_<motivo>.json` (ultime 100)

L'output compare anche nel registro attività di NinjaOne.

## Protezione delle licenze

Lo script è pensato per **non invalidare né sprecare licenze**. Prima di ogni operazione che le tocca:

| Situazione | Comportamento |
|---|---|
| Sul PC ci sono più prodotti con licenza (es. Office + Visio o Project) | `Migra` si ferma con `12`: li rimuoverebbe tutti, comprese licenze separate |
| `Installa` di una versione diversa da quella presente (es. 2024 accanto a 2019) | Si ferma con `12`: ODT riconfigurerebbe il prodotto esistente. Usa `Migra` |
| `Installa` che mescola Retail e Volume | Si ferma con `12` (eccezione: Visio/Project Volume accanto a Microsoft 365) |
| Architettura richiesta diversa da quella installata | Si ferma con `12`, perché cambiarla reinstallerebbe tutto. Se non indichi l'architettura, usa quella presente |
| Rimozione di una chiave **MAK** | Avviso: per riattivare servirà la chiave completa e verrà consumata un'altra attivazione |
| Rimozione di una chiave **Retail** | Avviso: dal PC si leggono solo 5 caratteri, serve la chiave completa o l'account Microsoft |
| Chiave di un prodotto ancora installato | Avviso: quel prodotto resterà senza licenza |
| `Migra` con `TUTTE` | Le chiavi da togliere sono fissate all'inizio: quella del nuovo Office non viene mai toccata |
| `Disinstalla` con Visio/Project presenti | Avviso esplicito prima della rimozione |

Inoltre:
- **Istantanea JSON** di prodotti e licenze (nome, tipo, ultimi 5 caratteri, stato) prima di ogni rimozione, disinstallazione o migrazione: resta una traccia di cosa c'era.
- **Audit** mostra il tipo di ogni licenza: Retail, Volume MAK, Volume KMS, Abbonamento, OEM.
- Dopo l'installazione lo script **riporta lo stato della licenza**: chiave installata e attivata, licenza volume, oppure attivazione a carico dell'utente.
- Le operazioni lunghe si bloccano se il PC è **a batteria** (`13`) o se è **in corso un aggiornamento di Office** (`14`, dopo 10 minuti di attesa): un'interruzione a metà lascerebbe Office danneggiato.

> Nessuno script può sapere quali licenze possiedi: la scelta del `prodottoOffice` giusto resta tua. Un Product ID diverso dalla licenza acquistata (es. Volume invece di Retail) installa un Office che non si attiverà.

## Sicurezza

- La **product key** non viene mai scritta per intero nei log (`XXXXX-XXXXX-XXXXX-XXXXX-ABCDE`), e il file XML che la contiene viene cancellato subito dopo l'installazione, anche in caso di errore.
- ⚠️ Le Script Variables di NinjaOne possono restare visibili nello storico delle attività. Per le chiavi Volume/MAK valuta di gestirle tramite i flussi di licensing aziendali invece che con le variabili.
- `urlOdt` accetta solo `download.microsoft.com` e `officecdn.microsoft.com`, e ogni eseguibile scaricato deve avere una firma Microsoft valida, altrimenti viene scartato.

## Limiti noti

- **Microsoft 365 con licenza utente** (licensing "vNext") non usa product key: Diagnostica la legge con lo script Microsoft `vnextdiag.ps1`, che vede solo l'utente che lo esegue. Da NinjaOne come SYSTEM la licenza dell'utente non compare.
- **Riparazione e cambio versione** usano comandi interni di Office (`OfficeClickToRun.exe`, `OfficeC2RClient.exe`) che Microsoft documenta solo in parte: potrebbero cambiare. La riparazione completa riscarica tutto e riattiva gli aggiornamenti sospesi.
- **AzzeraAttivazione** segue i [passaggi manuali Microsoft](https://learn.microsoft.com/en-us/office/troubleshoot/activation/reset-office-365-proplus-activation-state) e vale per gli utenti collegati in quel momento. Come SYSTEM non può togliere le password Office da Gestione credenziali. Gli account aziendali collegati a Windows non vengono scollegati: Office potrebbe rientrare da solo con quell'account.
- **PulisciResidui con un Office MSI** (2007-2016) usa ancora Get Help di Microsoft, che nelle prove di dicembre 2026 non funziona ([segnalato anche da altri](https://learn.microsoft.com/de-de/answers/questions/6079682/dokumentation-veraltet-und-nicht-verwendetbar)): in quel caso lo script si ferma con codice `16`. Accanto a Microsoft 365, `VisioProRetail` e `ProjectProRetail` contano come abbonamenti e si tolgono con `M365`, non con `2016`.
- La disinstallazione **non rimuove Office MSI**: usa `rimuoviMsi` durante un'installazione.
- Lo scraping della pagina del Download Center può smettere di funzionare se Microsoft cambia la pagina: in quel caso lo script passa automaticamente alle fonti successive e alla cache. Se necessario, valorizza `urlOdt`.
- I nomi delle variabili d'ambiente generati da NinjaOne vanno verificati alla prima configurazione: un test con `Azione = Audit` e `Simulazione` attiva basta per controllare.

## Esempi

Nella cartella [`examples/`](examples/) trovi la definizione completa delle variabili di script NinjaOne (nome, tipo, opzioni, predefinito), esempi da riga di comando e i file XML di ODT equivalenti a quelli generati dallo script, utili anche per installazioni manuali.

## Fonti

- [Product ID supportati da ODT](https://learn.microsoft.com/en-us/office365/troubleshoot/installation/product-ids-supported-office-deployment-click-to-run)
- [Opzioni di configurazione ODT](https://learn.microsoft.com/deployoffice/office-deployment-tool-configuration-options)
- [Panoramica Office Deployment Tool](https://learn.microsoft.com/deployoffice/overview-office-deployment-tool) · [Download ODT](https://www.microsoft.com/download/details.aspx?id=49117) · [Cronologia versioni ODT](https://learn.microsoft.com/officeupdates/odt-release-history)
- [Rimuovere Office MSI con RemoveMSI](https://learn.microsoft.com/deployoffice/upgrade-from-msi-version)
- [Office LTSC 2024 – deploy e canale PerpetualVL2024](https://learn.microsoft.com/office/ltsc/2024/deploy)
- [Classe WMI SoftwareLicensingProduct](https://msdn.microsoft.com/en-us/library/cc534596(v=vs.85)) · [UninstallProductKey](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/sppwmi/uninstallproductkey-softwarelicensingproduct)
- [Stato licenze Microsoft 365 (vnextdiag)](https://learn.microsoft.com/deployoffice/licensing-activation/vnextdiag)
- [Azzerare l'attivazione di Microsoft 365](https://learn.microsoft.com/en-us/office/troubleshoot/activation/reset-office-365-proplus-activation-state)
- Get Help da riga di comando: [panoramica](https://learn.microsoft.com/en-us/troubleshoot/microsoft-365/admin/miscellaneous/get-help-command-line-overview) · [azzerare l'attivazione](https://learn.microsoft.com/en-us/troubleshoot/microsoft-365/admin/miscellaneous/get-help-reset-office-activation) · [rimuovere Office](https://learn.microsoft.com/en-us/troubleshoot/microsoft-365/admin/miscellaneous/get-help-office-uninstall)
- [Cambiare canale di aggiornamento](https://learn.microsoft.com/en-US/deployoffice/updates/change-update-channels)
- [Deprecazione VBScript](https://techcommunity.microsoft.com/blog/Windows-ITPro-blog/vbscript-deprecation-timelines-and-next-steps/4148301)
- [Fine supporto Office 2021](https://learn.microsoft.com/en-us/lifecycle/announcements/office-ltsc-2021-end-of-support) · [Risorse fine supporto Office](https://learn.microsoft.com/en-us/deployoffice/endofsupport/resources)
- NinjaOne: [Variabili negli script](https://www.ninjaone.com/docs/endpoint-management/scripting-and-automation/using-variables-automation-scripts/) · [Tipi di variabili](https://www.ninjaone.com/docs/endpoint-management/scripting-and-automation/automation-script-variable-types/) · [Ninja-Property-Set](https://www.ninjaone.com/docs/endpoint-management/scripting-and-automation/command-line-interface-cli/powershell-ninja-property-set/)

## Licenza

[MIT](LICENSE)
