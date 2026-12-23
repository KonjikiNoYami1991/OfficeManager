# Variabili di script NinjaOne · NinjaOne Script Variables

🇮🇹 Come creare le **Script Variables** di `Office-Manager.ps1` in NinjaOne. Si aggiungono nell'editor dello script (**Administration → Library → Automation → script → Script Variables → Add**). All'esecuzione, NinjaOne mostra un modulo con questi campi e li passa allo script come variabili d'ambiente.

🇬🇧 How to create the **Script Variables** for `Office-Manager.ps1` in NinjaOne. Add them in the script editor (**Administration → Library → Automation → script → Script Variables → Add**). At run time NinjaOne shows a form with these fields and passes them to the script as environment variables.

> ⚠️ 🇮🇹 Il **Name** determina il nome della variabile d'ambiente (in *camelCase*): usa esattamente i nomi qui sotto, oppure verifica che la variabile risultante coincida con la colonna "Env". I valori sono stringhe; le checkbox arrivano come `true`/`false`.
> 🇬🇧 The **Name** determines the environment variable name (in *camelCase*): use exactly the names below, or check that the resulting variable matches the "Env" column. Values are strings; checkboxes arrive as `true`/`false`.

---

## Riepilogo · Summary

| # | Name | Env | Type | Mandatory | Default |
|---|---|---|---|---|---|
| 1 | Azione | `azione` | Drop-down | ✅ | `Audit` |
| 2 | Ultime Cinque Cifre | `ultimeCinqueCifre` | String/Text | ❌ | *(vuoto · empty)* |
| 3 | Prodotto Office | `prodottoOffice` | Drop-down | ❌ | `Rileva` |
| 4 | Canale Aggiornamento | `canaleAggiornamento` | Drop-down | ❌ | *(nessuno = automatico · none = automatic)* |
| 5 | Lingua | `lingua` | String/Text | ❌ | `it-it` |
| 6 | Architettura | `architettura` | Drop-down | ❌ | `Rileva` |
| 7 | App Escluse | `appEscluse` | String/Text | ❌ | `OneDrive,Lync` |
| 8 | Chiave Prodotto | `chiaveProdotto` | String/Text | ❌ | *(vuoto · empty)* |
| 9 | Chiudi App Office | `chiudiAppOffice` | Checkbox | — | ☐ |
| 10 | Rimuovi MSI | `rimuoviMsi` | Checkbox | — | ☐ |
| 11 | Campo Personalizzato | `campoPersonalizzato` | String/Text | ❌ | *(vuoto · empty)* |
| 12 | Url Odt | `urlOdt` | String/Text | ❌ | *(vuoto · empty)* |
| 13 | Simulazione | `simulazione` | Checkbox | — | ☐ |
| 14 | Tipo Riparazione | `tipoRiparazione` | Drop-down | ❌ | `Rapida` |
| 15 | Versione Office | `versioneOffice` | String/Text | ❌ | *(vuoto · empty)* |
| 16 | Lingua Modifica | `linguaModifica` | String/Text | ❌ | *(vuoto · empty)* |
| 17 | Versione Pulizia | `versionePulizia` | Drop-down | ❌ | *(nessuno · none)* |
| 18 | Cartella Offline | `cartellaOffline` | String/Text | ❌ | *(vuoto · empty)* |
| 19 | Lingua Messaggi | `linguaMessaggi` | Drop-down | ❌ | *(nessuno · none)* |

🇮🇹 Sono 18 variabili: NinjaOne ne consente al massimo 20 per script. Puoi ometterne qualcuna (es. `urlOdt`, `chiaveProdotto`): lo script usa i valori predefiniti. L'unica indispensabile è **Azione**.
🇬🇧 That's 18 variables: NinjaOne allows up to 20 per script. You can leave some out (e.g. `urlOdt`, `chiaveProdotto`): the script falls back to its defaults. The only essential one is **Azione**.

---

## Dettaglio · Details

### 1. Azione
| | |
|---|---|
| **Type** | Drop-down |
| **Mandatory** | ✅ |
| **Options** | `Audit` · `RimuoviChiave` · `Disinstalla` · `Installa` · `Migra` · `Ripara` · `Diagnostica` · `AttivaChiave` · `AzzeraAttivazione` · `Aggiorna` · `CambiaCanale` · `CambiaVersione` · `SospendiAggiornamenti` · `RiprendiAggiornamenti` · `AggiungiLingua` · `RimuoviLingua` · `ModificaApp` · `RimuoviProdotto` · `PulisciResidui` · `PreparaOffline` 🇮🇹 *(accettati anche `Recupera` e `Disattiva`)* 🇬🇧 *(`Recupera` and `Disattiva` also accepted)* |
| **Default** | `Audit` |
| **Description** | 🇮🇹 Operazione da eseguire · 🇬🇧 Operation to run (Audit, remove key, uninstall, install, migrate) |

### 2. Ultime Cinque Cifre
| | |
|---|---|
| **Type** | String/Text |
| **Mandatory** | ❌ |
| **Default** | *(vuoto · empty)* |
| **Description** | 🇮🇹 Ultimi 5 caratteri della chiave da rimuovere, oppure TUTTE. Usata da RimuoviChiave e Migra · 🇬🇧 Last 5 characters of the key to remove, or TUTTE (all). Used by RimuoviChiave and Migra |

### 3. Prodotto Office
| | |
|---|---|
| **Type** | Drop-down |
| **Mandatory** | ❌ |
| **Options** | `Rileva` · `HomeBusiness2019Retail` · `ProPlus2021Volume` · `ProPlus2021Retail` · `HomeBusiness2021Retail` · `HomeBusiness2024Retail` · `ProPlus2024Volume` · `Standard2024Volume` · `ProPlus2021Volume` · `Standard2021Volume` · `ProPlus2019Volume` · `Standard2019Volume` · `O365BusinessRetail` · `O365ProPlusRetail` |
| **Default** | `Rileva` |
| **Description** | 🇮🇹 Product ID di ODT da installare, oppure Rileva = stesso prodotto della licenza presente. Usata da Installa e Migra · 🇬🇧 ODT Product ID to install, or Rileva = same product as the license on the PC. Used by Installa and Migra |

🇮🇹 Tieni nell'elenco solo i prodotti per cui hai licenze. Se preferisci la libertà totale, usa il tipo String/Text: lo script valida comunque il formato.
🇬🇧 Only list the products you hold licenses for. If you want full freedom, use String/Text instead: the script still validates the format.

### 4. Canale Aggiornamento
| | |
|---|---|
| **Type** | Drop-down |
| **Mandatory** | ❌ |
| **Options** | `Current` · `MonthlyEnterprise` · `SemiAnnual` · `CurrentPreview` · `SemiAnnualPreview` · `BetaChannel` · `PerpetualVL2024` · `PerpetualVL2021` · `PerpetualVL2019` |
| **Default** | *(nessuno · none)* |
| **Description** | 🇮🇹 Lascia vuoto per la scelta automatica (Retail/M365 → Current, Volume → PerpetualVL) · 🇬🇧 Leave empty for automatic choice (Retail/M365 → Current, Volume → PerpetualVL) |

### 5. Lingua
| | |
|---|---|
| **Type** | String/Text |
| **Mandatory** | ❌ |
| **Default** | `it-it` |
| **Description** | 🇮🇹 Codice lingua di Office, es. it-it, en-us, MatchOS · 🇬🇧 Office language code, e.g. it-it, en-us, MatchOS |

### 6. Architettura
| | |
|---|---|
| **Type** | Drop-down |
| **Mandatory** | ❌ |
| **Options** | `Rileva` · `64` · `32` |
| **Default** | `Rileva` |
| **Description** | 🇮🇹 Rileva = quella di Office già installato (altrimenti 64) · 🇬🇧 Rileva = same as the installed Office (otherwise 64) |

🇮🇹 ⚠️ Non mettere `64` come predefinito: NinjaOne passa sempre il predefinito, e lo script lo tratterebbe come una scelta esplicita, bloccando l'installazione sui PC con Office a 32 bit.
🇬🇧 ⚠️ Don't set `64` as the default: NinjaOne always passes the default, and the script would treat it as an explicit choice, blocking installs on PCs with 32-bit Office.

### 7. App Escluse
| | |
|---|---|
| **Type** | String/Text |
| **Mandatory** | ❌ |
| **Default** | `OneDrive,Lync` |
| **Description** | 🇮🇹 App da non installare, separate da virgola · 🇬🇧 Apps not to install, comma-separated (Access, Bing, Excel, Groove, Lync, OneDrive, OneNote, Outlook, OutlookForWindows, PowerPoint, Publisher, Teams, Word) |

### 8. Chiave Prodotto
| | |
|---|---|
| **Type** | String/Text |
| **Mandatory** | ❌ |
| **Default** | *(vuoto · empty)* |
| **Description** | 🇮🇹 Product key opzionale XXXXX-XXXXX-XXXXX-XXXXX-XXXXX. Se vuota, attivazione con account Microsoft · 🇬🇧 Optional product key. If empty, activate with a Microsoft account |

🇮🇹 ⚠️ Il valore può restare visibile nello storico attività di NinjaOne: valuta se ti serve davvero.
🇬🇧 ⚠️ The value may remain visible in the NinjaOne activity history: consider whether you really need it.

### 9. Chiudi App Office
| | |
|---|---|
| **Type** | Checkbox |
| **Default** | ☐ |
| **Description** | 🇮🇹 Chiude forzatamente le app Office aperte (possibile perdita di dati) · 🇬🇧 Force-closes open Office apps (possible data loss) |

### 10. Rimuovi MSI
| | |
|---|---|
| **Type** | Checkbox |
| **Default** | ☐ |
| **Description** | 🇮🇹 Durante l'installazione rimuove le vecchie versioni MSI di Office · 🇬🇧 Removes old MSI versions of Office during install |

### 11. Campo Personalizzato
| | |
|---|---|
| **Type** | String/Text |
| **Mandatory** | ❌ |
| **Default** | *(vuoto · empty)*, 🇮🇹 es. · 🇬🇧 e.g. `officeLicenze` |
| **Description** | 🇮🇹 Nome di un Custom Field di tipo testo in cui Audit scrive il riepilogo licenze · 🇬🇧 Name of a text Custom Field where Audit writes the license summary |

🇮🇹 Il Custom Field va creato prima, a livello dispositivo, con permesso di scrittura da script.
🇬🇧 Create the Custom Field first, at device level, with script write permission.

### 12. Url Odt
| | |
|---|---|
| **Type** | String/Text |
| **Mandatory** | ❌ |
| **Default** | *(vuoto · empty)* |
| **Description** | 🇮🇹 Link alternativo all'Office Deployment Tool (solo download.microsoft.com o officecdn.microsoft.com) · 🇬🇧 Alternative Office Deployment Tool link (download.microsoft.com or officecdn.microsoft.com only) |

### 13. Simulazione
| | |
|---|---|
| **Type** | Checkbox |
| **Default** | ☐ |
| **Description** | 🇮🇹 Mostra cosa farebbe senza modificare nulla · 🇬🇧 Shows what it would do without changing anything |

### 14. Tipo Riparazione
| | |
|---|---|
| **Type** | Drop-down |
| **Mandatory** | ❌ |
| **Options** | `Rapida` · `Completa` |
| **Default** | `Rapida` |
| **Description** | 🇮🇹 Usata da Ripara · 🇬🇧 Used by Ripara (quick or full repair) |

### 15. Versione Office
| | |
|---|---|
| **Type** | String/Text |
| **Mandatory** | ❌ |
| **Default** | *(vuoto · empty)* |
| **Description** | 🇮🇹 Versione completa per CambiaVersione, es. 16.0.12345.12345 · 🇬🇧 Full build for CambiaVersione, e.g. 16.0.12345.12345 |

### 16. Lingua Modifica
| | |
|---|---|
| **Type** | String/Text |
| **Mandatory** | ❌ |
| **Default** | *(vuoto · empty)* |
| **Description** | 🇮🇹 Lingua per AggiungiLingua e RimuoviLingua, es. en-us · 🇬🇧 Language for AggiungiLingua and RimuoviLingua, e.g. en-us |

### 17. Versione Pulizia
| | |
|---|---|
| **Type** | Drop-down |
| **Mandatory** | ❌ |
| **Options** | `Tutte` · `M365` · `2024` · `2021` · `2019` · `2016` · `2013` · `2010` · `2007` |
| **Default** | *(nessuno · none)* |
| **Description** | 🇮🇹 Cosa rimuove PulisciResidui. Non impostare un predefinito · 🇬🇧 What PulisciResidui removes. Do not set a default |

### 18. Cartella Offline
| | |
|---|---|
| **Type** | String/Text |
| **Mandatory** | ❌ |
| **Default** | *(vuoto · empty)* |
| **Description** | 🇮🇹 Cartella dei pacchetti offline, con barre dritte: D:/Office oppure //server/office · 🇬🇧 Offline package folder, with forward slashes: D:/Office or //server/office |

### 19. Lingua Messaggi
| | |
|---|---|
| **Type** | Drop-down |
| **Mandatory** | ❌ |
| **Options** | `Italiano` · `English` · `Auto` |
| **Default** | *(nessuno = italiano · none = Italian)* |
| **Description** | 🇮🇹 Lingua dell'output, del registro e del Custom Field. Auto = quella di Windows · 🇬🇧 Language of the output, log and Custom Field. Auto = the Windows one |

🇬🇧 For English output set `English` as the default. Action names and values can be written in English too:

| Italiano | English | Italiano | English |
|---|---|---|---|
| `Audit` | `Audit` | `CambiaCanale` | `ChangeChannel` |
| `RimuoviChiave` | `RemoveKey` | `CambiaVersione` | `ChangeVersion` |
| `Disinstalla` | `Uninstall` | `SospendiAggiornamenti` | `PauseUpdates` |
| `Installa` | `Install` | `RiprendiAggiornamenti` | `ResumeUpdates` |
| `Migra` | `Migrate` | `AggiungiLingua` | `AddLanguage` |
| `Ripara` | `Repair` | `RimuoviLingua` | `RemoveLanguage` |
| `Diagnostica` | `Diagnose` | `ModificaApp` | `ChangeApps` |
| `AttivaChiave` | `ActivateKey` | `RimuoviProdotto` | `RemoveProduct` |
| `AzzeraAttivazione` | `ResetActivation` | `PulisciResidui` | `DeepClean` |
| `Aggiorna` | `Update` | `PreparaOffline` | `PrepareOffline` |
| `Rileva` | `Detect` | `TUTTE`, `Tutte` | `ALL`, `All` |
| `Nessuna` | `None` | `Rapida`, `Completa` | `Quick`, `Full` |

---

## Verifica · Check

🇮🇹 Dopo aver creato le variabili, esegui lo script su un PC di prova con **Azione = Audit** e **Simulazione** spuntata: nel log devono comparire l'azione e le impostazioni lette. Se lo script dice "Azione non specificata", il nome della variabile d'ambiente non coincide con `azione`.

🇬🇧 After creating the variables, run the script on a test PC with **Azione = Audit** and **Simulazione** ticked: the log should show the action and the settings it read. If the script says "Azione non specificata" ("Action not set" in English), the environment variable name doesn't match `azione`.

🇮🇹 Fonti · 🇬🇧 Sources: [NinjaOne – Using variables in scripts](https://www.ninjaone.com/docs/endpoint-management/scripting-and-automation/using-variables-automation-scripts/) · [NinjaOne – Script variable types](https://www.ninjaone.com/docs/endpoint-management/scripting-and-automation/automation-script-variable-types/)
