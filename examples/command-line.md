# Riga di comando · Command line

🇮🇹 Ogni comando è riportato prima con i nomi italiani e poi con quelli inglesi: sono equivalenti. La lingua dei messaggi segue Windows oppure `-LinguaMessaggi Italiano`.

🇬🇧 Each command appears first with the Italian names, then with the English ones: they are equivalent. Messages follow the Windows language, or `-MessageLanguage English`.

🇮🇹 Da un prompt PowerShell **come amministratore**, nella cartella dello script. Se i criteri di esecuzione bloccano lo script, avvialo così:
🇬🇧 From an **elevated** PowerShell prompt, in the script's folder. If the execution policy blocks the script, start it like this:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Office-Manager.ps1 -Azione Audit
```

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Office-Manager.ps1 -Action Audit
```

## Audit

```powershell
.\Office-Manager.ps1 -Azione Audit
```

```powershell
.\Office-Manager.ps1 -Action Audit
```

## 🇮🇹 Rimozione chiave in simulazione · 🇬🇧 Key removal, dry run

```powershell
.\Office-Manager.ps1 -Azione RimuoviChiave -UltimeCinqueCifre 7KXYZ -Simulazione
```

```powershell
.\Office-Manager.ps1 -Action RemoveKey -LastFive 7KXYZ -DryRun
```

## 🇮🇹 Rimozione di tutte le chiavi Office · 🇬🇧 Remove all Office keys

```powershell
.\Office-Manager.ps1 -Azione RimuoviChiave -UltimeCinqueCifre TUTTE
```

```powershell
.\Office-Manager.ps1 -Action RemoveKey -LastFive ALL
```

## 🇮🇹 Migrazione a Office 2024 Home & Business · 🇬🇧 Migrate to Office 2024 Home & Business

```powershell
.\Office-Manager.ps1 -Azione Migra -UltimeCinqueCifre TUTTE -ProdottoOffice HomeBusiness2024Retail -ChiudiAppOffice
```

```powershell
.\Office-Manager.ps1 -Action Migrate -LastFive ALL -Product HomeBusiness2024Retail -CloseOfficeApps
```

## 🇮🇹 Reinstallare lo stesso prodotto della licenza presente · 🇬🇧 Reinstall the same product as the current license

```powershell
.\Office-Manager.ps1 -Azione Installa -ProdottoOffice Rileva
```

```powershell
.\Office-Manager.ps1 -Action Install -Product Detect
```

## 🇮🇹 Da 32 a 64 bit mantenendo la licenza · 🇬🇧 32 to 64 bit keeping the license

```powershell
.\Office-Manager.ps1 -Azione Migra -ProdottoOffice Rileva -Architettura 64 -Simulazione
```

```powershell
.\Office-Manager.ps1 -Action Migrate -Product Detect -Architecture 64 -DryRun
```

## 🇮🇹 PC nuovo con licenza Office 2019 Home & Business spostata · 🇬🇧 New PC with a moved Office 2019 Home & Business license

```powershell
.\Office-Manager.ps1 -Azione Installa -ProdottoOffice HomeBusiness2019Retail -Lingua it-it
```

```powershell
.\Office-Manager.ps1 -Action Install -Product HomeBusiness2019Retail -OfficeLanguage it-it
```

## Office LTSC 2024 Professional Plus

```powershell
.\Office-Manager.ps1 -Azione Installa -ProdottoOffice ProPlus2024Volume -Lingua it-it -RimuoviMsi
```

```powershell
.\Office-Manager.ps1 -Action Install -Product ProPlus2024Volume -OfficeLanguage it-it -RemoveMsi
```

## Microsoft 365 Apps for business

```powershell
.\Office-Manager.ps1 -Azione Installa -ProdottoOffice O365BusinessRetail -CanaleAggiornamento MonthlyEnterprise -Lingua MatchOS
```

```powershell
.\Office-Manager.ps1 -Action Install -Product O365BusinessRetail -Channel MonthlyEnterprise -OfficeLanguage MatchOS
```

## 🇮🇹 Anteprima della configurazione ODT · 🇬🇧 Preview the ODT configuration

```powershell
.\Office-Manager.ps1 -Azione Installa -ProdottoOffice HomeBusiness2024Retail -Lingua en-us -AppEscluse "OneDrive,Lync,Groove" -Simulazione
```

```powershell
.\Office-Manager.ps1 -Action Install -Product HomeBusiness2024Retail -OfficeLanguage en-us -ExcludedApps "OneDrive,Lync,Groove" -DryRun
```

## 🇮🇹 Installazione offline · 🇬🇧 Offline install

```powershell
.\Office-Manager.ps1 -Azione PreparaOffline -ProdottoOffice O365BusinessRetail -Lingua it-it -CartellaOffline E:/Office
.\Office-Manager.ps1 -Azione Installa -ProdottoOffice O365BusinessRetail -Lingua it-it -CartellaOffline E:/Office
```

```powershell
.\Office-Manager.ps1 -Action PrepareOffline -Product O365BusinessRetail -OfficeLanguage it-it -OfflineFolder E:/Office
.\Office-Manager.ps1 -Action Install -Product O365BusinessRetail -OfficeLanguage it-it -OfflineFolder E:/Office
```

## 🇮🇹 Manutenzione · 🇬🇧 Maintenance

```powershell
.\Office-Manager.ps1 -Azione Diagnostica
.\Office-Manager.ps1 -Azione Ripara -TipoRiparazione Rapida
.\Office-Manager.ps1 -Azione CambiaCanale -CanaleAggiornamento MonthlyEnterprise
.\Office-Manager.ps1 -Azione CambiaVersione -VersioneOffice 16.0.12345.12345 -Simulazione
.\Office-Manager.ps1 -Azione AggiungiLingua -LinguaModifica en-us
.\Office-Manager.ps1 -Azione ModificaApp -AppEscluse "OneDrive,Lync,Access"
.\Office-Manager.ps1 -Azione RimuoviProdotto -ProdottoOffice VisioProRetail
.\Office-Manager.ps1 -Azione AzzeraAttivazione -ChiudiAppOffice
.\Office-Manager.ps1 -Azione PulisciResidui -VersionePulizia 2019
.\Office-Manager.ps1 -Azione PulisciResidui -VersionePulizia Tutte -Simulazione
```

```powershell
.\Office-Manager.ps1 -Action Diagnose
.\Office-Manager.ps1 -Action Repair -RepairType Quick
.\Office-Manager.ps1 -Action ChangeChannel -Channel MonthlyEnterprise
.\Office-Manager.ps1 -Action ChangeVersion -OfficeVersion 16.0.12345.12345 -DryRun
.\Office-Manager.ps1 -Action AddLanguage -ChangeLanguage en-us
.\Office-Manager.ps1 -Action ChangeApps -ExcludedApps "OneDrive,Lync,Access"
.\Office-Manager.ps1 -Action RemoveProduct -Product VisioProRetail
.\Office-Manager.ps1 -Action ResetActivation -CloseOfficeApps
.\Office-Manager.ps1 -Action DeepClean -CleanVersion 2019
.\Office-Manager.ps1 -Action DeepClean -CleanVersion All -DryRun
```

## 🇮🇹 Leggere il codice di uscita · 🇬🇧 Read the exit code

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Office-Manager.ps1 -Azione Audit; $LASTEXITCODE
```

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Office-Manager.ps1 -Action Audit; $LASTEXITCODE
```
