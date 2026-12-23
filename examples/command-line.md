# Riga di comando · Command line

🇮🇹 Da un prompt PowerShell **come amministratore**, nella cartella dello script. Se i criteri di esecuzione bloccano lo script, avvialo così:
🇬🇧 From an **elevated** PowerShell prompt, in the script's folder. If the execution policy blocks the script, start it like this:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Office-Manager.ps1 -Azione Audit
```

## Audit

```powershell
.\Office-Manager.ps1 -Azione Audit
```

## 🇮🇹 Rimozione chiave in simulazione · 🇬🇧 Key removal, dry run

```powershell
.\Office-Manager.ps1 -Azione RimuoviChiave -UltimeCinqueCifre 7KXYZ -Simulazione
```

## 🇮🇹 Rimozione di tutte le chiavi Office · 🇬🇧 Remove all Office keys

```powershell
.\Office-Manager.ps1 -Azione RimuoviChiave -UltimeCinqueCifre TUTTE
```

## 🇮🇹 Migrazione a Office 2024 Home & Business · 🇬🇧 Migrate to Office 2024 Home & Business

```powershell
.\Office-Manager.ps1 -Azione Migra -UltimeCinqueCifre TUTTE -ProdottoOffice HomeBusiness2024Retail -ChiudiAppOffice
```

## 🇮🇹 Reinstallare lo stesso prodotto della licenza presente · 🇬🇧 Reinstall the same product as the current license

```powershell
.\Office-Manager.ps1 -Azione Installa -ProdottoOffice Rileva
```

## 🇮🇹 Da 32 a 64 bit mantenendo la licenza · 🇬🇧 32 to 64 bit keeping the license

```powershell
.\Office-Manager.ps1 -Azione Migra -ProdottoOffice Rileva -Architettura 64 -Simulazione
```

## 🇮🇹 PC nuovo con licenza Office 2019 Home & Business spostata · 🇬🇧 New PC with a moved Office 2019 Home & Business license

```powershell
.\Office-Manager.ps1 -Azione Installa -ProdottoOffice HomeBusiness2019Retail -Lingua it-it
```

## Office LTSC 2024 Professional Plus

```powershell
.\Office-Manager.ps1 -Azione Installa -ProdottoOffice ProPlus2024Volume -Lingua it-it -RimuoviMsi
```

## Microsoft 365 Apps for business

```powershell
.\Office-Manager.ps1 -Azione Installa -ProdottoOffice O365BusinessRetail -CanaleAggiornamento MonthlyEnterprise -Lingua MatchOS
```

## 🇮🇹 Anteprima della configurazione ODT · 🇬🇧 Preview the ODT configuration

```powershell
.\Office-Manager.ps1 -Azione Installa -ProdottoOffice HomeBusiness2024Retail -Lingua en-us -AppEscluse "OneDrive,Lync,Groove" -Simulazione
```

## 🇮🇹 Installazione offline · 🇬🇧 Offline install

```powershell
.\Office-Manager.ps1 -Azione PreparaOffline -ProdottoOffice O365BusinessRetail -Lingua it-it -CartellaOffline E:/Office
.\Office-Manager.ps1 -Azione Installa -ProdottoOffice O365BusinessRetail -Lingua it-it -CartellaOffline E:/Office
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

## 🇮🇹 Leggere il codice di uscita · 🇬🇧 Read the exit code

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Office-Manager.ps1 -Azione Audit; $LASTEXITCODE
```
