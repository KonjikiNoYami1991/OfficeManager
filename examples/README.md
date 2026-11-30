# Esempi · Examples

🇮🇹 Definizione delle variabili di script NinjaOne, esempi da riga di comando e configurazioni ODT pronte all'uso.
🇬🇧 NinjaOne script variable definitions, command-line examples and ready-to-use ODT configurations.

| File | 🇮🇹 Contenuto | 🇬🇧 Content |
|---|---|---|
| [`ninjaone-script-variables.md`](ninjaone-script-variables.md) | Come creare le Script Variables in NinjaOne: nome, tipo, opzioni, predefinito | How to create the Script Variables in NinjaOne: name, type, options, default |
| [`command-line.md`](command-line.md) | Esempi da riga di comando | Command-line examples |
| [`odt/install-HomeBusiness2024Retail.xml`](odt/install-HomeBusiness2024Retail.xml) | Office Home & Business 2024 (retail) | Office Home & Business 2024 (retail) |
| [`odt/install-ProPlus2024Volume.xml`](odt/install-ProPlus2024Volume.xml) | Office LTSC Professional Plus 2024 (volume) | Office LTSC Professional Plus 2024 (volume) |
| [`odt/install-M365Business.xml`](odt/install-M365Business.xml) | Microsoft 365 Apps for business | Microsoft 365 Apps for business |
| [`odt/remove-all.xml`](odt/remove-all.xml) | Rimozione di tutto Office Click-to-Run | Removal of all Click-to-Run Office |

## File XML di ODT · ODT XML files

🇮🇹 Sono equivalenti a quelli che `Office-Manager.ps1` genera da solo: **non servono per usare lo script**. Servono come riferimento o per un'installazione manuale con l'[Office Deployment Tool](https://www.microsoft.com/download/details.aspx?id=49117):

🇬🇧 They match what `Office-Manager.ps1` generates on its own: **you don't need them to use the script**. Use them as a reference or for a manual install with the [Office Deployment Tool](https://www.microsoft.com/download/details.aspx?id=49117):

```bat
setup.exe /configure install-HomeBusiness2024Retail.xml
```

🇮🇹 I log di ODT finiscono in `%temp%`. Modifica `Language ID` (es. `en-us`) e `ExcludeApp` secondo necessità.
🇬🇧 ODT logs go to `%temp%`. Adjust `Language ID` (e.g. `en-us`) and `ExcludeApp` as needed.
