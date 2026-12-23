# Office Manager

🌐 **English** · [Italiano](README.md)

The Swiss army knife for **Microsoft Office** on Windows: install, migration, licenses, updates, repair, languages, apps and cleanup. Use it from a [window](#graphical-interface), from the command line or through **NinjaOne RMM**.

It works with **Office 2019, 2021 and 2024** (Retail and Volume/LTSC) and with **Microsoft 365 Apps**, not just Office 2019 Home & Business.

> ⚖️ **Genuine licenses only.** The script installs Office with Microsoft's official Office Deployment Tool, reads and removes keys that are already on the machine and, if you provide one, uses a regular product key. **It does not contain or support activators, unauthorized KMS or any other tool to bypass licensing.** A valid license is always required to use Office.

> 🇮🇹 The script's actions, parameters, NinjaOne variable names and log messages are in **Italian**. Use them exactly as shown below (e.g. `Install` = Install, `Uninstall` = Uninstall).

---

## Contents

- [Graphical interface](#graphical-interface)
- [Features](#features)
- [Language](#language)
- [Requirements](#requirements)
- [NinjaOne setup](#ninjaone-setup)
- [Actions](#actions)
- [Typical scenarios with 2019 and 2021 licenses](#typical-scenarios-with-2019-and-2021-licenses)
- [Product IDs and channels](#product-ids-and-channels)
- [Command-line usage](#command-line-usage)
- [Exit codes](#exit-codes)
- [Logs](#logs)
- [License protection](#license-protection)
- [Security](#security)
- [Known limitations](#known-limitations)
- [Examples](#examples)
- [Sources](#sources)

---

## Graphical interface

To work directly on a PC, without the command line:

1. download **`OfficeManager.exe`** from the [latest release](https://github.com/KonjikiNoYami1991/OfficeManager/releases/latest);
2. double-click it and accept the administrator prompt. There is nothing to install.

> [!NOTE]
> The program is not digitally signed, so Windows may show "Windows protected your PC": choose **More info**, then **Run anyway**. If Smart App Control (Windows 11) is on, the program [may be blocked](https://learn.microsoft.com/en-us/windows/apps/package-and-deploy/smartscreen-reputation) with no way to continue. Company policies can do the same.
>
> To check that you have the original file, compare the output of `Get-FileHash OfficeManager.exe` with `OfficeManager.exe.sha256` on the same page.

Alternatively, download **Source code (zip)**, extract it and double-click `Avvia-OfficeManager.bat`: it opens the same interface.

![Overview, dark theme](docs/img/en/overview-dark.png)

| Light theme | Medium theme |
|---|---|
| ![Install and replace, light theme](docs/img/en/install-light.png) | ![Repair and check, medium theme](docs/img/en/repair-medium.png) |

Every operation that changes the PC asks for confirmation and can be tried first with **Try without changes**. The window has no logic of its own: it runs `Office-Manager.ps1`, which the program already contains. In NinjaOne you keep using the script alone, since there is no desktop there.

`OfficeManager.exe` holds the same two readable scripts found here. It copies them to a temporary, administrators-only folder in `ProgramData` and deletes it on exit. GitHub builds it from the public code for every release; to build it yourself, run `programma\Compila.ps1` on Windows (no extra tools needed).

## Features

| | |
|---|---|
| 🔍 **Audit** | Machine fingerprint (manufacturer, model, BIOS serial, MAC/IP, logged-on user), Office Click-to-Run and MSI products, Office licenses with the **last 5 characters of the key** and activation status |
| 🔑 **Key removal** | Removes a specific key (last 5 characters) or **ALL** of them (`ALL`), then verifies it is really gone |
| 🧹 **Uninstall** | Removes every Click-to-Run product via ODT and reports any leftover MSI Office |
| 📦 **Install** | Any ODT-supported Product ID, language, architecture, excluded apps, optional product key |
| 🔁 **Migration** | Replaces the old Office with the new one in a single run, downloading the new one first: if anything fails before the swap, the PC is never left without Office |
| 🩹 **Repair and diagnostics** | Quick or full repair, health check with advice |
| 🔄 **Updates** | Update now, change channel, move to an exact build, pause and resume |
| ✂️ **Targeted changes** | Languages, single apps and single products without reinstalling everything |
| 🧽 **Deep cleanup** | Removes all of Office or a single version, with keys and leftovers; resets Microsoft 365 activation |
| 💾 **Offline install** | Download Office once to a folder, USB drive or share, then install it without Internet |
| 🧪 **Dry run** | Shows what it would do (including the ODT XML) without changing anything |
| 🏷️ **Custom Field** | Writes the license summary to a NinjaOne custom field |

Built for production:

- **No VBScript dependency**: licenses are read via CIM (`SoftwareLicensingProduct`). `ospp.vbs` is only a fallback, since Microsoft is deprecating VBScript.
- **Verified ODT**: the Office Deployment Tool is downloaded from several Microsoft sources, its **Authenticode signature must be "Microsoft Corporation"**, and a local cache is kept as a fallback.
- **Idempotent**: if the product is already installed or the key is already gone, the script does nothing.
- **User-safe**: if Word, Excel and the like are open, it stops, unless you explicitly allow a forced shutdown.
- **Never reboots**: when a restart is needed, it reports it with exit code `3010`.
- **Robust**: automatic relaunch in 64-bit, mutex against parallel runs, TLS 1.2 enforced, disk space check.

## Language

| Where | How |
|---|---|
| Interface | Follows Windows. Change it in **Settings → Language** |
| Command line | Follows Windows, or `-MessageLanguage English` |
| NinjaOne (SYSTEM) | **Italian unless you set `linguaMessaggi` to `English`**, so automations created before version 3.2.0 keep reading the same text |

Any Windows language other than Italian gets English. Exit codes and `stato.json` are the same in both languages. NinjaOne variable names are Italian only.

## Requirements

- Windows 10/11 or Windows Server 2016 and later
- Windows PowerShell 5.1 (NinjaOne's default)
- Running as **SYSTEM** or administrator
- For `Install`, `Uninstall` and `Migrate`: HTTPS access to `www.microsoft.com`, `download.microsoft.com`, `officecdn.microsoft.com` and the Office CDN

## NinjaOne setup

1. **Administration → Library → Automation → Add → New Script**
2. Language **PowerShell**, Operating System **Windows**, Architecture **All**, Run As **System**
3. Paste the contents of [`Office-Manager.ps1`](Office-Manager.ps1)
4. Add the **Script Variables** below (step-by-step guide with type, options and defaults for each: [`examples/ninjaone-script-variables.md`](examples/ninjaone-script-variables.md)). NinjaOne passes them as environment variables, whose name is the display name in *camelCase* (e.g. "Ultime Cinque Cifre" → `$env:ultimeCinqueCifre`). If you pick different display names, make sure the resulting environment variable matches the one in the table. NinjaOne always passes a drop-down's default value: that's why the defaults are `Detect`, which lets the script decide.
5. Set a suitable **timeout**: the install downloads several GB (at least 60 minutes recommended for `Install` and `Migrate`).

| Variable name (display) | Environment variable | Type | Values / default |
|---|---|---|---|
| Azione | `azione` | Dropdown, **mandatory** | `Audit`, `RemoveKey`, `Uninstall`, `Install`, `Migrate` and the [maintenance actions](#maintenance-actions) |
| Ultime Cinque Cifre | `ultimeCinqueCifre` | String | 5 characters, or `ALL` |
| Prodotto Office | `prodottoOffice` | Dropdown or String | default `Detect` (same product as the license on the PC) |
| Canale Aggiornamento | `canaleAggiornamento` | Dropdown | empty = automatic |
| Lingua | `lingua` | String | default `it-it` (also `en-us`, `MatchOS`, …) |
| Architettura | `architettura` | Dropdown | `Detect` (default: same as the installed Office, otherwise 64), `64` or `32` |
| App Escluse | `appEscluse` | String | default `OneDrive,Lync` |
| Chiave Prodotto | `chiaveProdotto` | String | optional, `XXXXX-XXXXX-XXXXX-XXXXX-XXXXX` |
| Chiudi App Office | `chiudiAppOffice` | Checkbox | closes open Word/Excel (⚠️ possible data loss) |
| Rimuovi MSI | `rimuoviMsi` | Checkbox | removes old MSI Office versions during install |
| Campo Personalizzato | `campoPersonalizzato` | String | name of a text custom field |
| Url Odt | `urlOdt` | String | alternative ODT link, Microsoft domains only |
| Tipo Riparazione | `tipoRiparazione` | Dropdown | `Quick` (default), `Full` |
| Versione Office | `versioneOffice` | String | e.g. `16.0.12345.12345` |
| Lingua Modifica | `linguaModifica` | String | e.g. `en-us` |
| Versione Pulizia | `versionePulizia` | Dropdown | `All`, `M365`, `2024`, `2021`, `2019`, `2016`, `2013`, `2010`, `2007` |
| Cartella Offline | `cartellaOffline` | String | e.g. `D:/Office` or `//server/office`, with forward slashes |
| Lingua Messaggi | `linguaMessaggi` | Dropdown | `English` or `Italiano`: language of the output and log |
| Simulazione | `simulazione` | Checkbox | dry run, no changes |

> NinjaOne rejects some special characters in text variables (including `| & ; $ > < \` ! \`): none of the values above need them.

**Tip:** create several library entries pointing to the same script with different presets (e.g. "Office – Audit", "Office – Migrate to 2024 H&B"), so technicians only have to pick the device.

## Actions

### Audit
Read-only. Great as a scheduled task together with `campoPersonalizzato`, to keep an inventory of each PC's Office keys in NinjaOne, for example:
`Office 19 - 7KXYZ - Activated - 2026-11-30 14:30`

### RemoveKey
Requires `ultimeCinqueCifre`. The script:
- does nothing if there is no Office key on the PC (exit code `0`);
- stops with exit code `10` and lists the keys found if the requested one is not there, so a typo never looks like a success;
- with `ALL` removes every Office key.

> Removing a key locally **does not notify Microsoft**. For retail licenses tied to a Microsoft account, moving them to another PC follows Microsoft's activation rules.

### Uninstall
ODT with `<Remove All="TRUE" />`. It removes **Click-to-Run Office only**: MSI installs (Office 2016 and earlier from DVD or volume media) are reported, not removed.

### Install
Builds the ODT configuration, validates it and runs it. If the product is already installed, it does nothing. If Office is already on the PC, it only installs when the combination is consistent (see [License protection](#license-protection)), otherwise it tells you to use `Migrate`. With `architettura = Detect` (default) it uses the installed one. At the end it reports the license status. Without a product key, the user activates at first launch with the Microsoft account the license belongs to.

### Migrate
Replaces the installed Office with the one set in `prodottoOffice`, in an order designed to **never leave the PC without Office** because of a foreseeable problem:

| Phase | What it does | If it fails |
|---|---|---|
| 1. Checks | Verifies the given key, at least **10 GB** free, Office apps closed. No changes | Stops, nothing was touched |
| 2. ODT | Downloads the Office Deployment Tool and verifies its Microsoft signature | Stops, nothing was touched |
| 3. Download | Downloads the **whole** new Office to `C:\ProgramData\OfficeManager\Source` | Stops, **the old Office is left intact** |
| 4. Swap | Uninstalls the old Office and installs the new one **from the local copy**, without relying on the network | The local copy is kept: just run `Migrate` again |
| 5. Key | Only after a successful install, removes the old key (`ultimeCinqueCifre`) | Exit code `11` |

- The keys to remove are fixed in phase 1: with `ALL`, the new Office's key is never touched.
- If the uninstall needs a restart, the script stops with `3010`: after rebooting, just **run `Migrate` again with the same variables**; it reuses the local copy without downloading again.
- If the new product is already the only one installed, it does nothing.
- The local copy is deleted after a successful install, and in any case after 7 days.
- With `simulazione` it shows every phase and also checks that ODT can be downloaded, but does not download Office.

**What it doesn't do:** it doesn't convert licenses (a 2019 license stays 2019; 2024 needs a new one) and it doesn't move data: documents and settings stay in the user profile, because uninstalling Office doesn't delete them.

### Maintenance actions

They apply to an installed Click-to-Run Office. All of them honour `simulazione` (dry run) and `chiudiAppOffice` (close apps).

| Action | What it does | Variables |
|---|---|---|
| `Diagnose` | Checks service, files, licenses, policies, network, disk space, pending reboots and crashes. Read-only | |
| `Repair` | Repair: `Quick` (in place) or `Full` (downloads Office again) | `tipoRiparazione` |
| `ActivateKey` | Installs **your own** key into an existing Office and activates it with Microsoft | `chiaveProdotto` |
| `ResetActivation` | Resets Microsoft 365 activation for the users signed in to the PC: tokens, identities, Office credentials and subscription keys. Other licenses stay | |
| `Update` | Starts an update now | |
| `ChangeChannel` | Changes the channel (Microsoft 365 only: it is fixed for 2019/2021/2024) | `canaleAggiornamento` |
| `ChangeVersion` | Moves Office to an exact build and pins it, e.g. to roll back | `versioneOffice` |
| `PauseUpdates`, `ResumeUpdates` | Pauses and resumes updates. Resuming also clears the pinned build | |
| `AddLanguage`, `RemoveLanguage` | Adds or removes a language without reinstalling. The last language cannot be removed | `linguaModifica` |
| `ChangeApps` | Adds or removes single apps: `appEscluse` is the full new exclusion list, `None` for none | `appEscluse` |
| `RemoveProduct` | Removes a single product, e.g. Visio | `prodottoOffice` |
| `DeepClean` | Removes all of Office (`All`) or a single version, with its keys. `All` also removes leftovers and saved sign-ins | `versionePulizia` |
| `PrepareOffline` | Downloads an Office package without installing anything on this PC. Running it again only downloads new files | `cartellaOffline`, `prodottoOffice`, `lingua`, `architettura`, `canaleAggiornamento` |

### Offline install

![Offline package, dark theme](docs/img/en/offline-dark.png)

1. On a PC with Internet: `PrepareOffline` with `cartellaOffline` and the product you want.
2. On the other PCs: `Install` or `Migrate` with the same `cartellaOffline` and the **same** product, language, architecture and channel. If the right package is missing, the script stops and lists the ones that are ready.

After the install, updates come from the Internet as usual. For a network folder used by NinjaOne (SYSTEM), give read access to the domain's **computer accounts**. Only administrators should be able to write to the folder.

## Typical scenarios with 2019 and 2021 licenses

For organizations that keep using Office 2019 Home & Business or Office 2021 Professional Plus because they don't have newer licenses. With `prodottoOffice = Detect` (default) the script reinstalls **the same product as the license on the PC**, with no risk of installing a different one.

| Scenario | How |
|---|---|
| **Inventory**: which PC has which license | Scheduled `Audit` with `campoPersonalizzato`. It also shows the exact Product ID, e.g. `HomeBusiness2019Retail` or `ProPlus2021Volume` |
| **Move a license from an old PC to a new one** | Old PC: `Audit`, then `RemoveKey` with the last 5 characters, then `Uninstall`. New PC: `Install` with the Product ID read by Audit and, if needed, `chiaveProdotto` |
| **Reinstall or repair Office** | `Uninstall`, then `Install` with `Detect` |
| **Switch from 32 to 64 bit keeping the license** | `Migrate` with `Detect` and `architettura = 64`: the product's key is not touched |
| **Move to Office 2024 once you have the licenses** | `Migrate` with `prodottoOffice = HomeBusiness2024Retail` (or the product you bought) and the old key's `ultimeCinqueCifre` |

> ⚠️ Before removing a Retail key, make sure you have the **full key** or the Microsoft account it's tied to: only the last 5 characters can be read from the PC. For MAK keys, every new activation consumes one activation from your agreement.

> ℹ️ Office 2019 and 2021 are out of support: they work and the licenses remain valid, but they no longer get security updates. The script points this out without blocking anything. Microsoft may stop serving some Product IDs through ODT: in that case the install fails with exit code `5` and the ODT logs say so.

## Product IDs and channels

The update channel is picked automatically from the product:

| Product ID (examples) | Automatic channel |
|---|---|
| `HomeBusiness2024Retail` | `Current` |
| `HomeBusiness2021Retail`, `HomeBusiness2019Retail`, `ProPlus2021Retail` | `Current` |
| `O365BusinessRetail`, `O365ProPlusRetail` (Microsoft 365) | `Current` (can be changed, e.g. `MonthlyEnterprise`) |
| `ProPlus2024Volume`, `Standard2024Volume` | `PerpetualVL2024` |
| `ProPlus2021Volume`, `Standard2021Volume` | `PerpetualVL2021` |
| `ProPlus2019Volume`, `Standard2019Volume` | `PerpetualVL2019` |

The full list of Product IDs is in [Microsoft's documentation](https://learn.microsoft.com/en-us/office365/troubleshoot/installation/product-ids-supported-office-deployment-click-to-run). A wrong Product ID prevents activation.

> ⚠️ **Lifecycle:** Office 2019 has been out of support since **October 14, 2025**, and Office 2021 since **October 13, 2026**. They no longer receive security updates: the script warns about it, and new installs should use Office 2024 or Microsoft 365.

## Command-line usage

The script also works outside NinjaOne, from an elevated PowerShell prompt:

```powershell
.\Office-Manager.ps1 -Action Audit
```

```powershell
.\Office-Manager.ps1 -Action RemoveKey -LastFive 7KXYZ -DryRun
```

```powershell
.\Office-Manager.ps1 -Action Install -Product ProPlus2024Volume -OfficeLanguage en-us -ExcludedApps "Lync,Groove"
```

```powershell
.\Office-Manager.ps1 -Action Migrate -LastFive ALL -Product HomeBusiness2024Retail -CloseOfficeApps
```

Every parameter has an English and an Italian name, both always accepted:

| English | Italian | English | Italian |
|---|---|---|---|
| `-Action` | `-Azione` | `-RepairType` | `-TipoRiparazione` |
| `-LastFive` | `-UltimeCinqueCifre` | `-OfficeVersion` | `-VersioneOffice` |
| `-Product` | `-ProdottoOffice` | `-ChangeLanguage` | `-LinguaModifica` |
| `-Channel` | `-CanaleAggiornamento` | `-CleanVersion` | `-VersionePulizia` |
| `-OfficeLanguage` | `-Lingua` | `-OfflineFolder` | `-CartellaOffline` |
| `-Architecture` | `-Architettura` | `-MessageLanguage` | `-LinguaMessaggi` |
| `-ExcludedApps` | `-AppEscluse` | `-CloseOfficeApps` | `-ChiudiAppOffice` |
| `-ProductKey` | `-ChiaveProdotto` | `-RemoveMsi` | `-RimuoviMsi` |
| `-CustomField` | `-CampoPersonalizzato` | `-DryRun` | `-Simulazione` |
| `-OdtUrl` | `-UrlOdt` | | |

Command-line parameters take precedence over environment variables.

## Exit codes

| Code | Meaning |
|---|---|
| `0` | Completed |
| `1` | Unhandled error |
| `2` | Missing administrative privileges |
| `3` | Invalid parameters |
| `4` | Office Deployment Tool unavailable or not signed |
| `5` | ODT ended with an error |
| `6` | Post-operation check failed |
| `7` | Another run is already in progress |
| `8` | Office apps are open and forced shutdown was not allowed |
| `9` | Not enough disk space (< 6 GB for Install, < 10 GB for Migrate) |
| `10` | Requested key not found |
| `11` | Key removal failed |
| `12` | Blocked to protect licenses (incompatible products, versions or architecture) |
| `13` | PC running on battery |
| `14` | Office update or repair already in progress |
| `15` | Office not installed: action not applicable |
| `16` | Removing an MSI Office with Microsoft's Get Help tool failed |
| `17` | Operation started but not confirmed within the expected time |
| `18` | Key not accepted or activation failed |
| `3010` | Completed, restart required |

In NinjaOne you can use these codes in conditions and automations, for example a scheduled restart when the code is `3010`.

## Logs

- Script: `C:\ProgramData\OfficeManager\Logs\Office-Manager_YYYYMMDD_HHMMSS.log` (the last 30 are kept)
- ODT: `C:\ProgramData\OfficeManager\Logs\ODT_YYYYMMDD_HHMMSS\`
- ODT cache: `C:\ProgramData\OfficeManager\ODT\setup.exe`
- Local Office copy (Migrate only): `C:\ProgramData\OfficeManager\Source\` (deleted after a successful install or after 7 days)
- License snapshots: `C:\ProgramData\OfficeManager\Licenze\Licenze_YYYYMMDD_HHMMSS_<reason>.json` (last 100)

The output also shows up in the NinjaOne activity log.

## License protection

The script is designed to **never invalidate or waste licenses**. Before any operation that touches them:

| Situation | Behavior |
|---|---|
| Several licensed products on the PC (e.g. Office + Visio or Project) | `Migrate` stops with `12`: it would remove them all, including separate licenses |
| `Install` of a different version than the installed one (e.g. 2024 next to 2019) | Stops with `12`: ODT would reconfigure the existing product. Use `Migrate` |
| `Install` mixing Retail and Volume | Stops with `12` (exception: Visio/Project Volume next to Microsoft 365) |
| Requested architecture differs from the installed one | Stops with `12`, because changing it would reinstall everything. If you don't set the architecture, the installed one is used |
| Removing a **MAK** key | Warning: reactivating needs the full key and consumes another activation |
| Removing a **Retail** key | Warning: only 5 characters can be read from the PC, you need the full key or the Microsoft account |
| Key of a product that is still installed | Warning: that product will be left unlicensed |
| `Migrate` with `ALL` | Keys to remove are fixed at the start: the new Office's key is never touched |
| `Uninstall` with Visio/Project present | Explicit warning before removal |

Also:
- **JSON snapshot** of products and licenses (name, type, last 5 characters, status) before every key removal, uninstall or migration: a record of what was there.
- **Audit** shows each license's type: Retail, Volume MAK, Volume KMS, Subscription, OEM.
- After installing, the script **reports the license status**: key installed and activated, volume license, or activation left to the user.
- Long operations are blocked when the PC is **on battery** (`13`) or **an Office update is running** (`14`, after waiting 10 minutes): an interruption halfway would leave Office broken.

> No script can know which licenses you own: picking the right `prodottoOffice` is still up to you. A Product ID that doesn't match the purchased license (e.g. Volume instead of Retail) installs an Office that won't activate.

## Security

- The **product key** is never written in full to the logs (`XXXXX-XXXXX-XXXXX-XXXXX-ABCDE`), and the XML file that contains it is deleted right after the install, even on failure.
- ⚠️ NinjaOne script variables may remain visible in the activity history. For Volume/MAK keys, consider your organization's licensing workflows instead of script variables.
- `urlOdt` only accepts `download.microsoft.com` and `officecdn.microsoft.com`, and every downloaded executable must carry a valid Microsoft signature, otherwise it is discarded.

## Known limitations

- **Microsoft 365 with user licensing** ("vNext" licensing) does not use product keys: Diagnose reads it with Microsoft's `vnextdiag.ps1` script, which only sees the user running it. From NinjaOne as SYSTEM the user's license does not show up.
- **Repair and version change** rely on internal Office commands (`OfficeClickToRun.exe`, `OfficeC2RClient.exe`) that Microsoft only partly documents, so they may change. Full repair downloads everything again and turns paused updates back on.
- **ResetActivation** follows [Microsoft's manual steps](https://learn.microsoft.com/en-us/office/troubleshoot/activation/reset-office-365-proplus-activation-state) and covers the users signed in at that moment. As SYSTEM it cannot remove Office passwords from Credential Manager. Work accounts connected to Windows are not disconnected: Office may sign back in with that account.
- **DeepClean on an MSI Office** (2007-2016) still uses Microsoft's Get Help, which does not work in our December 2026 tests ([others report it too](https://learn.microsoft.com/de-de/answers/questions/6079682/dokumentation-veraltet-und-nicht-verwendetbar)): in that case the script stops with code `16`. Next to Microsoft 365, `VisioProRetail` and `ProjectProRetail` count as subscriptions and are removed with `M365`, not `2016`.
- Uninstall **does not remove MSI Office**: use `rimuoviMsi` during an install.
- Scraping the Download Center page may stop working if Microsoft changes the page: the script then automatically falls back to the next sources and to the cache. If needed, set `urlOdt`.
- Check the environment variable names NinjaOne generates the first time you set it up: one run with `Azione` set to `Audit` and `Simulazione` ticked is enough.

## Examples

The [`examples/`](examples/) folder contains the full definition of the NinjaOne script variables (name, type, options, default), command-line examples and ODT XML files equivalent to the ones the script generates, also handy for manual installs.

## Sources

- [Product IDs supported by ODT](https://learn.microsoft.com/en-us/office365/troubleshoot/installation/product-ids-supported-office-deployment-click-to-run)
- [ODT configuration options](https://learn.microsoft.com/deployoffice/office-deployment-tool-configuration-options)
- [Office Deployment Tool overview](https://learn.microsoft.com/deployoffice/overview-office-deployment-tool) · [ODT download](https://www.microsoft.com/download/details.aspx?id=49117) · [ODT release history](https://learn.microsoft.com/officeupdates/odt-release-history)
- [Removing MSI Office with RemoveMSI](https://learn.microsoft.com/deployoffice/upgrade-from-msi-version)
- [Office LTSC 2024 – deployment and PerpetualVL2024 channel](https://learn.microsoft.com/office/ltsc/2024/deploy)
- [SoftwareLicensingProduct WMI class](https://msdn.microsoft.com/en-us/library/cc534596(v=vs.85)) · [UninstallProductKey](https://learn.microsoft.com/en-us/previous-versions/windows/desktop/sppwmi/uninstallproductkey-softwarelicensingproduct)
- [Microsoft 365 license status (vnextdiag)](https://learn.microsoft.com/deployoffice/licensing-activation/vnextdiag)
- [Reset Microsoft 365 activation](https://learn.microsoft.com/en-us/office/troubleshoot/activation/reset-office-365-proplus-activation-state)
- Get Help command line: [overview](https://learn.microsoft.com/en-us/troubleshoot/microsoft-365/admin/miscellaneous/get-help-command-line-overview) · [reset activation](https://learn.microsoft.com/en-us/troubleshoot/microsoft-365/admin/miscellaneous/get-help-reset-office-activation) · [remove Office](https://learn.microsoft.com/en-us/troubleshoot/microsoft-365/admin/miscellaneous/get-help-office-uninstall)
- [Change the update channel](https://learn.microsoft.com/en-US/deployoffice/updates/change-update-channels)
- [VBScript deprecation](https://techcommunity.microsoft.com/blog/Windows-ITPro-blog/vbscript-deprecation-timelines-and-next-steps/4148301)
- [Office 2021 end of support](https://learn.microsoft.com/en-us/lifecycle/announcements/office-ltsc-2021-end-of-support) · [Office end of support resources](https://learn.microsoft.com/en-us/deployoffice/endofsupport/resources)
- NinjaOne: [Using variables in scripts](https://www.ninjaone.com/docs/endpoint-management/scripting-and-automation/using-variables-automation-scripts/) · [Script variable types](https://www.ninjaone.com/docs/endpoint-management/scripting-and-automation/automation-script-variable-types/) · [Ninja-Property-Set](https://www.ninjaone.com/docs/endpoint-management/scripting-and-automation/command-line-interface-cli/powershell-ninja-property-set/)

## License

[MIT](LICENSE)
