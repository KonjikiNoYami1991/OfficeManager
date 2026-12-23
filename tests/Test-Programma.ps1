<#
.SYNOPSIS
    Prove di OfficeManager.exe: dettagli del file, autodiagnosi con il motore vero, controllo con Microsoft Defender.
#>
param([Parameter(Mandatory)][string]$Programma)
$ErrorActionPreference = 'Stop'
$exe = (Resolve-Path -LiteralPath $Programma).Path
$v = (Get-Item -LiteralPath $exe).VersionInfo
$v | Format-List ProductName, FileDescription, FileVersion, ProductVersion, CompanyName, LegalCopyright | Out-String
$failed = 0

$engine = Get-Content -LiteralPath (Join-Path (Split-Path $PSScriptRoot) 'Office-Manager.ps1') -Raw
if ($engine -notmatch "\`$ScriptVersion = '([\d.]+)'" -or $v.ProductVersion.Trim() -ne $Matches[1]) { Write-Output '[FALLITO] Versione diversa dal motore'; $failed++ }

$out = Join-Path $env:TEMP 'programma-uscita.txt'
$p = Start-Process -FilePath $exe -ArgumentList '--selftest' -Wait -PassThru -RedirectStandardOutput $out
Get-Content -LiteralPath $out
if ($p.ExitCode -ne 0 -or -not (Select-String -LiteralPath $out -Pattern 'controlli caricati.*lingua' -Quiet)) { Write-Output "[FALLITO] Autodiagnosi (codice $($p.ExitCode))"; $failed++ }
if (@(Get-ChildItem -LiteralPath $env:ProgramData -Directory -Filter 'OfficeManager-programma-*').Count -gt 0) { Write-Output '[FALLITO] Cartella temporanea non eliminata'; $failed++ }

$defender = Join-Path $env:ProgramFiles 'Windows Defender\MpCmdRun.exe'
if (Test-Path -LiteralPath $defender) {
    $scan = & $defender -Scan -ScanType 3 -File $exe -DisableRemediation
    $scan
    # Il codice 2 vale sia per una minaccia sia per Defender non utilizzabile: decide il testo
    if (($scan -join ' ') -match 'found \d+ threat|Threat\s+:') { Write-Output '[FALLITO] Microsoft Defender segnala il programma'; $failed++ }
    elseif (($scan -join ' ') -notmatch 'no threats') { Write-Output "Controllo antivirus non riuscito (codice $LASTEXITCODE)." }
    $status = Get-MpComputerStatus -ErrorAction SilentlyContinue
    if ($status) { Write-Output "Firme antivirus: $($status.AntivirusSignatureVersion) del $($status.AntivirusSignatureLastUpdated)" }
}
else { Write-Output 'Microsoft Defender non presente: controllo saltato.' }
if ($failed -gt 0) { exit 1 }
Write-Output 'Programma: tutto bene.'
exit 0
