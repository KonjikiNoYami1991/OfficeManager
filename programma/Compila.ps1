#Requires -Version 5.1
<#
.SYNOPSIS
    Compila OfficeManager.exe con il compilatore C# incluso in Windows (.NET Framework 4). Non scarica nulla.
    Builds OfficeManager.exe with the C# compiler included in Windows. It downloads nothing.
.PARAMETER Destinazione
    Cartella in cui creare OfficeManager.exe. Predefinita: "uscita" nella cartella del progetto.
#>
param([string]$Destinazione)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$root = Split-Path $PSScriptRoot
if (-not $Destinazione) { $Destinazione = Join-Path $root 'uscita' }
$null = New-Item -ItemType Directory -Path $Destinazione -Force
$exe = Join-Path (Resolve-Path -LiteralPath $Destinazione).Path 'OfficeManager.exe'

# La versione ha un'unica fonte: il motore
if ((Get-Content -LiteralPath (Join-Path $root 'Office-Manager.ps1') -Raw) -notmatch "\`$ScriptVersion = '(\d+\.\d+\.\d+)'") { throw 'Versione del motore non trovata.' }
$version = $Matches[1]

$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (-not (Test-Path -LiteralPath $compiler)) { $compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe' }

$info = Join-Path ([IO.Path]::GetTempPath()) 'OfficeManager.AssemblyInfo.cs'
@"
using System.Reflection;
[assembly: AssemblyTitle("Office Manager")]
[assembly: AssemblyDescription("Gestione di Microsoft Office / Microsoft Office management")]
[assembly: AssemblyProduct("Office Manager")]
[assembly: AssemblyCopyright("MIT License")]
[assembly: AssemblyVersion("$version.0")]
[assembly: AssemblyFileVersion("$version.0")]
[assembly: AssemblyInformationalVersion("$version")]
[assembly: System.Runtime.Versioning.TargetFramework(".NETFramework,Version=v4.8")]
"@ | Set-Content -LiteralPath $info -Encoding ASCII

$arguments = @('/nologo', '/target:winexe', '/platform:anycpu', '/optimize+', '/warnaserror+', "/out:$exe",
    "/win32icon:$root\Office-Manager.ico", "/win32manifest:$PSScriptRoot\OfficeManager.manifest",
    "/reference:$([psobject].Assembly.Location)", '/reference:System.Windows.Forms.dll')
foreach ($f in @('Office-Manager.ps1', 'Office-Manager-GUI.ps1', 'Office-Manager.ico')) { $arguments += "/resource:$root\$f,$f" }
$arguments += @("$PSScriptRoot\OfficeManager.cs", $info)
try {
    & $compiler @arguments
    if ($LASTEXITCODE -ne 0) { throw "Compilazione non riuscita (codice $LASTEXITCODE)." }
}
finally { Remove-Item -LiteralPath $info -Force }

$hash = (Get-FileHash -LiteralPath $exe -Algorithm SHA256).Hash.ToLowerInvariant()
Set-Content -LiteralPath "$exe.sha256" -Value "$hash  OfficeManager.exe" -Encoding ASCII
Write-Output "Creato $exe, versione $version, $([math]::Round((Get-Item -LiteralPath $exe).Length / 1KB)) KB, SHA256 $hash"
