#Requires -Version 5.1
<#
.SYNOPSIS
    Interfaccia grafica di Office Manager: gestione completa di Microsoft Office con finestre e pulsanti.
    Office Manager graphical interface: full Microsoft Office management with windows and buttons.

.DESCRIPTION
    Finestra WPF per tecnici che lavorano direttamente sul PC. Non contiene la logica: ogni operazione viene
    eseguita da Office-Manager.ps1, che deve trovarsi nella stessa cartella. Lo stesso motore resta utilizzabile
    da NinjaOne e da riga di comando.

    Tre temi (Scuro, Chiaro, Intermedio) più "Segui Windows". Ogni operazione che modifica il PC chiede conferma
    e può essere prima simulata.

    Avvio consigliato: OfficeManager.exe, oppure doppio clic su Avvia-OfficeManager.bat (servono i privilegi di amministratore).

    ENGLISH
    WPF window for technicians working directly on the PC. It holds no logic: every operation is run by Office-Manager.ps1,
    which must be in the same folder. Three themes, Italian and English (it follows Windows; change it in Settings).
    Every operation that changes the PC asks for confirmation and can be simulated first.
    Recommended start: OfficeManager.exe, or double-click Avvia-OfficeManager.bat (administrator privileges needed).

.PARAMETER Selftest
    Carica finestra e temi, verifica controlli e contrasto dei colori, poi esce (0 = tutto bene).

.PARAMETER Anteprima
    Cartella in cui salvare le immagini PNG di tutte le pagine in tutti i temi, con dati di esempio.

.PARAMETER Lingua
    it oppure en, solo per questo avvio. / it or en, for this run only.

.PARAMETER Riapri
    Uso interno: posizione della finestra quando si riapre dopo il cambio di lingua.

.NOTES
    Nome:      Office-Manager-GUI.ps1
    Versione:  1.2.0
    Data:      2026-12-23
    Requisiti: Windows 10/11, Windows PowerShell 5.1, Office-Manager.ps1 3.2.0 o successivo.

    CHANGELOG
      1.2.0 - 2026-12-23
        Aggiunto:   interfaccia in italiano e inglese, con scelta in Impostazioni. È contenuta anche in OfficeManager.exe.
        Added:      interface in Italian and English, chosen in Settings. Also included in OfficeManager.exe.
      1.1.0 - 2026-12-23
        Aggiunto:   pacchetto offline nella pagina Installa e sostituisci.
      1.0.0 - 2026-12-23
        Aggiunto:   prima versione.
#>
[CmdletBinding()]
param(
    [switch]$Selftest,
    [string]$Anteprima,
    [ValidateSet('it', 'en')][string]$Lingua,
    [string]$Riapri
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$AppName      = 'Office Manager'
$GuiVersion   = '1.2.0'
$GuiDate      = '2026-12-23'
$EnginePath   = Join-Path $PSScriptRoot 'Office-Manager.ps1'
$IconPath     = Join-Path $PSScriptRoot 'Office-Manager.ico'
$DataDir      = Join-Path $env:ProgramData 'OfficeManager'
$StateFile    = Join-Path $DataDir 'stato.json'
$EngineLogDir = Join-Path $DataDir 'Logs'
$ConfigDir    = Join-Path $env:LOCALAPPDATA 'OfficeManager'
$ConfigFile   = Join-Path $ConfigDir 'impostazioni.json'
$GuiLogFile   = Join-Path $ConfigDir 'interfaccia.log'
$PowerShell51 = Join-Path $env:WINDIR 'System32\WindowsPowerShell\v1.0\powershell.exe'
$TestMode     = ($Selftest.IsPresent -or -not [string]::IsNullOrWhiteSpace($Anteprima))

Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Xaml

# ==========================================================================================
# 0. LINGUA: ogni testo sta nel codice in italiano e in inglese, uno accanto all'altro
# ==========================================================================================
$script:LanguageChoice = 'Sistema'
try {
    $saved = Get-Content -LiteralPath $ConfigFile -Raw -Encoding UTF8 -ErrorAction Stop | ConvertFrom-Json
    if ($saved.Lingua -in @('it', 'en')) { $script:LanguageChoice = [string]$saved.Lingua }
}
catch { $null = $_ }   # prima esecuzione o impostazioni di una versione precedente

function Test-EnglishChoice {
    param([string]$Choice)
    if ($Choice -eq 'Sistema') { return ((Get-UICulture).TwoLetterISOLanguageName -ne 'it') }
    return ($Choice -eq 'en')
}
$English = Test-EnglishChoice $(if ($Lingua) { $Lingua } else { $script:LanguageChoice })

function T {
    param([string]$Italian, [string]$InEnglish)
    if ($English) { return $InEnglish }
    return $Italian
}

# Il motore salva stato e tipo delle licenze sempre in italiano
$ShownNames = @{
    'Senza licenza' = 'Unlicensed'; 'Attivato' = 'Activated'; 'Periodo di tolleranza (OOB)' = 'Grace period (OOB)'
    'Periodo di tolleranza (OOT)' = 'Grace period (OOT)'; 'Periodo di tolleranza (non originale)' = 'Grace period (non-genuine)'
    'Notifica (non attivato)' = 'Notification (not activated)'; 'Periodo di tolleranza esteso' = 'Extended grace period'
    'Abbonamento' = 'Subscription'; 'Sconosciuto' = 'Unknown'; 'Altro' = 'Other'
}

function Get-Shown {
    param([string]$Value)
    if ($English) {
        if ($ShownNames.ContainsKey($Value)) { return $ShownNames[$Value] }
        return ($Value -replace '^Sconosciuto \(', 'Unknown (')
    }
    return $Value
}

function Write-GuiLog {
    param([string]$Message)
    try {
        if (-not (Test-Path -LiteralPath $ConfigDir)) { $null = New-Item -ItemType Directory -Path $ConfigDir -Force }
        if ((Test-Path -LiteralPath $GuiLogFile) -and (Get-Item -LiteralPath $GuiLogFile).Length -gt 1MB) { Move-Item -LiteralPath $GuiLogFile -Destination "$GuiLogFile.old" -Force }
        Add-Content -LiteralPath $GuiLogFile -Value ('[{0}] {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Message) -Encoding UTF8
    }
    catch { $null = $_ }
}

function Show-FatalError {
    param([string]$Message)
    Write-GuiLog (T "ERRORE: $Message" "ERROR: $Message")
    if ($TestMode) { Write-Output "ERRORE: $Message"; exit 1 }
    $null = [System.Windows.MessageBox]::Show($Message, $AppName, 'OK', 'Error')
    exit 1
}

# ==========================================================================================
# 1. AVVIO: STA, PRIVILEGI, ISTANZA UNICA
# ==========================================================================================
if (-not (Test-Path -LiteralPath $EnginePath)) {
    Show-FatalError (T "Manca Office-Manager.ps1.`n`nEstrai tutti i file nella stessa cartella:`n$PSScriptRoot" "Office-Manager.ps1 is missing.`n`nExtract all files to the same folder:`n$PSScriptRoot")
}

$isAdmin = (New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
$isSta = ([Threading.Thread]::CurrentThread.ApartmentState -eq 'STA')
if (-not $TestMode -and (-not $isAdmin -or -not $isSta)) {
    $relaunch = @{
        FilePath     = $PowerShell51
        ArgumentList = "-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File `"$PSCommandPath`""
        WindowStyle  = 'Hidden'
    }
    if (-not $isAdmin) { $relaunch.Verb = 'RunAs' }
    try { Start-Process @relaunch }
    catch { Show-FatalError (T "Per gestire Office servono i privilegi di amministratore.`n`nRiapri Office Manager e scegli Sì alla richiesta di Windows." "Managing Office needs administrator privileges.`n`nOpen Office Manager again and choose Yes when Windows asks.") }
    exit 0
}

$singleInstance = $null
if (-not $TestMode) {
    $created = $false
    $singleInstance = New-Object System.Threading.Mutex($true, 'Local\OfficeManagerInterfaccia', [ref]$created)
    if (-not $created) {
        $null = [System.Windows.MessageBox]::Show((T 'Office Manager è già aperto.' 'Office Manager is already open.'), $AppName, 'OK', 'Information')
        exit 0
    }
}

if (-not ('OmNative' -as [type])) {   # già presente se la finestra si riapre per il cambio di lingua
    Add-Type -TypeDefinition @'
using System;
using System.Collections;
using System.Collections.Concurrent;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;

public static class OmNative
{
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
    private static extern int SetCurrentProcessExplicitAppUserModelID(string id);
    [DllImport("dwmapi.dll")]
    private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attribute, ref int value, int size);

    public static void SetAppId(string id) { SetCurrentProcessExplicitAppUserModelID(id); }

    // 20 = DWMWA_USE_IMMERSIVE_DARK_MODE. Sulle versioni di Windows che non lo conoscono non succede nulla.
    public static void SetDarkTitleBar(IntPtr hwnd, bool dark)
    {
        int v = dark ? 1 : 0;
        try { DwmSetWindowAttribute(hwnd, 20, ref v, 4); } catch (DllNotFoundException) { }
    }
}

// Esegue il motore in un processo separato e raccoglie le righe senza bloccare la finestra.
public class OmRunner
{
    public readonly ConcurrentQueue<string> Lines = new ConcurrentQueue<string>();
    private Process process;
    private volatile bool outputClosed;
    private volatile bool errorClosed;

    public void Start(string file, string arguments, IDictionary variables, string[] clear, Encoding encoding)
    {
        ProcessStartInfo info = new ProcessStartInfo(file, arguments);
        info.UseShellExecute = false;
        info.CreateNoWindow = true;
        info.RedirectStandardOutput = true;
        info.RedirectStandardError = true;
        info.StandardOutputEncoding = encoding;
        info.StandardErrorEncoding = encoding;
        foreach (string name in clear) { info.EnvironmentVariables.Remove(name); }
        foreach (DictionaryEntry item in variables) { info.EnvironmentVariables[(string)item.Key] = Convert.ToString(item.Value); }
        process = new Process();
        process.StartInfo = info;
        process.OutputDataReceived += delegate(object s, DataReceivedEventArgs e) { if (e.Data == null) outputClosed = true; else Lines.Enqueue(e.Data); };
        process.ErrorDataReceived += delegate(object s, DataReceivedEventArgs e) { if (e.Data == null) errorClosed = true; else Lines.Enqueue(e.Data); };
        process.Start();
        process.BeginOutputReadLine();
        process.BeginErrorReadLine();
    }

    public bool Finished { get { return process != null && process.HasExited && outputClosed && errorClosed; } }
    public int ExitCode { get { return process.ExitCode; } }
}
'@
}

# ==========================================================================================
# 2. TEMI (unico punto in cui sono definiti i colori)
# ==========================================================================================
$Themes = @{
    Scuro = @{
        Bg = '#14161B'; Surface = '#1D2026'; SurfaceAlt = '#292D35'; Sidebar = '#191B21'; Border = '#373C46'; ControlBorder = '#747C8B'
        Text = '#F2F3F5'; Muted = '#AEB4BF'; Accent = '#D32F3A'; AccentHover = '#B82731'; OnAccent = '#FFFFFF'; AccentText = '#FF8A90'
        Ok = '#5FD08A'; Warn = '#F2C14E'; Err = '#FF8A80'; Overlay = '#B3000000'
    }
    Chiaro = @{
        Bg = '#F3F4F7'; Surface = '#FFFFFF'; SurfaceAlt = '#ECEEF2'; Sidebar = '#FFFFFF'; Border = '#D8DCE3'; ControlBorder = '#7E8592'
        Text = '#1A1D23'; Muted = '#565D69'; Accent = '#C4202B'; AccentHover = '#A31A24'; OnAccent = '#FFFFFF'; AccentText = '#B01823'
        Ok = '#17713B'; Warn = '#855500'; Err = '#B3261E'; Overlay = '#80000000'
    }
    Intermedio = @{
        Bg = '#3A3F48'; Surface = '#474D57'; SurfaceAlt = '#535A66'; Sidebar = '#414650'; Border = '#626A77'; ControlBorder = '#AAB1BD'
        Text = '#FFFFFF'; Muted = '#DADEE5'; Accent = '#C4202B'; AccentHover = '#A31A24'; OnAccent = '#FFFFFF'; AccentText = '#FFC2C5'
        Ok = '#9BE8B8'; Warn = '#FFDC85'; Err = '#FFC4BD'; Overlay = '#99000000'
    }
}

function New-ThemeDictionary {
    param([string]$Name)
    $dict = New-Object System.Windows.ResourceDictionary
    foreach ($k in $Themes[$Name].Keys) {
        $brush = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.ColorConverter]::ConvertFromString($Themes[$Name][$k]))
        $brush.Freeze()
        $dict.Add($k, $brush)
    }
    return $dict
}

function Get-WindowsTheme {
    $v = Get-ItemProperty -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize' -ErrorAction SilentlyContinue
    if ($v -and $v.PSObject.Properties['AppsUseLightTheme'] -and $v.AppsUseLightTheme -eq 0) { return 'Scuro' }
    return 'Chiaro'
}

function Get-Contrast {
    param([string]$A, [string]$B)
    $lum = {
        param($hex)
        $c = [System.Windows.Media.ColorConverter]::ConvertFromString($hex)
        $n = foreach ($x in @($c.R, $c.G, $c.B)) { $y = $x / 255; if ($y -le 0.03928) { $y / 12.92 } else { [math]::Pow(($y + 0.055) / 1.055, 2.4) } }
        0.2126 * $n[0] + 0.7152 * $n[1] + 0.0722 * $n[2]
    }
    $l = @((& $lum $A), (& $lum $B)) | Sort-Object -Descending
    return ($l[0] + 0.05) / ($l[1] + 0.05)
}

# ==========================================================================================
# 3. FINESTRA
# ==========================================================================================
# I testi hanno la forma [[italiano||inglese]]: al caricamento resta solo la lingua scelta
$Xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Office Manager" Width="1160" Height="780" MinWidth="940" MinHeight="620" WindowStartupLocation="CenterScreen"
        FontFamily="Segoe UI" FontSize="14" UseLayoutRounding="True" TextOptions.TextFormattingMode="Display"
        Background="{DynamicResource Bg}" Foreground="{DynamicResource Text}">
  <Window.Resources>
    <FontFamily x:Key="Icons">Segoe Fluent Icons, Segoe MDL2 Assets</FontFamily>

    <Style x:Key="FocusRing">
      <Setter Property="Control.Template"><Setter.Value><ControlTemplate>
        <Rectangle Margin="-3" RadiusX="9" RadiusY="9" StrokeThickness="2" Stroke="{DynamicResource Text}"/>
      </ControlTemplate></Setter.Value></Setter>
    </Style>

    <Style TargetType="TextBlock"><Setter Property="Foreground" Value="{DynamicResource Text}"/><Setter Property="TextWrapping" Value="Wrap"/></Style>
    <Style x:Key="H1" TargetType="TextBlock"><Setter Property="Foreground" Value="{DynamicResource Text}"/><Setter Property="FontSize" Value="26"/><Setter Property="FontWeight" Value="SemiBold"/></Style>
    <Style x:Key="H2" TargetType="TextBlock"><Setter Property="Foreground" Value="{DynamicResource Text}"/><Setter Property="FontSize" Value="17"/><Setter Property="FontWeight" Value="SemiBold"/><Setter Property="TextWrapping" Value="Wrap"/></Style>
    <Style x:Key="Sub" TargetType="TextBlock"><Setter Property="Foreground" Value="{DynamicResource Muted}"/><Setter Property="TextWrapping" Value="Wrap"/><Setter Property="Margin" Value="0,4,0,0"/></Style>
    <Style x:Key="Lbl" TargetType="TextBlock"><Setter Property="Foreground" Value="{DynamicResource Muted}"/><Setter Property="FontSize" Value="13"/><Setter Property="Margin" Value="0,14,0,6"/></Style>
    <Style x:Key="Ico" TargetType="TextBlock"><Setter Property="FontFamily" Value="{StaticResource Icons}"/><Setter Property="Foreground" Value="{DynamicResource AccentText}"/><Setter Property="FontSize" Value="20"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
    <Style x:Key="Card" TargetType="Border">
      <Setter Property="Background" Value="{DynamicResource Surface}"/><Setter Property="BorderBrush" Value="{DynamicResource Border}"/>
      <Setter Property="BorderThickness" Value="1"/><Setter Property="CornerRadius" Value="12"/><Setter Property="Padding" Value="22,20"/><Setter Property="Margin" Value="0,0,0,16"/>
    </Style>

    <Style x:Key="Btn" TargetType="Button">
      <Setter Property="Foreground" Value="{DynamicResource Text}"/><Setter Property="Background" Value="{DynamicResource SurfaceAlt}"/>
      <Setter Property="BorderBrush" Value="{DynamicResource Border}"/><Setter Property="Padding" Value="18,9"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="FocusVisualStyle" Value="{StaticResource FocusRing}"/><Setter Property="ToolTipService.ShowOnDisabled" Value="True"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
        <Border x:Name="B" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="7" Padding="{TemplateBinding Padding}">
          <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" TextElement.Foreground="{TemplateBinding Foreground}"/></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="BorderBrush" Value="{DynamicResource ControlBorder}"/></Trigger>
          <Trigger Property="IsPressed" Value="True"><Setter TargetName="B" Property="Opacity" Value="0.8"/></Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter TargetName="B" Property="Opacity" Value="0.45"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="Button" BasedOn="{StaticResource Btn}"/>
    <Style x:Key="Primary" TargetType="Button" BasedOn="{StaticResource Btn}">
      <Setter Property="Background" Value="{DynamicResource Accent}"/><Setter Property="BorderBrush" Value="{DynamicResource Accent}"/>
      <Setter Property="Foreground" Value="{DynamicResource OnAccent}"/><Setter Property="FontWeight" Value="SemiBold"/>
      <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource AccentHover}"/></Trigger></Style.Triggers>
    </Style>

    <Style x:Key="Nav" TargetType="RadioButton">
      <Setter Property="GroupName" Value="Nav"/><Setter Property="Cursor" Value="Hand"/><Setter Property="Margin" Value="10,2"/><Setter Property="FocusVisualStyle" Value="{StaticResource FocusRing}"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RadioButton">
        <Border x:Name="B" Background="Transparent" CornerRadius="8" Padding="12,10"><StackPanel Orientation="Horizontal">
          <Border x:Name="Mark" Width="3" Height="18" CornerRadius="2" Margin="0,0,11,0" Background="Transparent"/>
          <TextBlock x:Name="I" Text="{TemplateBinding Tag}" FontFamily="{StaticResource Icons}" FontSize="17" Width="30" VerticalAlignment="Center" Foreground="{DynamicResource Muted}"/>
          <TextBlock x:Name="T" Text="{TemplateBinding Content}" VerticalAlignment="Center" Foreground="{DynamicResource Muted}"/></StackPanel></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Background" Value="{DynamicResource SurfaceAlt}"/></Trigger>
          <Trigger Property="IsChecked" Value="True">
            <Setter TargetName="B" Property="Background" Value="{DynamicResource SurfaceAlt}"/><Setter TargetName="Mark" Property="Background" Value="{DynamicResource AccentText}"/>
            <Setter TargetName="I" Property="Foreground" Value="{DynamicResource AccentText}"/><Setter TargetName="T" Property="Foreground" Value="{DynamicResource Text}"/><Setter TargetName="T" Property="FontWeight" Value="SemiBold"/>
          </Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>

    <Style TargetType="RadioButton">
      <Setter Property="Foreground" Value="{DynamicResource Text}"/><Setter Property="Cursor" Value="Hand"/><Setter Property="Margin" Value="0,5,24,5"/><Setter Property="FocusVisualStyle" Value="{StaticResource FocusRing}"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RadioButton">
        <StackPanel Orientation="Horizontal" Background="Transparent">
          <Grid Width="18" Height="18" Margin="0,0,9,0" VerticalAlignment="Center"><Ellipse x:Name="O" Fill="{DynamicResource Surface}" Stroke="{DynamicResource ControlBorder}" StrokeThickness="1.5"/><Ellipse x:Name="D" Width="8" Height="8" Fill="{DynamicResource OnAccent}" Visibility="Collapsed"/></Grid>
          <ContentPresenter VerticalAlignment="Center" TextElement.Foreground="{TemplateBinding Foreground}"/></StackPanel>
        <ControlTemplate.Triggers><Trigger Property="IsChecked" Value="True"><Setter TargetName="O" Property="Fill" Value="{DynamicResource Accent}"/><Setter TargetName="O" Property="Stroke" Value="{DynamicResource AccentText}"/><Setter TargetName="D" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>

    <Style TargetType="CheckBox">
      <Setter Property="Foreground" Value="{DynamicResource Text}"/><Setter Property="Cursor" Value="Hand"/><Setter Property="Margin" Value="0,5,24,5"/><Setter Property="FocusVisualStyle" Value="{StaticResource FocusRing}"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="CheckBox">
        <DockPanel Background="Transparent">
          <Border x:Name="B" Width="18" Height="18" CornerRadius="4" BorderThickness="1.5" BorderBrush="{DynamicResource ControlBorder}" Background="{DynamicResource Surface}" Margin="0,0,9,0" VerticalAlignment="Center">
            <TextBlock x:Name="C" Text="&#xE73E;" FontFamily="{StaticResource Icons}" FontSize="12" Foreground="{DynamicResource OnAccent}" HorizontalAlignment="Center" VerticalAlignment="Center" Visibility="Collapsed"/></Border>
          <ContentPresenter VerticalAlignment="Center" TextElement.Foreground="{TemplateBinding Foreground}"/></DockPanel>
        <ControlTemplate.Triggers>
          <Trigger Property="IsChecked" Value="True"><Setter TargetName="B" Property="Background" Value="{DynamicResource Accent}"/><Setter TargetName="B" Property="BorderBrush" Value="{DynamicResource AccentText}"/><Setter TargetName="C" Property="Visibility" Value="Visible"/></Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.45"/></Trigger>
        </ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>

    <Style TargetType="TextBox">
      <Setter Property="Foreground" Value="{DynamicResource Text}"/><Setter Property="CaretBrush" Value="{DynamicResource Text}"/><Setter Property="Background" Value="{DynamicResource Bg}"/>
      <Setter Property="BorderBrush" Value="{DynamicResource ControlBorder}"/><Setter Property="Padding" Value="9,0"/><Setter Property="Height" Value="38"/><Setter Property="VerticalContentAlignment" Value="Center"/><Setter Property="SelectionBrush" Value="{DynamicResource Accent}"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TextBox">
        <Border x:Name="B" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="7"><ScrollViewer x:Name="PART_ContentHost" Margin="{TemplateBinding Padding}" VerticalAlignment="{TemplateBinding VerticalContentAlignment}"/></Border>
        <ControlTemplate.Triggers><Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="B" Property="BorderBrush" Value="{DynamicResource AccentText}"/></Trigger></ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>

    <Style TargetType="ComboBoxItem">
      <Setter Property="Foreground" Value="{DynamicResource Text}"/><Setter Property="Padding" Value="12,8"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ComboBoxItem">
        <Border x:Name="B" Background="Transparent" Padding="{TemplateBinding Padding}" CornerRadius="5" Margin="4,1"><ContentPresenter TextElement.Foreground="{TemplateBinding Foreground}"/></Border>
        <ControlTemplate.Triggers><Trigger Property="IsHighlighted" Value="True"><Setter TargetName="B" Property="Background" Value="{DynamicResource SurfaceAlt}"/></Trigger></ControlTemplate.Triggers>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="ComboBox">
      <Setter Property="Foreground" Value="{DynamicResource Text}"/><Setter Property="Height" Value="38"/><Setter Property="Cursor" Value="Hand"/><Setter Property="FocusVisualStyle" Value="{StaticResource FocusRing}"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ComboBox">
        <Grid>
          <ToggleButton Focusable="False" ClickMode="Press" IsChecked="{Binding IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}">
            <ToggleButton.Template><ControlTemplate TargetType="ToggleButton"><Border x:Name="B" Background="{DynamicResource Bg}" BorderBrush="{DynamicResource ControlBorder}" BorderThickness="1" CornerRadius="7">
              <TextBlock Text="&#xE70D;" FontFamily="{StaticResource Icons}" FontSize="11" Foreground="{DynamicResource Muted}" HorizontalAlignment="Right" VerticalAlignment="Center" Margin="0,0,12,0"/></Border>
              <ControlTemplate.Triggers><Trigger Property="IsChecked" Value="True"><Setter TargetName="B" Property="BorderBrush" Value="{DynamicResource AccentText}"/></Trigger></ControlTemplate.Triggers></ControlTemplate></ToggleButton.Template>
          </ToggleButton>
          <ContentPresenter IsHitTestVisible="False" Content="{TemplateBinding SelectionBoxItem}" Margin="12,0,32,0" VerticalAlignment="Center" TextElement.Foreground="{TemplateBinding Foreground}"/>
          <Popup x:Name="PART_Popup" IsOpen="{TemplateBinding IsDropDownOpen}" Placement="Bottom" AllowsTransparency="True" Focusable="False" PopupAnimation="Fade">
            <Border Background="{DynamicResource Surface}" BorderBrush="{DynamicResource ControlBorder}" BorderThickness="1" CornerRadius="8" Margin="0,4,0,0" MinWidth="{TemplateBinding ActualWidth}" MaxHeight="330">
              <ScrollViewer Margin="0,4"><ItemsPresenter/></ScrollViewer></Border>
          </Popup>
        </Grid>
      </ControlTemplate></Setter.Value></Setter>
    </Style>

    <Style TargetType="ScrollBar">
      <Setter Property="Width" Value="12"/><Setter Property="MinWidth" Value="12"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ScrollBar">
        <Track x:Name="PART_Track" IsDirectionReversed="True">
          <Track.DecreaseRepeatButton><RepeatButton Command="ScrollBar.PageUpCommand" Opacity="0" Focusable="False"/></Track.DecreaseRepeatButton>
          <Track.IncreaseRepeatButton><RepeatButton Command="ScrollBar.PageDownCommand" Opacity="0" Focusable="False"/></Track.IncreaseRepeatButton>
          <Track.Thumb><Thumb><Thumb.Template><ControlTemplate TargetType="Thumb"><Border Background="{DynamicResource ControlBorder}" CornerRadius="3" Margin="3,2" Opacity="0.75"/></ControlTemplate></Thumb.Template></Thumb></Track.Thumb>
        </Track>
      </ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="ToolTip">
      <Setter Property="Foreground" Value="{DynamicResource Text}"/><Setter Property="MaxWidth" Value="360"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ToolTip"><Border Background="{DynamicResource Surface}" BorderBrush="{DynamicResource ControlBorder}" BorderThickness="1" CornerRadius="7" Padding="12,8">
        <ContentPresenter><ContentPresenter.Resources><Style TargetType="TextBlock"><Setter Property="TextWrapping" Value="Wrap"/><Setter Property="Foreground" Value="{DynamicResource Text}"/></Style></ContentPresenter.Resources></ContentPresenter></Border></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style TargetType="ProgressBar">
      <Setter Property="Height" Value="4"/><Setter Property="Foreground" Value="{DynamicResource AccentText}"/><Setter Property="Background" Value="{DynamicResource SurfaceAlt}"/><Setter Property="BorderThickness" Value="0"/>
    </Style>

    <DataTemplate x:Key="LicenseRow">
      <Border BorderBrush="{DynamicResource Border}" BorderThickness="0,1,0,0" Padding="0,12"><Grid><Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
        <StackPanel><TextBlock Text="{Binding Titolo}" FontWeight="SemiBold"/><TextBlock Text="{Binding Sotto}" Foreground="{DynamicResource Muted}" FontSize="13" Margin="0,2,0,0"/></StackPanel>
        <StackPanel Grid.Column="1" Orientation="Horizontal" VerticalAlignment="Center" Margin="16,0,0,0">
          <TextBlock x:Name="I" Text="{Binding Icona}" FontFamily="{StaticResource Icons}" VerticalAlignment="Center" Margin="0,0,8,0" Foreground="{DynamicResource Warn}"/>
          <TextBlock x:Name="S" Text="{Binding Stato}" VerticalAlignment="Center" Foreground="{DynamicResource Warn}"/></StackPanel></Grid></Border>
      <DataTemplate.Triggers>
        <DataTrigger Binding="{Binding Livello}" Value="OK"><Setter TargetName="I" Property="Foreground" Value="{DynamicResource Ok}"/><Setter TargetName="S" Property="Foreground" Value="{DynamicResource Ok}"/></DataTrigger>
        <DataTrigger Binding="{Binding Livello}" Value="ERRORE"><Setter TargetName="I" Property="Foreground" Value="{DynamicResource Err}"/><Setter TargetName="S" Property="Foreground" Value="{DynamicResource Err}"/></DataTrigger>
      </DataTemplate.Triggers>
    </DataTemplate>
  </Window.Resources>

  <Grid>
    <Grid.ColumnDefinitions><ColumnDefinition Width="232"/><ColumnDefinition/></Grid.ColumnDefinitions>
    <Grid.RowDefinitions><RowDefinition/><RowDefinition Height="Auto"/></Grid.RowDefinitions>

    <Border Background="{DynamicResource Sidebar}" BorderBrush="{DynamicResource Border}" BorderThickness="0,0,1,0" Grid.RowSpan="2">
      <DockPanel LastChildFill="False">
        <StackPanel DockPanel.Dock="Top" Orientation="Horizontal" Margin="22,24,16,22"><Image x:Name="Logo" Width="38" Height="38" RenderOptions.BitmapScalingMode="HighQuality"/>
          <StackPanel Margin="12,0,0,0" VerticalAlignment="Center"><TextBlock Text="Office Manager" FontWeight="SemiBold" FontSize="16"/><TextBlock x:Name="VersionText" FontSize="12" Foreground="{DynamicResource Muted}"/></StackPanel></StackPanel>
        <StackPanel DockPanel.Dock="Top">
          <RadioButton x:Name="NavHome" Style="{StaticResource Nav}" Tag="&#xE80F;" Content="[[Panoramica||Overview]]"/>
          <RadioButton x:Name="NavInstall" Style="{StaticResource Nav}" Tag="&#xE896;" Content="[[Installa e sostituisci||Install and replace]]"/>
          <RadioButton x:Name="NavLicense" Style="{StaticResource Nav}" Tag="&#xE8D7;" Content="[[Licenze||Licenses]]"/>
          <RadioButton x:Name="NavUpdate" Style="{StaticResource Nav}" Tag="&#xE895;" Content="[[Aggiornamenti||Updates]]"/>
          <RadioButton x:Name="NavModify" Style="{StaticResource Nav}" Tag="&#xE70F;" Content="[[App e lingue||Apps and languages]]"/>
          <RadioButton x:Name="NavRepair" Style="{StaticResource Nav}" Tag="&#xE90F;" Content="[[Ripara e controlla||Repair and check]]"/>
          <RadioButton x:Name="NavRemove" Style="{StaticResource Nav}" Tag="&#xE74D;" Content="[[Rimuovi||Remove]]"/>
        </StackPanel>
        <StackPanel DockPanel.Dock="Bottom" Margin="0,0,0,14">
          <RadioButton x:Name="NavLog" Style="{StaticResource Nav}" Tag="&#xE8A5;" Content="[[Registro||Log]]"/>
          <RadioButton x:Name="NavSettings" Style="{StaticResource Nav}" Tag="&#xE713;" Content="[[Impostazioni||Settings]]"/>
        </StackPanel>
      </DockPanel>
    </Border>

    <Grid Grid.Column="1" x:Name="Pages">

      <ScrollViewer x:Name="PageHome" VerticalScrollBarVisibility="Auto" Visibility="Collapsed"><StackPanel Margin="32,28,32,16" MaxWidth="980">
        <DockPanel Margin="0,0,0,20"><Button x:Name="BtnRefresh" DockPanel.Dock="Right" Content="[[Aggiorna i dati||Refresh]]" VerticalAlignment="Center" ToolTip="[[Rilegge Office, licenze e PC. Non modifica nulla. Tasto F5.||Reads Office, licenses and PC again. Changes nothing. F5 key.]]"/>
          <StackPanel><TextBlock Text="[[Panoramica||Overview]]" Style="{StaticResource H1}"/><TextBlock x:Name="HomeWhen" Style="{StaticResource Sub}"/></StackPanel></DockPanel>
        <Border Style="{StaticResource Card}"><StackPanel>
          <TextBlock x:Name="OfficeName" FontSize="22" FontWeight="SemiBold"/>
          <TextBlock x:Name="OfficeSub" Style="{StaticResource Sub}"/>
          <UniformGrid Columns="4" Margin="0,20,0,0">
            <StackPanel><TextBlock Text="[[Versione||Version]]" Foreground="{DynamicResource Muted}" FontSize="13"/><TextBlock x:Name="InfoVersion" Margin="0,3,8,0"/></StackPanel>
            <StackPanel><TextBlock Text="[[Canale||Channel]]" Foreground="{DynamicResource Muted}" FontSize="13"/><TextBlock x:Name="InfoChannel" Margin="0,3,8,0"/></StackPanel>
            <StackPanel><TextBlock Text="[[Lingue||Languages]]" Foreground="{DynamicResource Muted}" FontSize="13"/><TextBlock x:Name="InfoLang" Margin="0,3,8,0"/></StackPanel>
            <StackPanel><TextBlock Text="[[Aggiornamenti||Updates]]" Foreground="{DynamicResource Muted}" FontSize="13"/><TextBlock x:Name="InfoUpdates" Margin="0,3,8,0"/></StackPanel>
          </UniformGrid></StackPanel></Border>
        <Border Style="{StaticResource Card}"><StackPanel><TextBlock Text="[[Licenze||Licenses]]" Style="{StaticResource H2}" Margin="0,0,0,10"/><ItemsControl x:Name="HomeLicenses" Focusable="False" ItemTemplate="{StaticResource LicenseRow}"/><TextBlock x:Name="HomeNoLicense" Style="{StaticResource Sub}"/></StackPanel></Border>
        <Border Style="{StaticResource Card}"><StackPanel><DockPanel><Button x:Name="BtnCopy" DockPanel.Dock="Right" Content="[[Copia riepilogo||Copy summary]]" ToolTip="[[Copia negli appunti i dati del PC, di Office e delle licenze, pronti per un ticket o l'inventario.||Copies PC, Office and license details to the clipboard, ready for a ticket or an inventory.]]"/><TextBlock Text="[[Questo PC||This PC]]" Style="{StaticResource H2}" VerticalAlignment="Center"/></DockPanel><TextBlock x:Name="PcInfo" Style="{StaticResource Sub}" LineHeight="23" Margin="0,8,0,0"/></StackPanel></Border>
      </StackPanel></ScrollViewer>

      <ScrollViewer x:Name="PageInstall" VerticalScrollBarVisibility="Auto" Visibility="Collapsed"><StackPanel Margin="32,28,32,16" MaxWidth="980">
        <TextBlock Text="[[Installa e sostituisci||Install and replace]]" Style="{StaticResource H1}"/><TextBlock Text="[[Scegli il prodotto che corrisponde alla licenza che hai acquistato: un prodotto diverso si installa ma non si attiva.||Choose the product that matches the license you bought: a different one installs but does not activate.]]" Style="{StaticResource Sub}" Margin="0,4,0,20"/>
        <Border Style="{StaticResource Card}"><StackPanel>
          <WrapPanel><RadioButton x:Name="ModeInstall" GroupName="Mode" IsChecked="True" Content="[[Installa||Install]]" ToolTip="[[Per un PC senza Office, o per aggiungere un prodotto compatibile come Visio.||For a PC without Office, or to add a compatible product such as Visio.]]"/><RadioButton x:Name="ModeMigrate" GroupName="Mode" Content="[[Sostituisci l'Office presente||Replace the current Office]]" ToolTip="[[Scarica prima il nuovo Office, poi rimuove il vecchio e installa il nuovo. Se il download fallisce, il vecchio resta al suo posto.||Downloads the new Office first, then removes the old one and installs the new one. If the download fails, the old one stays in place.]]"/><RadioButton x:Name="ModeOffline" GroupName="Mode" Content="[[Prepara un pacchetto offline||Prepare an offline package]]" ToolTip="[[Scarica Office in una cartella o su una chiavetta, per installarlo su altri PC senza Internet. Su questo PC non installa nulla.||Downloads Office to a folder or USB drive, to install it on other PCs without Internet. Nothing is installed on this PC.]]"/></WrapPanel>
          <TextBlock Text="[[Prodotto||Product]]" Style="{StaticResource Lbl}"/><ComboBox x:Name="CmbProduct"/>
          <Grid><Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="16"/><ColumnDefinition/><ColumnDefinition Width="16"/><ColumnDefinition/></Grid.ColumnDefinitions>
            <StackPanel><TextBlock Text="[[Lingua||Language]]" Style="{StaticResource Lbl}"/><ComboBox x:Name="CmbLang"/></StackPanel>
            <StackPanel Grid.Column="2"><TextBlock Text="[[Architettura||Architecture]]" Style="{StaticResource Lbl}"/><ComboBox x:Name="CmbArch" ToolTip="[[Automatica usa quella già installata, altrimenti 64 bit.||Automatic uses the installed one, otherwise 64-bit.]]"/></StackPanel>
            <StackPanel Grid.Column="4"><TextBlock Text="[[Canale||Channel]]" Style="{StaticResource Lbl}"/><ComboBox x:Name="CmbInstallChannel" ToolTip="[[Automatico va bene quasi sempre.||Automatic is right almost every time.]]"/></StackPanel></Grid>
          <TextBlock x:Name="LblFolder" Text="[[Cartella del pacchetto offline (facoltativa)||Offline package folder (optional)]]" Style="{StaticResource Lbl}"/>
          <Grid><Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions><TextBox x:Name="TxtFolder" ToolTip="[[Se la indichi, Office si installa da qui invece che da Internet. Per una cartella di rete scrivi \\server\cartella: le lettere delle unità di rete non si vedono come amministratore.||If set, Office installs from here instead of the Internet. For a network folder type \\server\folder: network drive letters are not visible to administrators.]]"/><Button x:Name="BtnFolder" Grid.Column="1" Content="[[Sfoglia||Browse]]" Margin="12,0,0,0"/></Grid>
          <StackPanel x:Name="InstallOnly">
          <TextBlock Text="[[App da installare||Apps to install]]" Style="{StaticResource Lbl}"/><WrapPanel x:Name="InstallApps"/>
          <TextBlock Text="[[Chiave di licenza (facoltativa)||License key (optional)]]" Style="{StaticResource Lbl}"/><TextBox x:Name="TxtInstallKey" MaxLength="29" CharacterCasing="Upper" ToolTip="[[25 caratteri. Se la licenza è legata a un account Microsoft lascia vuoto e accedi al primo avvio di Office.||25 characters. If the license is linked to a Microsoft account, leave it empty and sign in when you first open Office.]]"/>
          <CheckBox x:Name="ChkMsi" Content="[[Rimuovi anche le vecchie versioni di Office installate da DVD o MSI||Also remove old Office versions installed from DVD or MSI]]" Margin="0,14,0,0"/>
          <CheckBox x:Name="ChkOldKeys" Content="[[Alla fine togli le chiavi del vecchio Office||Remove the old Office keys at the end]]" Visibility="Collapsed" Margin="0,8,0,0" ToolTip="[[Prima assicurati di avere la chiave completa o l'account a cui è legata: dal PC si leggono solo gli ultimi 5 caratteri.||First make sure you have the full key or the account it is linked to: only the last 5 characters can be read from the PC.]]"/>
          </StackPanel>
          <Button x:Name="BtnInstall" Style="{StaticResource Primary}" Content="[[Installa Office||Install Office]]" HorizontalAlignment="Left" Margin="0,22,0,0"/>
        </StackPanel></Border>
      </StackPanel></ScrollViewer>

      <ScrollViewer x:Name="PageLicense" VerticalScrollBarVisibility="Auto" Visibility="Collapsed"><StackPanel Margin="32,28,32,16" MaxWidth="980">
        <TextBlock Text="[[Licenze||Licenses]]" Style="{StaticResource H1}"/><TextBlock Text="[[Solo licenze regolari: qui inserisci le tue chiavi, non se ne creano.||Genuine licenses only: you enter your own keys here, none are created.]]" Style="{StaticResource Sub}" Margin="0,4,0,20"/>
        <Border Style="{StaticResource Card}"><StackPanel><TextBlock Text="[[Presenti su questo PC||On this PC]]" Style="{StaticResource H2}" Margin="0,0,0,10"/><ItemsControl x:Name="LicenseList" Focusable="False" ItemTemplate="{StaticResource LicenseRow}"/><TextBlock x:Name="LicenseNone" Style="{StaticResource Sub}"/></StackPanel></Border>
        <Border Style="{StaticResource Card}"><StackPanel><TextBlock Text="[[Inserisci una chiave||Add a key]]" Style="{StaticResource H2}"/><TextBlock Text="[[La chiave viene inserita nell'Office già installato e attivata sui server Microsoft.||The key is added to the installed Office and activated on Microsoft's servers.]]" Style="{StaticResource Sub}"/>
          <Grid Margin="0,14,0,0"><Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions><TextBox x:Name="TxtKey" MaxLength="29" CharacterCasing="Upper" ToolTip="[[Formato XXXXX-XXXXX-XXXXX-XXXXX-XXXXX. I trattini si aggiungono da soli.||Format XXXXX-XXXXX-XXXXX-XXXXX-XXXXX. Dashes are added for you.]]"/><Button x:Name="BtnActivate" Grid.Column="1" Style="{StaticResource Primary}" Content="[[Inserisci e attiva||Add and activate]]" Margin="12,0,0,0"/></Grid></StackPanel></Border>
        <Border Style="{StaticResource Card}"><StackPanel><TextBlock Text="[[Togli una chiave||Remove a key]]" Style="{StaticResource H2}"/><TextBlock Text="[[Utile quando sposti la licenza su un altro PC. Dal PC si leggono solo gli ultimi 5 caratteri: tieni da parte la chiave completa.||Useful when you move the license to another PC. Only the last 5 characters can be read from the PC: keep the full key somewhere safe.]]" Style="{StaticResource Sub}"/>
          <Grid Margin="0,14,0,0"><Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions><ComboBox x:Name="CmbKeys"/><Button x:Name="BtnRemoveKey" Grid.Column="1" Content="[[Togli chiave||Remove key]]" Margin="12,0,0,0"/></Grid></StackPanel></Border>
        <Border Style="{StaticResource Card}"><DockPanel><Button x:Name="BtnReset" DockPanel.Dock="Right" Content="[[Azzera attivazione||Reset activation]]" VerticalAlignment="Center" Margin="20,0,0,0"/><StackPanel><TextBlock Text="[[Microsoft 365 non si attiva?||Microsoft 365 won't activate?]]" Style="{StaticResource H2}"/><TextBlock Text="[[Esce da tutti gli account Office e cancella l'attivazione, con i passaggi indicati da Microsoft. Poi basta accedere di nuovo.||Signs out of all Office accounts and clears the activation, following Microsoft's steps. Then just sign in again.]]" Style="{StaticResource Sub}"/></StackPanel></DockPanel></Border>
      </StackPanel></ScrollViewer>

      <ScrollViewer x:Name="PageUpdate" VerticalScrollBarVisibility="Auto" Visibility="Collapsed"><StackPanel Margin="32,28,32,16" MaxWidth="980">
        <TextBlock Text="[[Aggiornamenti||Updates]]" Style="{StaticResource H1}"/><TextBlock x:Name="UpdateSub" Style="{StaticResource Sub}" Margin="0,4,0,20"/>
        <Border Style="{StaticResource Card}"><DockPanel><Button x:Name="BtnUpdate" DockPanel.Dock="Right" Style="{StaticResource Primary}" Content="[[Aggiorna ora||Update now]]" VerticalAlignment="Center" Margin="20,0,0,0"/><StackPanel><TextBlock Text="[[Aggiorna Office||Update Office]]" Style="{StaticResource H2}"/><TextBlock Text="[[Scarica e installa subito l'ultima versione del canale attuale.||Downloads and installs the latest version of the current channel right away.]]" Style="{StaticResource Sub}"/></StackPanel></DockPanel></Border>
        <Border Style="{StaticResource Card}"><DockPanel><Button x:Name="BtnPause" DockPanel.Dock="Right" Content="[[Sospendi||Pause]]" VerticalAlignment="Center" Margin="20,0,0,0"/><StackPanel><TextBlock Text="[[Aggiornamenti automatici||Automatic updates]]" Style="{StaticResource H2}"/><TextBlock x:Name="PauseText" Style="{StaticResource Sub}"/></StackPanel></DockPanel></Border>
        <Border Style="{StaticResource Card}"><StackPanel><TextBlock Text="[[Canale||Channel]]" Style="{StaticResource H2}"/><TextBlock Text="[[Decide quanto spesso arrivano le novità. Si può cambiare solo con Microsoft 365.||Decides how often new features arrive. It can only be changed with Microsoft 365.]]" Style="{StaticResource Sub}"/>
          <Grid Margin="0,14,0,0"><Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions><ComboBox x:Name="CmbChannel"/><Button x:Name="BtnChannel" Grid.Column="1" Content="[[Cambia canale||Change channel]]" Margin="12,0,0,0"/></Grid></StackPanel></Border>
        <Border Style="{StaticResource Card}"><StackPanel><TextBlock Text="[[Torna a una versione precisa||Go back to an exact version]]" Style="{StaticResource H2}"/><TextBlock Text="[[Se un aggiornamento ha creato problemi, scrivi la versione a cui tornare. Office ci resta finché non riprendi gli aggiornamenti.||If an update caused problems, type the version to go back to. Office stays there until you resume updates.]]" Style="{StaticResource Sub}"/>
          <Grid Margin="0,14,0,0"><Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="Auto"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions><TextBox x:Name="TxtVersion" MaxLength="20" ToolTip="[[Esempio: 16.0.12345.12345||Example: 16.0.12345.12345]]"/><Button x:Name="BtnHistory" Grid.Column="1" Content="[[Elenco versioni||Version list]]" Margin="12,0,0,0" ToolTip="[[Apre la cronologia degli aggiornamenti sul sito Microsoft.||Opens the update history on the Microsoft website.]]"/><Button x:Name="BtnVersion" Grid.Column="2" Content="[[Vai alla versione||Go to version]]" Margin="12,0,0,0"/></Grid></StackPanel></Border>
      </StackPanel></ScrollViewer>

      <ScrollViewer x:Name="PageModify" VerticalScrollBarVisibility="Auto" Visibility="Collapsed"><StackPanel Margin="32,28,32,16" MaxWidth="980">
        <TextBlock Text="[[App e lingue||Apps and languages]]" Style="{StaticResource H1}"/><TextBlock Text="[[Cambia solo quello che serve, senza reinstallare Office.||Change only what you need, without reinstalling Office.]]" Style="{StaticResource Sub}" Margin="0,4,0,20"/>
        <Border Style="{StaticResource Card}"><StackPanel><TextBlock Text="[[App installate||Installed apps]]" Style="{StaticResource H2}"/><TextBlock Text="[[Spunta le app che vuoi, togli la spunta a quelle da rimuovere.||Tick the apps you want, untick the ones to remove.]]" Style="{StaticResource Sub}"/>
          <WrapPanel x:Name="ModifyApps" Margin="0,12,0,0"/><Button x:Name="BtnApps" Style="{StaticResource Primary}" Content="[[Applica||Apply]]" HorizontalAlignment="Left" Margin="0,16,0,0"/></StackPanel></Border>
        <Border Style="{StaticResource Card}"><StackPanel><TextBlock Text="[[Lingue||Languages]]" Style="{StaticResource H2}"/><TextBlock x:Name="LangText" Style="{StaticResource Sub}"/>
          <Grid Margin="0,14,0,0"><Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="Auto"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions><ComboBox x:Name="CmbModLang"/><Button x:Name="BtnAddLang" Grid.Column="1" Content="[[Aggiungi||Add]]" Margin="12,0,0,0"/><Button x:Name="BtnDelLang" Grid.Column="2" Content="[[Rimuovi||Remove]]" Margin="12,0,0,0"/></Grid></StackPanel></Border>
      </StackPanel></ScrollViewer>

      <ScrollViewer x:Name="PageRepair" VerticalScrollBarVisibility="Auto" Visibility="Collapsed"><StackPanel Margin="32,28,32,16" MaxWidth="980">
        <TextBlock Text="[[Ripara e controlla||Repair and check]]" Style="{StaticResource H1}"/><TextBlock Text="[[Parti dal controllo, poi prova la riparazione rapida. La completa è l'ultima carta.||Start with the check, then try the quick repair. The full one is the last resort.]]" Style="{StaticResource Sub}" Margin="0,4,0,20"/>
        <Border Style="{StaticResource Card}"><StackPanel><DockPanel><Button x:Name="BtnDiag" DockPanel.Dock="Right" Style="{StaticResource Primary}" Content="[[Controlla Office||Check Office]]" VerticalAlignment="Center" Margin="20,0,0,0"/><StackPanel><TextBlock Text="[[Controllo dello stato||Health check]]" Style="{StaticResource H2}"/><TextBlock Text="[[Verifica servizio, file, licenze, rete, spazio e arresti anomali. Non modifica nulla.||Checks service, files, licenses, network, disk space and crashes. Changes nothing.]]" Style="{StaticResource Sub}"/></StackPanel></DockPanel><ItemsControl x:Name="DiagList" Focusable="False" ItemTemplate="{StaticResource LicenseRow}" Margin="0,14,0,0"/></StackPanel></Border>
        <Border Style="{StaticResource Card}"><DockPanel><Button x:Name="BtnQuick" DockPanel.Dock="Right" Content="[[Riparazione rapida||Quick repair]]" VerticalAlignment="Center" Margin="20,0,0,0"/><StackPanel><TextBlock Text="[[Riparazione rapida||Quick repair]]" Style="{StaticResource H2}"/><TextBlock Text="[[Pochi minuti, non serve Internet. Sistema i file danneggiati.||A few minutes, no Internet needed. Fixes damaged files.]]" Style="{StaticResource Sub}"/></StackPanel></DockPanel></Border>
        <Border Style="{StaticResource Card}"><DockPanel><Button x:Name="BtnFull" DockPanel.Dock="Right" Content="[[Riparazione completa||Full repair]]" VerticalAlignment="Center" Margin="20,0,0,0"/><StackPanel><TextBlock Text="[[Riparazione completa||Full repair]]" Style="{StaticResource H2}"/><TextBlock Text="[[Scarica di nuovo Office e lo reinstalla. Può volerci fino a un'ora e potrebbe chiedere di accedere di nuovo.||Downloads Office again and reinstalls it. It can take up to an hour and may ask you to sign in again.]]" Style="{StaticResource Sub}"/></StackPanel></DockPanel></Border>
      </StackPanel></ScrollViewer>

      <ScrollViewer x:Name="PageRemove" VerticalScrollBarVisibility="Auto" Visibility="Collapsed"><StackPanel Margin="32,28,32,16" MaxWidth="980">
        <TextBlock Text="[[Rimuovi||Remove]]" Style="{StaticResource H1}"/><TextBlock Text="[[I documenti restano dove sono. Prima di ogni rimozione viene salvata una copia dell'elenco licenze.||Your documents stay where they are. A copy of the license list is saved before every removal.]]" Style="{StaticResource Sub}" Margin="0,4,0,20"/>
        <Border Style="{StaticResource Card}"><StackPanel><TextBlock Text="[[Un solo prodotto||A single product]]" Style="{StaticResource H2}"/><TextBlock Text="[[Per esempio togli Visio e lascia il resto.||For example, remove Visio and keep the rest.]]" Style="{StaticResource Sub}"/>
          <Grid Margin="0,14,0,0"><Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions><ComboBox x:Name="CmbRemove"/><Button x:Name="BtnRemoveProduct" Grid.Column="1" Content="[[Rimuovi prodotto||Remove product]]" Margin="12,0,0,0"/></Grid></StackPanel></Border>
        <Border Style="{StaticResource Card}"><DockPanel><Button x:Name="BtnUninstall" DockPanel.Dock="Right" Content="[[Disinstalla tutto||Uninstall everything]]" VerticalAlignment="Center" Margin="20,0,0,0"/><StackPanel><TextBlock Text="[[Tutto Office||All of Office]]" Style="{StaticResource H2}"/><TextBlock Text="[[Disinstallazione normale di tutti i prodotti, compresi Visio e Project.||Normal uninstall of every product, including Visio and Project.]]" Style="{StaticResource Sub}"/></StackPanel></DockPanel></Border>
        <Border Style="{StaticResource Card}"><StackPanel><TextBlock Text="[[Pulizia profonda||Deep cleanup]]" Style="{StaticResource H2}"/><TextBlock Text="[[Quando la disinstallazione normale non riesce. Usa lo strumento ufficiale Microsoft e toglie anche residui, attivazioni e vecchie versioni.||For when the normal uninstall fails. Uses the official Microsoft tool and also removes leftovers, activations and old versions.]]" Style="{StaticResource Sub}"/>
          <Grid Margin="0,14,0,0"><Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions><ComboBox x:Name="CmbClean"/><Button x:Name="BtnClean" Grid.Column="1" Content="[[Pulisci a fondo||Clean up]]" Margin="12,0,0,0"/></Grid></StackPanel></Border>
      </StackPanel></ScrollViewer>

      <DockPanel x:Name="PageLog" Margin="32,28,32,20" Visibility="Collapsed">
        <DockPanel DockPanel.Dock="Top" Margin="0,0,0,16"><StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center"><Button x:Name="BtnCopyLog" Content="[[Copia||Copy]]"/><Button x:Name="BtnLogDir" Content="[[Apri cartella||Open folder]]" Margin="10,0,0,0" ToolTip="[[Tutti i registri delle operazioni passate.||All the logs of past operations.]]"/></StackPanel>
          <StackPanel><TextBlock Text="[[Registro||Log]]" Style="{StaticResource H1}"/><TextBlock Text="[[Il dettaglio di ciò che è successo da quando hai aperto il programma.||The details of what has happened since you opened the program.]]" Style="{StaticResource Sub}"/></StackPanel></DockPanel>
        <TextBox x:Name="LogBox" IsReadOnly="True" FontFamily="Consolas" FontSize="12.5" TextWrapping="NoWrap" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Hidden" Background="{DynamicResource Surface}" Height="Auto" Padding="12,10" VerticalContentAlignment="Stretch"/>
      </DockPanel>

      <ScrollViewer x:Name="PageSettings" VerticalScrollBarVisibility="Auto" Visibility="Collapsed"><StackPanel Margin="32,28,32,16" MaxWidth="980">
        <TextBlock Text="[[Impostazioni||Settings]]" Style="{StaticResource H1}" Margin="0,0,0,20"/>
        <Border Style="{StaticResource Card}"><StackPanel><TextBlock Text="[[Tema||Theme]]" Style="{StaticResource H2}" Margin="0,0,0,10"/><WrapPanel>
          <RadioButton x:Name="ThemeSystem" GroupName="Theme" Content="[[Segui Windows||Follow Windows]]"/><RadioButton x:Name="ThemeDark" GroupName="Theme" Content="[[Scuro||Dark]]"/><RadioButton x:Name="ThemeMid" GroupName="Theme" Content="[[Intermedio||Medium]]"/><RadioButton x:Name="ThemeLight" GroupName="Theme" Content="[[Chiaro||Light]]"/></WrapPanel></StackPanel></Border>
        <Border Style="{StaticResource Card}"><StackPanel><TextBlock Text="[[Lingua||Language]]" Style="{StaticResource H2}" Margin="0,0,0,10"/><WrapPanel x:Name="LangChoices">
          <RadioButton x:Name="LangSystem" GroupName="Lang" Content="[[Segui Windows||Follow Windows]]"/><RadioButton x:Name="LangIt" GroupName="Lang" Content="Italiano"/><RadioButton x:Name="LangEn" GroupName="Lang" Content="English"/></WrapPanel>
          <TextBlock Text="[[Vale per la finestra e per il registro. La finestra si riapre subito nella nuova lingua.||Applies to the window and the log. The window reopens right away in the new language.]]" Style="{StaticResource Sub}"/></StackPanel></Border>
        <Border Style="{StaticResource Card}"><StackPanel><TextBlock Text="[[Informazioni||About]]" Style="{StaticResource H2}"/><TextBlock x:Name="AboutText" Style="{StaticResource Sub}" LineHeight="23"/>
          <WrapPanel Margin="0,16,0,0"><Button x:Name="BtnGuide" Content="[[Guida e novità||Guide and news]]" ToolTip="[[Apre la pagina del progetto su GitHub.||Opens the project page on GitHub.]]"/><Button x:Name="BtnGuiLog" Content="[[Registro dell'interfaccia||Interface log]]" Margin="10,0,0,0" ToolTip="[[Serve solo se la finestra ha dato un errore.||Only needed if the window showed an error.]]"/></WrapPanel></StackPanel></Border>
      </StackPanel></ScrollViewer>
    </Grid>

    <Border x:Name="StatusBar" Grid.Column="1" Grid.Row="1" Background="{DynamicResource Surface}" BorderBrush="{DynamicResource Border}" BorderThickness="0,1,0,0">
      <StackPanel><ProgressBar x:Name="Progress" IsIndeterminate="False" Visibility="Collapsed"/>
        <DockPanel Margin="32,13"><Button x:Name="BtnStatusLog" DockPanel.Dock="Right" Content="[[Dettagli||Details]]" Padding="14,6" VerticalAlignment="Center"/><TextBlock x:Name="Elapsed" DockPanel.Dock="Right" Foreground="{DynamicResource Muted}" Margin="16,0" VerticalAlignment="Center"/>
          <TextBlock x:Name="StatusIcon" FontFamily="{StaticResource Icons}" FontSize="18" VerticalAlignment="Center" Margin="0,0,12,0"/>
          <StackPanel VerticalAlignment="Center"><TextBlock x:Name="StatusTitle" FontWeight="SemiBold"/><TextBlock x:Name="StatusDetail" Foreground="{DynamicResource Muted}" FontSize="13" MaxHeight="38" TextTrimming="CharacterEllipsis"/></StackPanel></DockPanel></StackPanel>
    </Border>

    <Grid x:Name="Dialog" Grid.ColumnSpan="2" Grid.RowSpan="2" Background="{DynamicResource Overlay}" Visibility="Collapsed" KeyboardNavigation.TabNavigation="Cycle">
      <Border Style="{StaticResource Card}" Width="540" VerticalAlignment="Center" HorizontalAlignment="Center" Padding="28,26" Margin="0"><StackPanel>
        <TextBlock x:Name="DialogTitle" FontSize="20" FontWeight="SemiBold"/><TextBlock x:Name="DialogText" Margin="0,12,0,0" LineHeight="21"/>
        <CheckBox x:Name="DialogClose" Margin="0,18,0,0" Content="[[Chiudi le app Office aperte (il lavoro non salvato va perso)||Close open Office apps (unsaved work is lost)]]"/>
        <DockPanel Margin="0,26,0,0" LastChildFill="False"><Button x:Name="DialogOk" DockPanel.Dock="Right" Style="{StaticResource Primary}"/><Button x:Name="DialogCancel" DockPanel.Dock="Right" Content="[[Annulla||Cancel]]" Margin="0,0,10,0"/><Button x:Name="DialogTry" DockPanel.Dock="Left" Content="[[Prova senza modificare||Try without changes]]" ToolTip="[[Mostra nel registro cosa verrebbe fatto, senza toccare nulla.||Shows in the log what would be done, without touching anything.]]"/></DockPanel>
      </StackPanel></Border>
    </Grid>
  </Grid>
</Window>
'@

try {
    $Window = [Windows.Markup.XamlReader]::Parse([regex]::Replace($Xaml, '\[\[(.*?)\|\|(.*?)\]\]', $(if ($English) { '$2' } else { '$1' })))
}
catch { Show-FatalError (T "La finestra non si è caricata: $($_.Exception.Message)" "The window did not load: $($_.Exception.Message)") }

# Controlli per nome: $UI.BtnInstall ecc.
$UI = @{}
foreach ($m in [regex]::Matches($Xaml, '(?<=\s)x:Name="([A-Za-z]{2,})"')) {
    $n = $m.Groups[1].Value
    $c = $Window.FindName($n)
    if ($c) { $UI[$n] = $c }
}

# ==========================================================================================
# 4. DATI DEGLI ELENCHI
# ==========================================================================================
$Products = @(
    @('Rileva', (T 'Lo stesso della licenza già presente sul PC' 'Same as the license already on this PC')),
    @('O365BusinessRetail', 'Microsoft 365 Business'),
    @('O365ProPlusRetail', 'Microsoft 365 Enterprise'),
    @('O365HomePremRetail', (T 'Microsoft 365 Personal o Family' 'Microsoft 365 Personal or Family')),
    @('Home2024Retail', 'Office Home 2024'),
    @('HomeBusiness2024Retail', 'Office Home & Business 2024'),
    @('ProPlus2024Volume', 'Office LTSC Professional Plus 2024 (volume)'),
    @('Standard2024Volume', 'Office LTSC Standard 2024 (volume)'),
    @('HomeStudent2021Retail', 'Office Home & Student 2021'),
    @('HomeBusiness2021Retail', 'Office Home & Business 2021'),
    @('ProPlus2021Retail', 'Office Professional Plus 2021'),
    @('ProPlus2021Volume', 'Office LTSC Professional Plus 2021 (volume)'),
    @('Standard2021Volume', 'Office LTSC Standard 2021 (volume)'),
    @('HomeBusiness2019Retail', 'Office Home & Business 2019'),
    @('ProPlus2019Volume', 'Office Professional Plus 2019 (volume)'),
    @('Standard2019Volume', 'Office Standard 2019 (volume)'),
    @('VisioProRetail', (T 'Visio in abbonamento' 'Visio subscription')),
    @('VisioPro2024Volume', 'Visio LTSC Professional 2024 (volume)'),
    @('VisioStd2024Volume', 'Visio LTSC Standard 2024 (volume)'),
    @('ProjectProRetail', (T 'Project in abbonamento' 'Project subscription')),
    @('ProjectPro2024Volume', 'Project Professional 2024 (volume)'),
    @('ProjectStd2024Volume', 'Project Standard 2024 (volume)')
)
$Languages = @(@('it-it', (T 'Italiano' 'Italian')), @('en-us', (T 'Inglese (Stati Uniti)' 'English (United States)')), @('en-gb', (T 'Inglese (Regno Unito)' 'English (United Kingdom)')), @('de-de', (T 'Tedesco' 'German')), @('fr-fr', (T 'Francese' 'French')),
    @('es-es', (T 'Spagnolo' 'Spanish')), @('pt-pt', (T 'Portoghese' 'Portuguese')), @('pt-br', (T 'Portoghese (Brasile)' 'Portuguese (Brazil)')), @('nl-nl', (T 'Olandese' 'Dutch')), @('pl-pl', (T 'Polacco' 'Polish')), @('ro-ro', (T 'Rumeno' 'Romanian')),
    @('sl-si', (T 'Sloveno' 'Slovenian')), @('hr-hr', (T 'Croato' 'Croatian')), @('uk-ua', (T 'Ucraino' 'Ukrainian')), @('ru-ru', (T 'Russo' 'Russian')), @('ar-sa', (T 'Arabo' 'Arabic')), @('zh-cn', (T 'Cinese (semplificato)' 'Chinese (Simplified)')), @('ja-jp', (T 'Giapponese' 'Japanese')))
$Channels = @(@('Current', (T 'Corrente: novità appena pronte' 'Current: new features as soon as they are ready')), @('MonthlyEnterprise', (T 'Mensile Enterprise: una volta al mese, a data fissa' 'Monthly Enterprise: once a month, on a set date')), @('SemiAnnual', (T 'Semestrale Enterprise: novità due volte l''anno' 'Semi-Annual Enterprise: new features twice a year')),
    @('CurrentPreview', (T 'Corrente (anteprima)' 'Current (preview)')), @('BetaChannel', (T 'Beta: solo per prove' 'Beta: for testing only')))
$Apps = @(@('Word', 'Word'), @('Excel', 'Excel'), @('PowerPoint', 'PowerPoint'), @('Outlook', 'Outlook'), @('OneNote', 'OneNote'), @('Access', 'Access'), @('Publisher', 'Publisher'),
    @('Teams', 'Teams'), @('OutlookForWindows', (T 'Nuovo Outlook' 'New Outlook')), @('OneDrive', 'OneDrive'), @('Lync', 'Skype for Business'))
$CleanChoices = @(@('Tutte', (T 'Tutte le versioni' 'All versions')), @('M365', 'Microsoft 365'), @('2024', 'Office 2024'), @('2021', 'Office 2021'), @('2019', 'Office 2019'), @('2016', 'Office 2016'), @('2013', 'Office 2013'), @('2010', 'Office 2010'), @('2007', 'Office 2007'))

# Tutte le variabili lette dal motore: vengono azzerate prima di ogni avvio, così non restano valori estranei
$EngineVariables = @('azione', 'ultimeCinqueCifre', 'prodottoOffice', 'canaleAggiornamento', 'lingua', 'architettura', 'appEscluse', 'chiaveProdotto', 'chiudiAppOffice',
    'rimuoviMsi', 'campoPersonalizzato', 'urlOdt', 'simulazione', 'tipoRiparazione', 'versioneOffice', 'linguaModifica', 'versionePulizia', 'cartellaOffline', 'linguaMessaggi')

$ExitMessages = @{
    1 = (T 'Errore imprevisto. Apri i dettagli per vedere cosa è successo.' 'Unexpected error. Open the details to see what happened.')
    2 = (T 'Servono i privilegi di amministratore.' 'Administrator privileges are needed.')
    3 = (T 'Manca un dato o un valore non è valido.' 'Something is missing or a value is not valid.')
    4 = (T 'Lo strumento di installazione Microsoft non è scaricabile. Controlla Internet, proxy o antivirus.' 'The Microsoft installation tool cannot be downloaded. Check Internet, proxy or antivirus.')
    5 = (T 'L''installazione Microsoft ha restituito un errore. I dettagli sono nel registro.' 'The Microsoft installer returned an error. The details are in the log.')
    6 = (T 'L''operazione è finita ma la verifica non torna. Controlla i dettagli.' 'The operation finished but the check does not add up. See the details.')
    7 = (T 'È già in corso un''altra operazione di Office Manager, magari da NinjaOne.' 'Another Office Manager operation is already running, maybe from NinjaOne.')
    8 = (T 'Ci sono app Office aperte. Chiudile e riprova.' 'Some Office apps are open. Close them and try again.')
    9 = (T 'Non c''è abbastanza spazio libero sul disco.' 'There is not enough free disk space.')
    10 = (T 'Quello che hai scelto non è presente su questo PC.' 'What you chose is not on this PC.')
    11 = (T 'La chiave non è stata rimossa.' 'The key was not removed.')
    12 = (T 'Mi sono fermata per proteggere le licenze o i prodotti presenti.' 'I stopped to protect the licenses or products on this PC.')
    13 = (T 'Il PC è a batteria. Collega l''alimentatore e riprova.' 'The PC is running on battery. Plug it in and try again.')
    14 = (T 'Office si sta già aggiornando. Riprova tra qualche minuto.' 'Office is already updating. Try again in a few minutes.')
    15 = (T 'Su questo PC non c''è un Office da gestire.' 'There is no Office to manage on this PC.')
    16 = (T 'Lo strumento Microsoft non è riuscito a togliere il vecchio Office (MSI). Prova da App installate di Windows.' 'The Microsoft tool could not remove the old Office (MSI). Try from Installed apps in Windows.')
    17 = (T 'Avviata, ma non ancora conclusa. Ricontrolla tra poco dalla Panoramica.' 'Started, but not finished yet. Check again soon from Overview.')
    18 = (T 'Microsoft non ha accettato o attivato la chiave.' 'Microsoft did not accept or activate the key.')
}

# ==========================================================================================
# 5. FUNZIONI DELL'INTERFACCIA
# ==========================================================================================
$script:Runner = $null
$script:RunStart = $null
$script:RunTitle = ''
$script:RunSim = $false
$script:LastDetail = ''
$script:State = $null
$script:Pending = $null
$script:FormattingKey = $false
$script:AfterRunRefresh = $false

function Add-Choice {
    param($Combo, [object[]]$Items, [string]$Selected)
    $Combo.Items.Clear()
    foreach ($i in $Items) {
        $item = New-Object System.Windows.Controls.ComboBoxItem
        $item.Tag = $i[0]; $item.Content = $i[1]
        $null = $Combo.Items.Add($item)
        if ($i[0] -eq $Selected) { $Combo.SelectedItem = $item }
    }
    if ($null -eq $Combo.SelectedItem -and $Combo.Items.Count -gt 0) { $Combo.SelectedIndex = 0 }
}

function Get-Choice {
    param($Combo)
    if ($null -eq $Combo.SelectedItem) { return '' }
    return [string]$Combo.SelectedItem.Tag
}

function Add-AppCheckBox {
    param($Panel, [string[]]$Unchecked)
    $Panel.Children.Clear()
    foreach ($a in $Apps) {
        $cb = New-Object System.Windows.Controls.CheckBox
        $cb.Tag = $a[0]; $cb.Content = $a[1]; $cb.Width = 176; $cb.Margin = '0,6,0,6'
        $cb.IsChecked = ($Unchecked -notcontains $a[0])
        $null = $Panel.Children.Add($cb)
    }
}

function Get-ExcludedApp {
    param($Panel)
    $off = @($Panel.Children | Where-Object { -not $_.IsChecked } | ForEach-Object { [string]$_.Tag })
    if ($off -contains 'OneDrive') { $off += 'Groove' }   # per ODT il vecchio client OneDrive si chiama Groove
    if ($off.Count -eq 0) { return 'Nessuna' }
    return ($off -join ',')
}

function Set-Theme {
    param([string]$Choice)
    $name = if ($Choice -eq 'Sistema') { Get-WindowsTheme } else { $Choice }
    $Window.Resources.MergedDictionaries.Clear()
    $Window.Resources.MergedDictionaries.Add((New-ThemeDictionary $name))
    $script:ThemeChoice = $Choice
    $handle = (New-Object System.Windows.Interop.WindowInteropHelper($Window)).Handle
    if ($handle -ne [IntPtr]::Zero) { [OmNative]::SetDarkTitleBar($handle, ($name -ne 'Chiaro')) }
}

function Save-GuiConfig {
    try {
        if (-not (Test-Path -LiteralPath $ConfigDir)) { $null = New-Item -ItemType Directory -Path $ConfigDir -Force }
        $tmp = "$ConfigFile.tmp"
        @{ Tema = $script:ThemeChoice; Lingua = $script:LanguageChoice } | ConvertTo-Json | Set-Content -LiteralPath $tmp -Encoding UTF8
        Move-Item -LiteralPath $tmp -Destination $ConfigFile -Force
    }
    catch { Write-GuiLog (T "Impostazioni non salvate: $($_.Exception.Message)" "Settings not saved: $($_.Exception.Message)") }
}

function Get-GuiTheme {
    try {
        $c = Get-Content -LiteralPath $ConfigFile -Raw -Encoding UTF8 -ErrorAction Stop | ConvertFrom-Json
        if ($c.Tema -in @('Sistema', 'Scuro', 'Intermedio', 'Chiaro')) { return [string]$c.Tema }
    }
    catch { $null = $_ }
    return 'Sistema'
}

function Show-Page {
    param([string]$Name)
    foreach ($p in $PageNames) { $UI["Page$p"].Visibility = $(if ($p -eq $Name) { 'Visible' } else { 'Collapsed' }) }
    if (-not $TestMode -and [System.Windows.SystemParameters]::ClientAreaAnimation) {
        $fade = New-Object System.Windows.Media.Animation.DoubleAnimation(0, 1, (New-Object System.Windows.Duration([TimeSpan]::FromMilliseconds(180))))
        $UI["Page$Name"].BeginAnimation([System.Windows.UIElement]::OpacityProperty, $fade)
    }
}

function Set-Status {
    param([ValidateSet('Info', 'Ok', 'Warn', 'Err')][string]$Kind, [string]$Title, [string]$Detail)
    $icon = @{ Info = [char]0xE946; Ok = [char]0xE73E; Warn = [char]0xE7BA; Err = [char]0xE783 }[$Kind]
    $color = @{ Info = 'AccentText'; Ok = 'Ok'; Warn = 'Warn'; Err = 'Err' }[$Kind]
    $UI.StatusIcon.Text = [string]$icon
    $UI.StatusIcon.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $color)
    $UI.StatusTitle.Text = $Title
    $UI.StatusDetail.Text = $Detail
    $UI.StatusDetail.Visibility = $(if ($Detail) { 'Visible' } else { 'Collapsed' })
}

function Get-Prop {
    # Lettura sicura con StrictMode: $null se la proprietà non esiste
    param($Object, [string]$Name)
    if ($null -eq $Object) { return $null }
    $p = $Object.PSObject.Properties[$Name]
    if ($p) { return $p.Value }
    return $null
}

function Get-ProductLabel {
    param([string]$Id)
    foreach ($p in $Products) { if ($p[0] -ieq $Id) { return $p[1] } }
    return $Id
}

function New-Row {
    param([string]$Title, [string]$Sub, [string]$Status, [string]$Level)
    $icon = switch ($Level) { 'OK' { [char]0xE73E } 'ERRORE' { [char]0xE783 } default { [char]0xE7BA } }
    return [pscustomobject]@{ Titolo = $Title; Sotto = $Sub; Stato = $Status; Livello = $Level; Icona = [string]$icon }
}

function Update-View {
    # Riporta nella finestra lo stato letto dal motore
    $s = $script:State
    $office = Get-Prop $s 'Office'
    $prods = @(Get-Prop $office 'Prodotti' | Where-Object { $_ })
    $hasOffice = ($prods.Count -gt 0)
    $isM365 = @($prods | Where-Object { $_ -match '^O365' }).Count -gt 0
    $langs = @(Get-Prop $s 'Lingue' | Where-Object { $_ } | ForEach-Object { $_.Lingua } | Select-Object -Unique)
    $msi = @(Get-Prop $s 'Msi' | Where-Object { $_ })

    $when = Get-Prop $s 'Data'
    $UI.HomeWhen.Text = $(if ($when) { (T "Dati letti il $(([datetime]$when).ToString('dd/MM/yyyy')) alle $(([datetime]$when).ToString('HH:mm'))" "Data read on $(([datetime]$when).ToString('d MMM yyyy', [Globalization.CultureInfo]::InvariantCulture)) at $(([datetime]$when).ToString('HH:mm'))") } else { (T 'Lettura dei dati in corso.' 'Reading data.') })
    if ($hasOffice) {
        $UI.OfficeName.Text = (@($prods | ForEach-Object { Get-ProductLabel $_ }) -join ' + ')
        $UI.OfficeSub.Text = "$(if ((Get-Prop $office 'Piattaforma') -eq 'x86') { T '32 bit' '32-bit' } else { T '64 bit' '64-bit' }), $($prods -join ', ')"
    }
    elseif ($msi.Count -gt 0) { $UI.OfficeName.Text = (T 'Office di vecchio tipo (MSI)' 'Older type of Office (MSI)'); $UI.OfficeSub.Text = (@($msi | ForEach-Object { $_.Nome }) -join ', ') }
    elseif ($s) { $UI.OfficeName.Text = (T 'Nessun Office installato' 'No Office installed'); $UI.OfficeSub.Text = (T 'Apri "Installa e sostituisci" per installare il prodotto della tua licenza.' 'Open "Install and replace" to install the product you have a license for.') }
    else { $UI.OfficeName.Text = (T 'Sto controllando il PC' 'Checking this PC'); $UI.OfficeSub.Text = (T 'Bastano pochi secondi.' 'It only takes a few seconds.') }

    $dash = [string][char]0x2013
    $locked = [string](Get-Prop $office 'VersioneBloccata')
    $active = [bool](Get-Prop $office 'AggiornamentiAttivi')
    $channel = [string](Get-Prop $office 'Canale')
    $UI.InfoVersion.Text = $(if ($hasOffice) { [string](Get-Prop $office 'Versione') } else { $dash })
    $UI.InfoChannel.Text = $(if ($channel) { $channel } else { $dash })
    $UI.InfoLang.Text = $(if ($langs.Count) { $langs -join ', ' } else { $dash })
    $UI.InfoUpdates.Text = $(if (-not $hasOffice) { $dash } elseif (-not $active) { (T 'Sospesi' 'Paused') } elseif ($locked) { (T "Fermi alla $locked" "Pinned to $locked") } else { (T 'Attivi' 'On') })

    # Licenze
    $rows = @()
    $keys = @()
    foreach ($l in @(Get-Prop $s 'Licenze' | Where-Object { $_ })) {
        $id = [string](Get-Prop $l 'ProdottoId')
        $title = if ($id) { Get-ProductLabel $id } else { ([string]$l.Nome -split ',')[0] }
        $ok = ($l.Stato -eq 'Attivato')
        $rows += New-Row $title (T "$($l.Tipo), chiave che finisce con $($l.Ultime5)" "$(Get-Shown $l.Tipo), key ending in $($l.Ultime5)") (Get-Shown $l.Stato) $(if ($ok) { 'OK' } else { 'ATTENZIONE' })
        $keys += , @([string]$l.Ultime5, "$title  (...$($l.Ultime5))")
    }
    foreach ($v in @(Get-Prop $s 'LicenzeM365' | Where-Object { $_ })) {
        $st = [string](Get-Prop $v 'LicenseState')
        $rows += New-Row (Get-ProductLabel ([string](Get-Prop $v 'Product'))) "Account $(Get-Prop $v 'Email')" $(if ($st -eq 'Licensed') { Get-Shown 'Attivato' } else { $st }) $(if ($st -eq 'Licensed') { 'OK' } else { 'ATTENZIONE' })
    }
    $UI.HomeLicenses.ItemsSource = [object[]]$rows
    $UI.LicenseList.ItemsSource = [object[]]$rows
    $none = if ($rows.Count) { '' } elseif ($s) { (T 'Nessuna licenza trovata. Le licenze Microsoft 365 compaiono dopo che l''utente ha fatto accesso in un''app Office.' 'No license found. Microsoft 365 licenses show up after the user signs in to an Office app.') } else { (T 'Lettura in corso.' 'Reading.') }
    foreach ($t in @($UI.HomeNoLicense, $UI.LicenseNone)) { $t.Text = $none; $t.Visibility = $(if ($none) { 'Visible' } else { 'Collapsed' }) }
    if ($keys.Count -gt 1) { $keys += , @('TUTTE', (T 'Tutte le chiavi Office' 'All Office keys')) }
    Add-Choice $UI.CmbKeys $keys ''

    # PC
    $hw = Get-Prop $s 'Hardware'
    if ($hw) {
        $UI.PcInfo.Text = @((T "Nome: $($hw.Hostname)" "Name: $($hw.Hostname)"), (T "Utente: $($hw.UtenteConnesso)" "User: $($hw.UtenteConnesso)"), (T "Modello: $($hw.Produttore) $($hw.Modello)" "Model: $($hw.Produttore) $($hw.Modello)"), (T "Seriale: $($hw.SerialeBIOS)" "Serial: $($hw.SerialeBIOS)"), (T "Sistema: $($hw.SistemaOperativo)" "System: $($hw.SistemaOperativo)"), (T "Rete: $($hw.IndirizzoIP)  $($hw.IndirizzoMAC)" "Network: $($hw.IndirizzoIP)  $($hw.IndirizzoMAC)")) -join "`n"
    }

    # Aggiornamenti
    $UI.UpdateSub.Text = $(if ($hasOffice) { (T "Versione $(Get-Prop $office 'Versione'), canale $(if ($channel) { $channel } else { 'non riconosciuto' })." "Version $(Get-Prop $office 'Versione'), channel $(if ($channel) { $channel } else { 'not recognized' }).") } else { (T 'Nessun Office da aggiornare su questo PC.' 'No Office to update on this PC.') })
    $paused = ($hasOffice -and (-not $active -or $locked))
    $UI.BtnPause.Content = $(if ($paused) { (T 'Riprendi' 'Resume') } else { (T 'Sospendi' 'Pause') })
    $UI.BtnPause.Tag = $(if ($paused) { 'RiprendiAggiornamenti' } else { 'SospendiAggiornamenti' })
    $UI.PauseText.Text = $(if (-not $paused) { (T 'Attivi. Sospendili solo per il tempo che serve: portano le correzioni di sicurezza.' 'On. Pause them only for as long as you need: they bring security fixes.') } elseif (-not $active) { (T 'Sospesi. Office non riceve correzioni di sicurezza finché non li riprendi.' 'Paused. Office gets no security fixes until you resume them.') } else { (T "Office è fermo alla versione $locked finché non li riprendi." "Office stays on version $locked until you resume them.") })
    Add-Choice $UI.CmbChannel $Channels $channel

    # App e lingue
    $suite = $prods | Where-Object { $_ -notmatch '^(Visio|Project|LanguagePack|ProofingTools|AccessRuntime)' } | Select-Object -First 1
    $off = @(Get-Prop $office 'AppEscluse' | Where-Object { $_ -and $_.Prodotto -eq $suite } | ForEach-Object { [string]$_.App })
    if ($off -contains 'Groove') { $off += 'OneDrive' }
    Add-AppCheckBox $UI.ModifyApps $off
    $UI.LangText.Text = $(if ($langs.Count) { (T "Installate: $($langs -join ', ')." "Installed: $($langs -join ', ').") } else { (T 'Nessuna lingua di Office installata.' 'No Office language installed.') })

    # Rimozione
    $removable = @($prods | Where-Object { $_ -notmatch '^(LanguagePack|ProofingTools)$' })
    Add-Choice $UI.CmbRemove @($removable | ForEach-Object { , @($_, (Get-ProductLabel $_)) }) ''

    # Diagnosi
    $diag = @()
    foreach ($d in @(Get-Prop $s 'Diagnosi' | Where-Object { $_ })) {
        $diag += New-Row $d.Controllo $d.Dettaglio $(switch ($d.Esito) { 'OK' { (T 'A posto' 'Good') } 'ERRORE' { (T 'Problema' 'Problem') } default { (T 'Attenzione' 'Warning') } }) $d.Esito
    }
    $UI.DiagList.ItemsSource = [object[]]$diag

    # Pulsanti utilizzabili solo quando hanno senso
    $free = ($null -eq $script:Runner)
    foreach ($b in $ActionButtons) { $UI[$b].IsEnabled = $free }
    $UI.LangChoices.IsEnabled = $free
    $UI.LangChoices.Opacity = $(if ($free) { 1 } else { 0.45 })
    foreach ($b in @('BtnUpdate', 'BtnPause', 'BtnVersion', 'BtnApps', 'BtnAddLang', 'BtnDelLang', 'BtnQuick', 'BtnFull', 'BtnUninstall')) { $UI[$b].IsEnabled = ($free -and $hasOffice) }
    $UI.BtnReset.IsEnabled = ($free -and $isM365)
    $UI.BtnChannel.IsEnabled = ($free -and $isM365)
    $UI.BtnActivate.IsEnabled = ($free -and ($hasOffice -or $msi.Count -gt 0))
    $UI.BtnRemoveKey.IsEnabled = ($free -and $keys.Count -gt 0)
    $UI.BtnRemoveProduct.IsEnabled = ($free -and $removable.Count -gt 1)
}

function Read-EngineState {
    try { $script:State = Get-Content -LiteralPath $StateFile -Raw -Encoding UTF8 -ErrorAction Stop | ConvertFrom-Json }
    catch { Write-GuiLog (T "Stato non leggibile: $($_.Exception.Message)" "State not readable: $($_.Exception.Message)") }
}

function Start-Engine {
    param([hashtable]$Settings, [string]$Title, [bool]$Simulate = $false)
    if ($null -ne $script:Runner) { return }
    $vars = @{}
    foreach ($k in $Settings.Keys) { $vars[$k] = [string]$Settings[$k] }
    if ($Simulate) { $vars['simulazione'] = 'true' }
    $vars['linguaMessaggi'] = T 'Italiano' 'English'
    $script:RunTitle = $Title
    $script:RunSim = $Simulate
    $script:RunStart = Get-Date
    $script:LastDetail = ''
    $encoding = [Text.Encoding]::GetEncoding([Globalization.CultureInfo]::CurrentCulture.TextInfo.OEMCodePage)
    # I valori (anche la chiave) passano come variabili del solo processo figlio: non compaiono nella riga di comando
    $runner = New-Object OmRunner
    $runner.Start($PowerShell51, "-NoProfile -NonInteractive -ExecutionPolicy Bypass -File `"$EnginePath`"", $vars, [string[]]$EngineVariables, $encoding)
    $script:Runner = $runner
    Write-GuiLog (T "Avvio: $($Settings['azione'])$(if ($Simulate) { ' (simulazione)' })" "Start: $($Settings['azione'])$(if ($Simulate) { ' (dry run)' })")
    $UI.Progress.Visibility = 'Visible'
    $UI.Progress.IsIndeterminate = $true
    foreach ($b in $ActionButtons) { $UI[$b].IsEnabled = $false }
    $UI.LangChoices.IsEnabled = $false
    $UI.LangChoices.Opacity = 0.45
    Set-Status 'Info' (T "$Title$(if ($Simulate) { ' (prova)' })" "$Title$(if ($Simulate) { ' (test)' })") (T 'Avvio in corso.' 'Starting.')
    $Timer.Start()
}

function Complete-Engine {
    $code = $script:Runner.ExitCode
    $script:Runner = $null
    $Timer.Stop()
    $UI.Progress.IsIndeterminate = $false
    $UI.Progress.Visibility = 'Collapsed'
    Write-GuiLog (T "Fine: codice $code" "End: code $code")
    $quiet = $script:AfterRunRefresh
    if (-not $quiet) {
        if ($code -eq 0 -and $script:RunSim) { Set-Status 'Ok' (T "$($script:RunTitle): prova conclusa" "$($script:RunTitle): test finished") (T 'Nulla è stato modificato. In Dettagli vedi cosa verrebbe fatto.' 'Nothing was changed. Details shows what would be done.') }
        elseif ($code -eq 0) { Set-Status 'Ok' (T "$($script:RunTitle): fatto" "$($script:RunTitle): done") $script:LastDetail }
        elseif ($code -eq 3010) { Set-Status 'Warn' (T "$($script:RunTitle): serve un riavvio" "$($script:RunTitle): restart needed") (T 'Riavvia il PC quando puoi per completare. Non lo faccio io.' 'Restart the PC when you can to finish. I won''t do it for you.') }
        else {
            $msg = if ($ExitMessages.ContainsKey($code)) { $ExitMessages[$code] } else { (T "Codice $code." "Code $code.") }
            Set-Status $(if ($code -in @(8, 13, 14, 17)) { 'Warn' } else { 'Err' }) (T "$($script:RunTitle): non completata" "$($script:RunTitle): not completed") $msg
        }
    }
    Read-EngineState
    Update-View
    if ($quiet) { $script:AfterRunRefresh = $false; $UI.Elapsed.Text = '' }
    elseif (-not $script:RunSim -and $script:NeedsRefresh) {
        # Dopo una modifica si rilegge lo stato, lasciando a video l'esito dell'operazione
        $script:NeedsRefresh = $false
        $script:AfterRunRefresh = $true
        $title = $UI.StatusTitle.Text; $detail = $UI.StatusDetail.Text; $icon = $UI.StatusIcon.Text
        $color = $UI.StatusIcon.ReadLocalValue([System.Windows.Controls.TextBlock]::ForegroundProperty)
        Start-Engine -Settings @{ azione = 'Audit' } -Title (T 'Lettura dati' 'Reading data')
        $UI.StatusTitle.Text = $title; $UI.StatusDetail.Text = $detail; $UI.StatusIcon.Text = $icon
        $UI.StatusIcon.SetValue([System.Windows.Controls.TextBlock]::ForegroundProperty, $color)
        $UI.StatusDetail.Visibility = $(if ($detail) { 'Visible' } else { 'Collapsed' })
    }
}

function Receive-EngineOutput {
    if ($null -eq $script:Runner) { return }
    $done = $script:Runner.Finished
    $buffer = New-Object Text.StringBuilder
    $line = ''
    while ($script:Runner.Lines.TryDequeue([ref]$line)) {
        $null = $buffer.AppendLine($line)
        if ($line -match '^\[[^\]]+\] \[(\w+)\s*\] (.+)$' -and $Matches[2] -notmatch '^(\s|===|---|Log:|Host:|Impostazioni:|Settings:)' -and $Matches[2] -notmatch 'Operazione completata|Operation completed') {
            $script:LastDetail = $Matches[2].Trim()
            if (-not $script:AfterRunRefresh) { $UI.StatusDetail.Text = $script:LastDetail; $UI.StatusDetail.Visibility = 'Visible' }
        }
    }
    if ($buffer.Length -gt 0) { $UI.LogBox.AppendText($buffer.ToString()); $UI.LogBox.ScrollToEnd() }
    if (-not $script:AfterRunRefresh) {
        $t = (Get-Date) - $script:RunStart
        $UI.Elapsed.Text = '{0}:{1:00}' -f [int][math]::Floor($t.TotalMinutes), $t.Seconds
    }
    if ($done) { Complete-Engine }
}

function Request-Action {
    # Conferma prima di ogni modifica, con possibilità di provare senza toccare nulla
    param([hashtable]$Settings, [string]$Title, [string]$Text, [string]$Button, [bool]$CanClose = $true)
    $script:Pending = @{ Settings = $Settings; Title = $Title; Return = [System.Windows.Input.Keyboard]::FocusedElement }
    $UI.DialogTitle.Text = $Title
    $UI.DialogText.Text = $Text
    $UI.DialogOk.Content = $Button
    $UI.DialogClose.IsChecked = $false
    $UI.DialogClose.Visibility = $(if ($CanClose) { 'Visible' } else { 'Collapsed' })
    $UI.Dialog.Visibility = 'Visible'
    $null = $UI.DialogCancel.Focus()
}

function Close-Dialog {
    param([ValidateSet('Annulla', 'Prova', 'Procedi')][string]$Answer)
    $p = $script:Pending
    $script:Pending = $null
    $UI.Dialog.Visibility = 'Collapsed'
    if ($null -eq $p) { return }
    if ($p.Return) { $null = $p.Return.Focus() }
    if ($Answer -eq 'Annulla') { return }
    if ($UI.DialogClose.IsChecked) { $p.Settings['chiudiAppOffice'] = 'true' }
    $script:NeedsRefresh = ($Answer -eq 'Procedi')
    Start-Engine -Settings $p.Settings -Title $p.Title -Simulate ($Answer -eq 'Prova')
}

function Format-KeyBox {
    # Inserisce i trattini mentre si scrive o si incolla la chiave
    param($Box)
    if ($script:FormattingKey) { return }
    $script:FormattingKey = $true
    try {
        $before = ($Box.Text.Substring(0, $Box.CaretIndex) -replace '[^A-Za-z0-9]', '').Length
        $raw = $Box.Text -replace '[^A-Za-z0-9]', ''
        if ($raw.Length -gt 25) { $raw = $raw.Substring(0, 25) }
        $new = ($raw -replace '(.{5})(?=.)', '$1-').ToUpperInvariant()
        if ($new -cne $Box.Text) {
            $Box.Text = $new
            $pos = $before + [math]::Floor([math]::Max(0, $before - 1) / 5)
            $Box.CaretIndex = [math]::Min($new.Length, $pos)
        }
    }
    finally { $script:FormattingKey = $false }
}

function Test-KeyText {
    param([string]$Text)
    if ($Text -match '^([A-Z0-9]{5}-){4}[A-Z0-9]{5}$') { return $true }
    Set-Status 'Warn' (T 'Chiave incompleta' 'Incomplete key') (T 'Servono 25 caratteri, nel formato XXXXX-XXXXX-XXXXX-XXXXX-XXXXX.' '25 characters are needed, in the format XXXXX-XXXXX-XXXXX-XXXXX-XXXXX.')
    return $false
}

function Open-Link { param([string]$Target) try { Start-Process $Target } catch { Set-Status 'Warn' (T 'Non riesco ad aprire il collegamento' 'I can''t open the link') $Target } }

function Set-Language {
    # Tutti i testi nascono nella lingua scelta: per cambiarla la finestra si riapre
    param([string]$Choice)
    if ($Choice -eq $script:LanguageChoice) { return }
    $script:LanguageChoice = $Choice
    Save-GuiConfig
    if ((Test-EnglishChoice $Choice) -ne $English) {
        # La posizione si legge ora: dopo la chiusura non è più disponibile
        $b = $Window.RestoreBounds
        $script:Reopen = (@($b.Left, $b.Top, $b.Width, $b.Height | ForEach-Object { [int]$_ }) + $Window.WindowState) -join ';'
        $Window.Close()
    }
}

function Update-InstallMode {
    $m = [bool]$UI.ModeMigrate.IsChecked
    $o = [bool]$UI.ModeOffline.IsChecked
    $UI.BtnInstall.Content = $(if ($o) { (T 'Scarica il pacchetto' 'Download the package') } elseif ($m) { (T 'Sostituisci Office' 'Replace Office') } else { (T 'Installa Office' 'Install Office') })
    $UI.InstallOnly.Visibility = $(if ($o) { 'Collapsed' } else { 'Visible' })
    $UI.LblFolder.Text = $(if ($o) { (T 'Cartella in cui salvare il pacchetto' 'Folder to save the package in') } else { (T 'Cartella del pacchetto offline (facoltativa)' 'Offline package folder (optional)') })
    $UI.ChkOldKeys.Visibility = $(if ($m) { 'Visible' } else { 'Collapsed' })
}

# ==========================================================================================
# 6. PREPARAZIONE E COLLEGAMENTI
# ==========================================================================================
$PageNames = @('Home', 'Install', 'License', 'Update', 'Modify', 'Repair', 'Remove', 'Log', 'Settings')
$ActionButtons = @('BtnRefresh', 'BtnInstall', 'BtnActivate', 'BtnRemoveKey', 'BtnReset', 'BtnUpdate', 'BtnPause', 'BtnChannel', 'BtnVersion', 'BtnApps', 'BtnAddLang', 'BtnDelLang',
    'BtnDiag', 'BtnQuick', 'BtnFull', 'BtnRemoveProduct', 'BtnUninstall', 'BtnClean')
$script:NeedsRefresh = $false
$script:ThemeChoice = 'Sistema'
$script:Reopen = ''

$engineVersion = if ((Get-Content -LiteralPath $EnginePath -Raw) -match "\`$ScriptVersion = '([\d.]+)'") { $Matches[1] } else { '?' }
$UI.VersionText.Text = (T "Versione $engineVersion" "Version $engineVersion")
$UI.AboutText.Text = (T "Interfaccia $GuiVersion del $GuiDate, motore $engineVersion.`nUsa solo strumenti ufficiali Microsoft. Non contiene attivatori: serve sempre una licenza regolare.`nI registri sono in $EngineLogDir." "Interface $GuiVersion of $GuiDate, engine $engineVersion.`nUses official Microsoft tools only. Contains no activators: you always need a genuine license.`nLogs are in $EngineLogDir.")
if (Test-Path -LiteralPath $IconPath) {
    $decoder = New-Object System.Windows.Media.Imaging.IconBitmapDecoder((New-Object Uri($IconPath)), 'None', 'OnLoad')
    $Window.Icon = [System.Windows.Media.Imaging.BitmapFrame]::Create((New-Object Uri($IconPath)))
    $UI.Logo.Source = $decoder.Frames | Sort-Object PixelWidth -Descending | Select-Object -First 1
}

Add-Choice $UI.CmbProduct $Products 'Rileva'
Add-Choice $UI.CmbLang $Languages (T 'it-it' 'en-us')
Add-Choice $UI.CmbModLang $Languages 'en-us'
Add-Choice $UI.CmbArch @(@('Rileva', (T 'Automatica' 'Automatic')), @('64', (T '64 bit' '64-bit')), @('32', (T '32 bit' '32-bit'))) 'Rileva'
Add-Choice $UI.CmbInstallChannel (@(, @('', (T 'Automatico' 'Automatic'))) + $Channels) ''
Add-Choice $UI.CmbClean $CleanChoices 'Tutte'
Add-AppCheckBox $UI.InstallApps @('OneDrive', 'Lync')

$Timer = New-Object System.Windows.Threading.DispatcherTimer
$Timer.Interval = [TimeSpan]::FromMilliseconds(250)
$Timer.Add_Tick({ Receive-EngineOutput })

$UI.NavHome.Add_Checked({ Show-Page 'Home' })
$UI.NavInstall.Add_Checked({ Show-Page 'Install' })
$UI.NavLicense.Add_Checked({ Show-Page 'License' })
$UI.NavUpdate.Add_Checked({ Show-Page 'Update' })
$UI.NavModify.Add_Checked({ Show-Page 'Modify' })
$UI.NavRepair.Add_Checked({ Show-Page 'Repair' })
$UI.NavRemove.Add_Checked({ Show-Page 'Remove' })
$UI.NavLog.Add_Checked({ Show-Page 'Log' })
$UI.NavSettings.Add_Checked({ Show-Page 'Settings' })
$UI.BtnStatusLog.Add_Click({ $UI.NavLog.IsChecked = $true })

$UI.BtnRefresh.Add_Click({ Start-Engine -Settings @{ azione = 'Audit' } -Title (T 'Lettura dati' 'Reading data') })
$UI.BtnCopy.Add_Click({
        $text = @($UI.OfficeName.Text, (T "Versione $($UI.InfoVersion.Text), canale $($UI.InfoChannel.Text), lingue $($UI.InfoLang.Text)" "Version $($UI.InfoVersion.Text), channel $($UI.InfoChannel.Text), languages $($UI.InfoLang.Text)"))
        foreach ($r in @($UI.HomeLicenses.ItemsSource)) { if ($r) { $text += (T "Licenza: $($r.Titolo), $($r.Sotto), $($r.Stato)" "License: $($r.Titolo), $($r.Sotto), $($r.Stato)") } }
        $text += $UI.PcInfo.Text -split "`n"
        try { [System.Windows.Clipboard]::SetText($text -join "`r`n"); Set-Status 'Ok' (T 'Riepilogo copiato' 'Summary copied') (T 'Incollalo dove ti serve.' 'Paste it wherever you need it.') }
        catch { Set-Status 'Warn' (T 'Appunti occupati' 'Clipboard busy') (T 'Un altro programma li sta usando. Riprova.' 'Another program is using it. Try again.') }
    })

$UI.ModeInstall.Add_Checked({ Update-InstallMode })
$UI.ModeMigrate.Add_Checked({ Update-InstallMode })
$UI.ModeOffline.Add_Checked({ Update-InstallMode })
$UI.BtnFolder.Add_Click({
        Add-Type -AssemblyName System.Windows.Forms
        $browser = New-Object System.Windows.Forms.FolderBrowserDialog
        $browser.Description = (T 'Scegli la cartella del pacchetto offline' 'Choose the offline package folder')
        $browser.SelectedPath = $UI.TxtFolder.Text
        try { if ($browser.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $UI.TxtFolder.Text = $browser.SelectedPath } }
        finally { $browser.Dispose() }
    })
$UI.TxtInstallKey.Add_TextChanged({ Format-KeyBox $UI.TxtInstallKey })
$UI.TxtKey.Add_TextChanged({ Format-KeyBox $UI.TxtKey })
$UI.BtnInstall.Add_Click({
        $folder = $UI.TxtFolder.Text.Trim()
        if ($folder -and $folder -notmatch '^([A-Za-z]:\\|\\\\[^\\]+\\[^\\]+)') { Set-Status 'Warn' (T 'Cartella non valida' 'Invalid folder') (T 'Scrivi il percorso completo, per esempio D:\Office oppure \\server\cartella.' 'Type the full path, for example D:\Office or \\server\folder.'); return }
        if ($UI.ModeOffline.IsChecked) {
            if (-not $folder) { Set-Status 'Warn' (T 'Manca la cartella' 'No folder chosen') (T 'Scegli dove salvare il pacchetto, per esempio una chiavetta USB.' 'Choose where to save the package, for example a USB drive.'); return }
            Request-Action @{ azione = 'PreparaOffline'; prodottoOffice = (Get-Choice $UI.CmbProduct); lingua = (Get-Choice $UI.CmbLang); architettura = (Get-Choice $UI.CmbArch)
                canaleAggiornamento = (Get-Choice $UI.CmbInstallChannel); cartellaOffline = $folder } (T 'Prepara pacchetto offline' 'Prepare offline package') (T "Prodotto: $($UI.CmbProduct.SelectedItem.Content)`nCartella: $folder`n`nScarico diversi GB. Su questo PC non installo nulla. Sugli altri PC scegli lo stesso prodotto, lingua, architettura e canale." "Product: $($UI.CmbProduct.SelectedItem.Content)`nFolder: $folder`n`nI will download several GB. Nothing gets installed on this PC. On the other PCs choose the same product, language, architecture and channel.") (T 'Scarica' 'Download') $false
            return
        }
        $key = $UI.TxtInstallKey.Text
        if ($key -and -not (Test-KeyText $key)) { return }
        $migrate = [bool]$UI.ModeMigrate.IsChecked
        $set = @{ azione = $(if ($migrate) { 'Migra' } else { 'Installa' }); prodottoOffice = (Get-Choice $UI.CmbProduct); lingua = (Get-Choice $UI.CmbLang)
            architettura = (Get-Choice $UI.CmbArch); canaleAggiornamento = (Get-Choice $UI.CmbInstallChannel); appEscluse = (Get-ExcludedApp $UI.InstallApps) }
        if ($key) { $set['chiaveProdotto'] = $key }
        if ($folder) { $set['cartellaOffline'] = $folder }
        $from = if ($folder) { (T "Uso il pacchetto in $folder." "I will use the package in $folder.") } else { (T 'Scarico diversi GB dai server Microsoft. Può volerci fino a un''ora.' 'I will download several GB from Microsoft''s servers. It can take up to an hour.') }
        if ($UI.ChkMsi.IsChecked) { $set['rimuoviMsi'] = 'true' }
        if ($migrate -and $UI.ChkOldKeys.IsChecked) { $set['ultimeCinqueCifre'] = 'TUTTE' }
        $name = [string]$UI.CmbProduct.SelectedItem.Content
        if ($migrate) { Request-Action $set (T 'Sostituisci Office' 'Replace Office') (T "Prodotto: $name`n`n$from`n`nIl vecchio Office viene rimosso solo quando il nuovo è pronto. Servono circa 10 GB liberi." "Product: $name`n`n$from`n`nThe old Office is removed only when the new one is ready. About 10 GB of free space is needed.") (T 'Sostituisci' 'Replace') }
        else { Request-Action $set (T 'Installa Office' 'Install Office') (T "Prodotto: $name`n`n$from" "Product: $name`n`n$from") (T 'Installa' 'Install') }
    })

$UI.BtnActivate.Add_Click({
        if (Test-KeyText $UI.TxtKey.Text) { Request-Action @{ azione = 'AttivaChiave'; chiaveProdotto = $UI.TxtKey.Text } (T 'Inserisci e attiva' 'Add and activate') (T "Inserisco la chiave che finisce con $($UI.TxtKey.Text.Substring(24)) e chiedo l'attivazione a Microsoft. Questo può consumare una delle attivazioni della licenza." "I will add the key ending in $($UI.TxtKey.Text.Substring(24)) and ask Microsoft to activate it. This may use up one of the license's activations.") (T 'Attiva' 'Activate') $false }
    })
$UI.BtnRemoveKey.Add_Click({ Request-Action @{ azione = 'RimuoviChiave'; ultimeCinqueCifre = (Get-Choice $UI.CmbKeys) } (T 'Togli chiave' 'Remove key') (T "$($UI.CmbKeys.SelectedItem.Content)`n`nPer rimetterla servirà la chiave completa o l'account Microsoft a cui è legata." "$($UI.CmbKeys.SelectedItem.Content)`n`nTo add it back you will need the full key or the Microsoft account it is linked to.") (T 'Togli' 'Remove') $false })
$UI.BtnReset.Add_Click({ Request-Action @{ azione = 'AzzeraAttivazione' } (T 'Azzera attivazione' 'Reset activation') (T 'Esco dagli account Office degli utenti collegati a questo PC e cancello l''attivazione di Microsoft 365. Dopo dovranno accedere di nuovo. Le altre licenze restano.' 'I will sign out the Office accounts of the users signed in to this PC and clear the Microsoft 365 activation. They will have to sign in again. Other licenses stay.') (T 'Azzera' 'Reset') })

$UI.BtnUpdate.Add_Click({ Request-Action @{ azione = 'Aggiorna' } (T 'Aggiorna Office' 'Update Office') (T 'Scarico e installo l''ultima versione del canale attuale.' 'I will download and install the latest version of the current channel.') (T 'Aggiorna' 'Update') })
$UI.BtnPause.Add_Click({
        if ($UI.BtnPause.Tag -eq 'RiprendiAggiornamenti') { Request-Action @{ azione = 'RiprendiAggiornamenti' } (T 'Riprendi aggiornamenti' 'Resume updates') (T 'Riattivo gli aggiornamenti automatici e tolgo l''eventuale blocco di versione.' 'I will turn automatic updates back on and remove the version pin, if any.') (T 'Riprendi' 'Resume') }
        else { Request-Action @{ azione = 'SospendiAggiornamenti' } (T 'Sospendi aggiornamenti' 'Pause updates') (T 'Office non riceverà più correzioni di sicurezza finché non li riprendi.' 'Office will get no security fixes until you resume them.') (T 'Sospendi' 'Pause') }
    })
$UI.BtnChannel.Add_Click({ Request-Action @{ azione = 'CambiaCanale'; canaleAggiornamento = (Get-Choice $UI.CmbChannel) } (T 'Cambia canale' 'Change channel') (T "Nuovo canale: $($UI.CmbChannel.SelectedItem.Content)`n`nPassando a un canale più lento alcune novità recenti possono sparire." "New channel: $($UI.CmbChannel.SelectedItem.Content)`n`nMoving to a slower channel may remove some recent features.") (T 'Cambia' 'Change') })
$UI.BtnVersion.Add_Click({
        $v = $UI.TxtVersion.Text.Trim()
        if ($v -match '^\d{4,5}\.\d{4,5}$') { $v = "16.0.$v" }
        if ($v -notmatch '^16\.0\.\d{4,5}\.\d{4,5}$') { Set-Status 'Warn' (T 'Versione non riconosciuta' 'Version not recognized') (T 'Scrivila come nell''elenco Microsoft, per esempio 16.0.12345.12345.' 'Type it as in the Microsoft list, for example 16.0.12345.12345.'); return }
        Request-Action @{ azione = 'CambiaVersione'; versioneOffice = $v } (T 'Vai alla versione' 'Go to version') (T "Porto Office alla versione $v e lo tengo fermo lì. Tornando indietro si perdono le correzioni di sicurezza più recenti." "I will move Office to version $v and keep it there. Going back loses the most recent security fixes.") (T 'Procedi' 'Continue')
    })
$UI.BtnHistory.Add_Click({ Open-Link 'https://learn.microsoft.com/officeupdates/update-history-microsoft365-apps-by-date' })

$UI.BtnApps.Add_Click({
        $on = @($UI.ModifyApps.Children | Where-Object { $_.IsChecked } | ForEach-Object { [string]$_.Content })
        if ($on.Count -eq 0) { Set-Status 'Warn' (T 'Nessuna app scelta' 'No app chosen') (T 'Per togliere tutto usa la pagina Rimuovi.' 'To remove everything use the Remove page.'); return }
        Request-Action @{ azione = 'ModificaApp'; appEscluse = (Get-ExcludedApp $UI.ModifyApps) } (T 'Modifica app' 'Change apps') (T "Resteranno: $($on -join ', ').`n`nLe altre vengono rimosse, quelle mancanti scaricate." "Staying: $($on -join ', ').`n`nThe others are removed, missing ones are downloaded.") (T 'Applica' 'Apply')
    })
$UI.BtnAddLang.Add_Click({ Request-Action @{ azione = 'AggiungiLingua'; linguaModifica = (Get-Choice $UI.CmbModLang) } (T 'Aggiungi lingua' 'Add language') (T "Scarico e aggiungo: $($UI.CmbModLang.SelectedItem.Content)." "I will download and add: $($UI.CmbModLang.SelectedItem.Content).") (T 'Aggiungi' 'Add') })
$UI.BtnDelLang.Add_Click({ Request-Action @{ azione = 'RimuoviLingua'; linguaModifica = (Get-Choice $UI.CmbModLang) } (T 'Rimuovi lingua' 'Remove language') (T "Tolgo da Office: $($UI.CmbModLang.SelectedItem.Content)." "I will remove from Office: $($UI.CmbModLang.SelectedItem.Content).") (T 'Rimuovi' 'Remove') })

$UI.BtnDiag.Add_Click({ Start-Engine -Settings @{ azione = 'Diagnostica' } -Title (T 'Controllo di Office' 'Office check') })
$UI.BtnQuick.Add_Click({ Request-Action @{ azione = 'Ripara'; tipoRiparazione = 'Rapida' } (T 'Riparazione rapida' 'Quick repair') (T 'Sistemo i file danneggiati. Ci vogliono pochi minuti.' 'I will fix damaged files. It takes a few minutes.') (T 'Ripara' 'Repair') })
$UI.BtnFull.Add_Click({ Request-Action @{ azione = 'Ripara'; tipoRiparazione = 'Completa' } (T 'Riparazione completa' 'Full repair') (T 'Scarico di nuovo Office e lo reinstallo. Può volerci fino a un''ora: non spegnere il PC.' 'I will download Office again and reinstall it. It can take up to an hour: do not turn off the PC.') (T 'Ripara' 'Repair') })

$UI.BtnRemoveProduct.Add_Click({ Request-Action @{ azione = 'RimuoviProdotto'; prodottoOffice = (Get-Choice $UI.CmbRemove) } (T 'Rimuovi prodotto' 'Remove product') (T "Rimuovo $($UI.CmbRemove.SelectedItem.Content) e lascio il resto di Office." "I will remove $($UI.CmbRemove.SelectedItem.Content) and leave the rest of Office.") (T 'Rimuovi' 'Remove') })
$UI.BtnUninstall.Add_Click({ Request-Action @{ azione = 'Disinstalla' } (T 'Disinstalla tutto' 'Uninstall everything') (T "Rimuovo: $($UI.OfficeName.Text).`n`nI documenti restano. Le chiavi si tolgono dalla pagina Licenze." "I will remove: $($UI.OfficeName.Text).`n`nDocuments stay. Keys are removed from the Licenses page.") (T 'Disinstalla' 'Uninstall') })
$UI.BtnClean.Add_Click({ Request-Action @{ azione = 'PulisciResidui'; versionePulizia = (Get-Choice $UI.CmbClean) } (T 'Pulizia profonda' 'Deep cleanup') (T "Rimuovo a fondo: $($UI.CmbClean.SelectedItem.Content). Spariscono anche le attivazioni, quindi tieni pronte chiavi e account.`n`nI documenti restano." "I will fully remove: $($UI.CmbClean.SelectedItem.Content). Activations go too, so have your keys and accounts ready.`n`nDocuments stay.") (T 'Pulisci' 'Clean up') })

$UI.BtnCopyLog.Add_Click({ if ($UI.LogBox.Text) { try { [System.Windows.Clipboard]::SetText($UI.LogBox.Text); Set-Status 'Ok' (T 'Registro copiato' 'Log copied') '' } catch { Set-Status 'Warn' (T 'Appunti occupati' 'Clipboard busy') 'Riprova.' } } })
$UI.BtnLogDir.Add_Click({ if (Test-Path -LiteralPath $EngineLogDir) { Open-Link $EngineLogDir } })
$UI.BtnGuiLog.Add_Click({ if (Test-Path -LiteralPath $GuiLogFile) { Open-Link $GuiLogFile } else { Set-Status 'Ok' (T 'Nessun errore registrato' 'No errors logged') '' } })
$UI.BtnGuide.Add_Click({ Open-Link (T 'https://github.com/KonjikiNoYami1991/OfficeManager/blob/main/README.md' 'https://github.com/KonjikiNoYami1991/OfficeManager/blob/main/README.en.md') })

$UI.DialogCancel.Add_Click({ Close-Dialog 'Annulla' })
$UI.DialogTry.Add_Click({ Close-Dialog 'Prova' })
$UI.DialogOk.Add_Click({ Close-Dialog 'Procedi' })

$themeMap = [ordered]@{ ThemeSystem = 'Sistema'; ThemeDark = 'Scuro'; ThemeMid = 'Intermedio'; ThemeLight = 'Chiaro' }
$UI.ThemeSystem.Add_Checked({ Set-Theme 'Sistema'; Save-GuiConfig })
$UI.ThemeDark.Add_Checked({ Set-Theme 'Scuro'; Save-GuiConfig })
$UI.ThemeMid.Add_Checked({ Set-Theme 'Intermedio'; Save-GuiConfig })
$UI.ThemeLight.Add_Checked({ Set-Theme 'Chiaro'; Save-GuiConfig })

$languageMap = @{ LangSystem = 'Sistema'; LangIt = 'it'; LangEn = 'en' }
foreach ($k in $languageMap.Keys) { if ($languageMap[$k] -eq $script:LanguageChoice) { $UI[$k].IsChecked = $true } }
$UI.LangSystem.Add_Checked({ Set-Language 'Sistema' })
$UI.LangIt.Add_Checked({ Set-Language 'it' })
$UI.LangEn.Add_Checked({ Set-Language 'en' })

$Window.Add_PreviewKeyDown({
        param($src, $e)
        $null = $src
        if ($e.Key -eq 'Escape' -and $UI.Dialog.Visibility -eq 'Visible') { Close-Dialog 'Annulla'; $e.Handled = $true }
        elseif ($e.Key -eq 'F5' -and $UI.Dialog.Visibility -ne 'Visible' -and $null -eq $script:Runner) { Start-Engine -Settings @{ azione = 'Audit' } -Title (T 'Lettura dati' 'Reading data'); $e.Handled = $true }
    })
$Window.Add_Closing({
        param($src, $e)
        $null = $src
        if ($null -ne $script:Runner -and -not $script:AfterRunRefresh) {
            $e.Cancel = $true
            Set-Status 'Warn' (T 'Operazione in corso' 'Operation in progress') (T 'Aspetta che finisca: interromperla a metà può lasciare Office danneggiato.' 'Wait for it to finish: interrupting it halfway may leave Office broken.')
        }
    })

# ==========================================================================================
# 7. PROVE AUTOMATICHE (-Selftest, -Anteprima)
# ==========================================================================================
function Get-SampleState {
    return [pscustomobject]@{
        Data = '2026-12-23T09:30:00'
        Hardware = [pscustomobject]@{ Hostname = (T 'PC-UFFICIO-01' 'PC-OFFICE-01'); UtenteConnesso = (T 'UFFICIO\utente' 'OFFICE\user'); Produttore = 'Contoso'; Modello = 'Desktop 100'; SerialeBIOS = 'ABC123'; SistemaOperativo = 'Microsoft Windows 11 Pro (64-bit)'; IndirizzoIP = '192.0.2.10'; IndirizzoMAC = '00:00:5E:00:53:01' }
        Office = [pscustomobject]@{ Prodotti = @('O365BusinessRetail', 'VisioPro2024Volume'); Piattaforma = 'x64'; Versione = '16.0.12345.12345'; Canale = 'Current'; AggiornamentiAttivi = $true; VersioneBloccata = ''
            AppEscluse = @([pscustomobject]@{ Prodotto = 'O365BusinessRetail'; App = 'groove' }, [pscustomobject]@{ Prodotto = 'O365BusinessRetail'; App = 'lync' }) }
        Lingue = @([pscustomobject]@{ Prodotto = 'O365BusinessRetail'; Lingua = 'it-it' }, [pscustomobject]@{ Prodotto = 'O365BusinessRetail'; Lingua = 'en-us' })
        Msi = @()
        Licenze = @([pscustomobject]@{ Nome = 'Office 24, Office24VisioPro2024VL_MAK_AE edition'; Tipo = 'Volume MAK'; Ultime5 = '7KXYZ'; Stato = 'Notifica (non attivato)'; ProdottoId = 'VisioPro2024Volume' })
        LicenzeM365 = @([pscustomobject]@{ Product = 'O365BusinessRetail'; LicenseState = 'Licensed'; Email = (T 'utente@contoso.com' 'user@contoso.com') })
        Diagnosi = @([pscustomobject]@{ Controllo = (T 'Servizio Click-to-Run' 'Click-to-Run service'); Esito = 'OK'; Dettaglio = (T 'Stato: Running' 'Status: Running') }, [pscustomobject]@{ Controllo = (T 'Attivazione' 'Activation'); Esito = 'ATTENZIONE'; Dettaglio = (T 'Non attivate: ...7KXYZ' 'Not activated: ...7KXYZ') }, [pscustomobject]@{ Controllo = (T 'Rete di distribuzione Office' 'Office distribution network'); Esito = 'ERRORE'; Dettaglio = (T 'officecdn.microsoft.com non raggiungibile.' 'officecdn.microsoft.com not reachable.') })
    }
}

function Test-Interface {
    $bad = @()
    foreach ($t in $Themes.Keys) {
        $c = $Themes[$t]
        foreach ($pair in @(@('Text', 'Bg'), @('Text', 'Surface'), @('Text', 'SurfaceAlt'), @('Muted', 'Bg'), @('Muted', 'Surface'), @('Muted', 'SurfaceAlt'), @('Muted', 'Sidebar'), @('OnAccent', 'Accent'), @('OnAccent', 'AccentHover'),
                @('AccentText', 'Surface'), @('AccentText', 'SurfaceAlt'), @('Ok', 'Surface'), @('Warn', 'Surface'), @('Err', 'Surface'))) {
            $r = Get-Contrast $c[$pair[0]] $c[$pair[1]]
            if ($r -lt 4.5) { $bad += "${t}: contrasto $($pair[0]) su $($pair[1]) = $([math]::Round($r, 2)), minimo 4.5" }
        }
        foreach ($bg in @('Bg', 'Surface')) {
            $r = Get-Contrast $c['ControlBorder'] $c[$bg]
            if ($r -lt 3) { $bad += "${t}: contrasto bordo dei controlli su $bg = $([math]::Round($r, 2)), minimo 3" }
        }
    }
    $UI.TxtKey.Text = 'aaaaabbbbbcccccdddddeeeee'
    if ($UI.TxtKey.Text -cne 'AAAAA-BBBBB-CCCCC-DDDDD-EEEEE') { $bad += "Formattazione chiave: $($UI.TxtKey.Text)" }
    $UI.TxtKey.Text = ''
    foreach ($list in @($Products, $Languages, $Channels, $Apps, $CleanChoices)) {
        foreach ($i in $list) { if ($i -is [string] -or $i.Count -ne 2) { $bad += "Elenco malformato vicino a: $i" } }
    }
    foreach ($p in $PageNames) { if (-not $UI.ContainsKey("Page$p") -or -not $UI.ContainsKey("Nav$p")) { $bad += "Pagina mancante: $p" } }
    return $bad
}

function Wait-Engine {
    # Fa girare la finestra finché il motore non ha finito (solo nelle prove)
    $limit = (Get-Date).AddMinutes(4)
    while ($null -ne $script:Runner) {
        if ((Get-Date) -gt $limit) { throw 'Il motore non ha finito in 4 minuti.' }
        $frame = New-Object System.Windows.Threading.DispatcherFrame
        $stop = New-Object System.Windows.Threading.DispatcherTimer
        $stop.Interval = [TimeSpan]::FromMilliseconds(300)
        $stop.Tag = $frame
        $stop.Add_Tick({ param($src) $src.Stop(); $src.Tag.Continue = $false })
        $stop.Start()
        [System.Windows.Threading.Dispatcher]::PushFrame($frame)
    }
}

function Save-Preview {
    param([string]$Path)
    $Window.UpdateLayout()
    $Window.Dispatcher.Invoke([action] {}, [System.Windows.Threading.DispatcherPriority]::ContextIdle)
    $root = $Window.Content
    $w = [int]$root.ActualWidth; $h = [int]$root.ActualHeight
    $visual = New-Object System.Windows.Media.DrawingVisual
    $dc = $visual.RenderOpen()
    $rect = New-Object System.Windows.Rect(0, 0, $w, $h)
    $dc.DrawRectangle($Window.Background, $null, $rect)
    $dc.DrawRectangle((New-Object System.Windows.Media.VisualBrush($root)), $null, $rect)
    $dc.Close()
    $bmp = New-Object System.Windows.Media.Imaging.RenderTargetBitmap(($w * 2), ($h * 2), 192, 192, [System.Windows.Media.PixelFormats]::Pbgra32)
    $bmp.Render($visual)
    $enc = New-Object System.Windows.Media.Imaging.PngBitmapEncoder
    $enc.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create($bmp))
    $fs = [IO.File]::Create($Path)
    try { $enc.Save($fs) } finally { $fs.Close() }
}

if ($TestMode) {
    try {
        Set-Theme 'Scuro'
        $problems = @(Test-Interface)
        $script:State = Get-SampleState
        Update-View
        Set-Status 'Ok' (T 'Pronto' 'Ready') (T 'Tutto letto.' 'All data read.')
        $UI.LogBox.Text = "[2026-12-23 09:30:00] [STEP  ] --- AUDIT: $(T 'installazioni Office' 'Office installations') ---`r`n[2026-12-23 09:30:01] [OK    ] Click-to-Run: O365BusinessRetail, VisioPro2024Volume"
        if ($Selftest -and $isAdmin) {
            # Percorso completo con il motore vero: conferma, simulazione, poi lettura dei dati
            Request-Action @{ azione = 'Installa'; prodottoOffice = 'O365BusinessRetail' } 'Installa Office' '' 'Installa'
            Close-Dialog 'Prova'
            Wait-Engine
            if ($UI.LogBox.Text -notmatch (T '\[SIMULAZIONE\]' '\[DRY RUN\]') -or $UI.StatusTitle.Text -notmatch (T 'prova conclusa' 'test finished')) { $problems += "Simulazione dalla finestra non riuscita: $($UI.StatusTitle.Text) $($UI.StatusDetail.Text)" }
            $script:State = $null
            Start-Engine -Settings @{ azione = 'Diagnostica' } -Title 'Controllo'
            Wait-Engine
            if ($UI.PcInfo.Text -notmatch [regex]::Escape($env:COMPUTERNAME) -or $UI.DiagList.Items.Count -lt 3) { $problems += 'Dati del motore non arrivati alla finestra.' }
            $UI.NavInstall.IsChecked = $true
            Start-Engine -Settings @{ azione = 'Ripara' } -Title 'Riparazione'
            Wait-Engine
            Write-Output "Esito mostrato per Ripara: $($UI.StatusTitle.Text) - $($UI.StatusDetail.Text)"
        }
        if ($Anteprima) {
            $null = New-Item -ItemType Directory -Path $Anteprima -Force
            $Window.ShowInTaskbar = $false
            $Window.Show()
            foreach ($t in @('Scuro', 'Intermedio', 'Chiaro')) {
                Set-Theme $t
                foreach ($p in $PageNames) {
                    $UI["Nav$p"].IsChecked = $true
                    Save-Preview (Join-Path $Anteprima "$t-$p.png")
                }
                $UI.NavInstall.IsChecked = $true
                $UI.ModeOffline.IsChecked = $true
                $UI.TxtFolder.Text = 'E:\Office'
                Save-Preview (Join-Path $Anteprima "$t-Offline.png")
                $UI.ModeInstall.IsChecked = $true
                $UI.TxtFolder.Text = ''
                $UI.NavUpdate.IsChecked = $true
                Request-Action @{ azione = 'Aggiorna' } (T 'Aggiorna Office' 'Update Office') (T 'Scarico e installo l''ultima versione del canale attuale.' 'I will download and install the latest version of the current channel.') (T 'Aggiorna' 'Update')
                Save-Preview (Join-Path $Anteprima "$t-Conferma.png")
                Close-Dialog 'Annulla'
            }
            $Window.Close()
        }
        if ($problems.Count -gt 0) { $problems | ForEach-Object { Write-Output $_ }; exit 1 }
        Write-Output "Interfaccia ${GuiVersion}: $($UI.Count) controlli caricati, 3 temi, lingua $(T 'italiana' 'inglese'), contrasti a norma."
        exit 0
    }
    catch { Write-Output (T "ERRORE: $($_.Exception.Message)" "ERROR: $($_.Exception.Message)"); Write-Output $_.ScriptStackTrace; exit 1 }
}

# ==========================================================================================
# 8. AVVIO
# ==========================================================================================
$Window.Dispatcher.Add_UnhandledException({
        param($src, $e)
        $null = $src
        Write-GuiLog (T "ERRORE: $($e.Exception)" "ERROR: $($e.Exception)")
        Set-Status 'Err' (T 'Qualcosa non ha funzionato' 'Something went wrong') (T "Il dettaglio è in $GuiLogFile" "The details are in $GuiLogFile")
        $e.Handled = $true
    })
$Window.Add_ContentRendered({ Start-Engine -Settings @{ azione = 'Audit' } -Title (T 'Lettura dati' 'Reading data') })

try {
    [OmNative]::SetAppId('OfficeManager.Interfaccia')
    $null = (New-Object System.Windows.Interop.WindowInteropHelper($Window)).EnsureHandle()
    $choice = Get-GuiTheme
    foreach ($k in $themeMap.Keys) { if ($themeMap[$k] -eq $choice) { $UI[$k].IsChecked = $true } }
    if ($Riapri) {
        $place = $Riapri -split ';'
        $Window.WindowStartupLocation = 'Manual'
        $Window.Left = $place[0]; $Window.Top = $place[1]; $Window.Width = $place[2]; $Window.Height = $place[3]; $Window.WindowState = $place[4]
        $UI.NavSettings.IsChecked = $true
    }
    else { $UI.NavHome.IsChecked = $true }
    Update-View
    Set-Status 'Info' (T 'Benvenuto' 'Welcome') ''
    Write-GuiLog (T "Avvio interfaccia $GuiVersion, motore $engineVersion" "Interface $GuiVersion started, engine $engineVersion")
    $null = $Window.ShowDialog()
}
catch { Show-FatalError (T "Errore imprevisto: $($_.Exception.Message)`n`nDettagli in $GuiLogFile" "Unexpected error: $($_.Exception.Message)`n`nDetails in $GuiLogFile") }
finally { if ($singleInstance) { $singleInstance.Dispose() } }

if ($script:Reopen) { & $PSCommandPath -Riapri $script:Reopen }
