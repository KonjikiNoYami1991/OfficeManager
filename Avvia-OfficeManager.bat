@echo off
rem Avvia l'interfaccia grafica di Office Manager (chiede i privilegi di amministratore)
start "" "%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "%~dp0Office-Manager-GUI.ps1"
