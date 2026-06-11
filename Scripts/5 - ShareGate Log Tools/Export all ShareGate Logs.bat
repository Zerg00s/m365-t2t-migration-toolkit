@echo off
:: ============================================
:: ShareGate Migration Report Export GUI
:: ============================================
:: Launches the PowerShell WinForms GUI for exporting ShareGate migration reports

cd /d "%~dp0"
powershell.exe -ExecutionPolicy Bypass -NoProfile -File "Export all ShareGate Logs.ps1"
