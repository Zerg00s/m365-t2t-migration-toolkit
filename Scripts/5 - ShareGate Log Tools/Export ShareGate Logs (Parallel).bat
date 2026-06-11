@echo off
:: ============================================
:: ShareGate Migration Report Export GUI - Parallel
:: ============================================
:: Launches the PowerShell WinForms GUI that exports ShareGate migration
:: reports using a runspace pool (multiple threads in parallel).

cd /d "%~dp0"
powershell.exe -ExecutionPolicy Bypass -NoProfile -File "Export ShareGate Logs (Parallel).ps1"
