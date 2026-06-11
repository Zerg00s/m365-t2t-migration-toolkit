@echo off
:: Run the AD Users export script
:: Automatically runs from the same folder as this batch file

cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Export-ADUsers.ps1"
pause
