@echo off
:: Run the AD Groups export script
:: Automatically runs from the same folder as this batch file

cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Export-ADGroupsAndMembers.ps1"
pause
