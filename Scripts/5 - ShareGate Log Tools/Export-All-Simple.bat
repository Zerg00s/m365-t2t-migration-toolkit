@echo off
cd /d "%~dp0"
powershell -ExecutionPolicy Bypass -File "Export-All-Simple.ps1"
pause
