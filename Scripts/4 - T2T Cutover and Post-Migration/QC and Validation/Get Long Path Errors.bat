@echo off
setlocal

:: Launch the PowerShell script from the same directory as this bat file
powershell.exe -ExecutionPolicy Bypass -NoProfile -File "%~dp0Get Long Path Errors.ps1"

endlocal
