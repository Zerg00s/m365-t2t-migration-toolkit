@echo off
cd /d "%~dp0"
powershell.exe -ExecutionPolicy Bypass -File "Get FS Permissions and Owners.ps1"
