@echo off
title ShareGate CSV Log Processor
echo ========================================
echo ShareGate CSV Log Processor v2.0
echo ========================================
echo.
echo This script will process all CSV files in the current folder
echo and generate an Excel report with site, library, and list mappings.
echo.
echo Press any key to start processing...
pause >nul

cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Process-ShareGate-CSV-Logs.ps1"

echo.
echo Script finished. Check the output Excel file.
pause
