@echo off
title ShareGate Teams Migration Error Processor
echo ========================================
echo ShareGate Teams Migration Error Processor v1.0
echo ========================================
echo.
echo This script will process all CSV files in the current folder
echo and extract Teams-related entries (Tabs, Channels, Teams) and all errors.
echo.
echo Press any key to start processing...
pause >nul

cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Process-Teams-Errors.ps1"

echo.
echo Script finished. Check the output Excel file.
pause
