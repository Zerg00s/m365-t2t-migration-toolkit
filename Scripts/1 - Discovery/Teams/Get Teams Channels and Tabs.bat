@echo off
title Teams Report Generator
echo ============================================
echo   Microsoft Teams Report Generator
echo ============================================
echo.

:: Run the PowerShell script with execution policy bypass for this process only
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Get Teams Channels and Tabs.ps1"

echo.
echo ============================================
if %ERRORLEVEL% EQU 0 (
    echo   Completed successfully.
) else (
    echo   Script exited with error code: %ERRORLEVEL%
)
echo ============================================
echo.
pause
