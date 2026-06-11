@echo off
title Teams Membership and Channel Report
echo ========================================
echo   Teams Membership ^& Channel Report
echo ========================================
echo.

powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Get Teams Membership and Channel Report.ps1"

echo.
pause
