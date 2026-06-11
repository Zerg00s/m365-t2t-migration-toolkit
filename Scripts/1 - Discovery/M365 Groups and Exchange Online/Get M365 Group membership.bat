@echo off
title M365 Group Membership Report
echo ========================================
echo   M365 Group Membership Report
echo ========================================
echo.

powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Get M365 Group membership.ps1"

echo.
pause
