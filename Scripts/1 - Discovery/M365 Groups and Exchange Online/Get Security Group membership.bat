@echo off
title Security Group Membership Report
echo ========================================
echo   Security Group Membership Report
echo ========================================
echo.

powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Get Security Group membership.ps1"

echo.
pause
