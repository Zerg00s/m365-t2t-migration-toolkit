@echo off
title M365 Group Mailbox Detailed Folder Breakdown
echo ============================================
echo  M365 Group Mailbox Detailed Folder Breakdown
echo ============================================
echo.

powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Get-M365GroupMailboxesDetailed.ps1"

echo.
echo ============================================
echo  Script complete.
echo ============================================
pause
