@echo off
title Teams Mailbox Pre-Migration Assessment
echo ============================================
echo  Teams Mailbox Pre-Migration Assessment
echo ============================================
echo.

powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Get-TeamsMailboxes.ps1"

echo.
echo ============================================
echo  Script complete.
echo ============================================
pause
