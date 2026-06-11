@echo off
title Find Broken Inheritance - SharePoint Online
echo =====================================================
echo   Find Broken Inheritance - SharePoint Online
echo =====================================================
echo.
echo Launching scanner...
echo.
PowerShell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Find-BrokenInheritance.ps1"
echo.
pause
