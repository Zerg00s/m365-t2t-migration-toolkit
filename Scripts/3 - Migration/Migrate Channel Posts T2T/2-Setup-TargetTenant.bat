@echo off
setlocal enabledelayedexpansion

:: ============================================================
::  Teams Migration — Target Tenant App Registration
::
::  Creates an app registration with delegated permissions
::  so the migration can post messages to Teams channels.
::
::  Requires : Azure CLI (az) + PowerShell 7 (pwsh)
::  Run as   : Global Administrator of the TARGET tenant
:: ============================================================

:: ── FILL IN BEFORE RUNNING ───────────────────────────────────
set TENANT_ID=
:: ─────────────────────────────────────────────────────────────

set APP_NAME=TeamsMigration
set OUTPUT_FILE=%~dp0app-registration-output-target.txt

echo.
echo ============================================================
echo   Teams Migration - Target Tenant App Setup
echo ============================================================
echo.

if "%TENANT_ID%"=="" (
    echo ERROR: TENANT_ID is not set. Edit this .bat file before running.
    pause & exit /b 1
)

:: ── Prerequisites ─────────────────────────────────────────────

where az >nul 2>&1
if errorlevel 1 (
    echo ERROR: Azure CLI not found.
    echo        Install: winget install Microsoft.AzureCLI
    pause & exit /b 1
)

where pwsh >nul 2>&1
if errorlevel 1 (
    echo ERROR: PowerShell 7 not found.
    echo        Install: winget install Microsoft.PowerShell
    pause & exit /b 1
)

:: ── Azure login ───────────────────────────────────────────────

echo Checking Azure login...
call az account show --query tenantId -o tsv 2>nul | findstr /i "%TENANT_ID%" >nul
if errorlevel 1 (
    echo Logging in to target tenant %TENANT_ID%...
    call az login --tenant %TENANT_ID% --allow-no-subscriptions
    if errorlevel 1 ( echo ERROR: Login failed. & pause & exit /b 1 )
)
echo Logged in OK.
echo.

:: ── Create app registration ───────────────────────────────────

echo Creating app registration: %APP_NAME%...
for /f "delims=" %%i in ('call az ad app create --display-name "%APP_NAME%" --sign-in-audience AzureADMyOrg --query appId -o tsv') do set CLIENT_ID=%%i
if "%CLIENT_ID%"=="" ( echo ERROR: Failed to create app registration. & pause & exit /b 1 )
echo App created. Client ID: %CLIENT_ID%
echo.

:: ── Create service principal ──────────────────────────────────

echo Creating service principal...
call az ad sp create --id %CLIENT_ID% >nul 2>&1
echo Done.
echo.

:: ── Configure as public client (required for interactive auth) ─

echo Configuring public client redirect URIs...
call az ad app update --id %CLIENT_ID% --public-client-redirect-uris "http://localhost" "ms-appx-web://Microsoft.AAD.BrokerPlugin/%CLIENT_ID%"
if errorlevel 1 ( echo ERROR: Failed to set redirect URIs. & pause & exit /b 1 )
echo Done.
echo.

:: ── Add delegated permissions ─────────────────────────────────

echo Adding delegated permissions...
pwsh -NoProfile -ExecutionPolicy Bypass -File "%~dp0Add-TargetAppPermissions.ps1" -ClientId "%CLIENT_ID%"
if errorlevel 1 ( echo ERROR: Failed to add permissions. & pause & exit /b 1 )
echo Done.
echo.

:: ── Admin consent reminder ────────────────────────────────────

echo.
echo IMPORTANT: You must grant admin consent manually.
echo   1. Go to: https://entra.microsoft.com
echo   2. Azure Active Directory ^> App registrations ^> %APP_NAME%
echo   3. API permissions ^> Grant admin consent for your organisation
echo.

:: ── Write output ──────────────────────────────────────────────

(
    echo ============================================================
    echo   Target Tenant App Registration Output
    echo   Generated: %DATE% %TIME%
    echo ============================================================
    echo.
    echo   App Name   : %APP_NAME%
    echo   Client ID  : %CLIENT_ID%
    echo   Tenant ID  : %TENANT_ID%
    echo.
    echo   Use these values in 4-Run-Migration.bat:
    echo     DEST_CLIENT_ID=%CLIENT_ID%
    echo     DEST_TENANT_ID=%TENANT_ID%
    echo.
    echo   Next step: run 3-Setup-TeamsPolicy.ps1 with these values.
    echo ============================================================
) > "%OUTPUT_FILE%"

type "%OUTPUT_FILE%"
echo.
echo Output saved to: %OUTPUT_FILE%
echo.
pause
