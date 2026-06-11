@echo off
setlocal enabledelayedexpansion

:: ============================================================
::  Teams Migration — Source Tenant App Registration
::
::  Creates an app registration with a self-signed certificate
::  and application (Role) permissions to read Teams data.
::
::  Requires : Azure CLI (az) + PowerShell 7 (pwsh)
::  Run as   : Global Administrator of the SOURCE tenant
:: ============================================================

:: ── FILL IN BEFORE RUNNING ───────────────────────────────────
set TENANT_ID=
:: ─────────────────────────────────────────────────────────────

set APP_NAME=TeamsMigration
set CERT_NAME=TeamsMigrationCert-Source
set CERT_YEARS=2
set CERT_FILE=%~dp0TeamsMigrationCert-Source.cer
set OUTPUT_FILE=%~dp0app-registration-output-source.txt

echo.
echo ============================================================
echo   Teams Migration - Source Tenant App Setup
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
    echo Logging in to source tenant %TENANT_ID%...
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

:: ── Generate self-signed certificate ─────────────────────────

echo Generating self-signed certificate (%CERT_YEARS% years)...
pwsh -NoProfile -ExecutionPolicy Bypass -Command ^
    "$cert = New-SelfSignedCertificate -Subject 'CN=%CERT_NAME%' -CertStoreLocation 'Cert:\CurrentUser\My' -KeyExportPolicy Exportable -KeySpec Signature -KeyLength 2048 -HashAlgorithm SHA256 -NotAfter (Get-Date).AddYears(%CERT_YEARS%); Export-Certificate -Cert $cert -FilePath '%CERT_FILE%' | Out-Null; Write-Host $cert.Thumbprint"
if errorlevel 1 ( echo ERROR: Certificate generation failed. & pause & exit /b 1 )

for /f "delims=" %%i in ('pwsh -NoProfile -ExecutionPolicy Bypass -Command ^
    "(Get-ChildItem Cert:\CurrentUser\My | Where-Object { $_.Subject -eq 'CN=%CERT_NAME%' } | Sort-Object NotAfter -Descending | Select-Object -First 1).Thumbprint"') do set THUMBPRINT=%%i
if "%THUMBPRINT%"=="" ( echo ERROR: Could not read certificate thumbprint. & pause & exit /b 1 )
echo Certificate thumbprint: %THUMBPRINT%
echo.

:: ── Upload certificate to app ─────────────────────────────────

echo Uploading certificate to app registration...
call az ad app credential reset --id %CLIENT_ID% --cert "@%CERT_FILE%" --append >nul
if errorlevel 1 ( echo ERROR: Certificate upload failed. & pause & exit /b 1 )
echo Done.
echo.

:: ── Add application (Role) permissions ───────────────────────

echo Adding application permissions...
pwsh -NoProfile -ExecutionPolicy Bypass -File "%~dp0Add-SourceAppPermissions.ps1" -ClientId "%CLIENT_ID%"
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
    echo   Source Tenant App Registration Output
    echo   Generated: %DATE% %TIME%
    echo ============================================================
    echo.
    echo   App Name   : %APP_NAME%
    echo   Client ID  : %CLIENT_ID%
    echo   Tenant ID  : %TENANT_ID%
    echo   Thumbprint : %THUMBPRINT%
    echo   Cert file  : %CERT_FILE%
    echo.
    echo   Use these values in 4-Run-Migration.bat:
    echo     SOURCE_CLIENT_ID=%CLIENT_ID%
    echo     SOURCE_TENANT_ID=%TENANT_ID%
    echo     SOURCE_CERT_THUMBPRINT=%THUMBPRINT%
    echo ============================================================
) > "%OUTPUT_FILE%"

type "%OUTPUT_FILE%"
echo.
echo Output saved to: %OUTPUT_FILE%
echo.
pause
