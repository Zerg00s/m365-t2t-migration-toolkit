@echo off
setlocal

:: ============================================================
::  Teams Migration — Run
::  Fill in all values below before running.
::  See app-registration-output-source.txt and
::      app-registration-output-target.txt for IDs.
:: ============================================================

:: Source tenant (from app-registration-output-source.txt)
set SOURCE_CLIENT_ID=
set SOURCE_TENANT_ID=
set SOURCE_CERT_THUMBPRINT=

:: Target tenant (from app-registration-output-target.txt)
set DEST_CLIENT_ID=
set DEST_TENANT_ID=
:: Leave DEST_CERT_THUMBPRINT empty — target uses interactive login
set DEST_CERT_THUMBPRINT=

:: CSV file listing teams to migrate (SourceTeamId,DestTeamId,TeamName)
set MAPPING_CSV=%~dp0TeamMapping.csv

:: Output folder for logs and HTML/CSV report
set REPORT_PATH=%~dp0MigrationReport

:: Cache folder (fetched messages stored here between fetch and post phases)
set CACHE_PATH=%~dp0MigrationCache

:: Migration mode: All (fetch + post), FetchOnly, PostOnly
set MODE=All

:: Dry run: set to 1 to log everything without posting any messages
set WHATIF=0

:: Limit to first N teams for pilot testing (0 = all teams)
set TEAM_LIMIT=0

:: Include private channels (0 = skip, 1 = include)
set INCLUDE_PRIVATE_CHANNELS=0

:: ============================================================
::  Checks
:: ============================================================

where pwsh.exe >nul 2>&1
if errorlevel 1 (
    echo ERROR: PowerShell 7 ^(pwsh.exe^) not found.
    echo Install: winget install Microsoft.PowerShell
    pause & exit /b 1
)

if "%SOURCE_CLIENT_ID%"=="" ( echo ERROR: SOURCE_CLIENT_ID is not set. & pause & exit /b 1 )
if "%SOURCE_TENANT_ID%"=="" ( echo ERROR: SOURCE_TENANT_ID is not set. & pause & exit /b 1 )
if "%SOURCE_CERT_THUMBPRINT%"=="" ( echo ERROR: SOURCE_CERT_THUMBPRINT is not set. & pause & exit /b 1 )
if "%DEST_CLIENT_ID%"==""   ( echo ERROR: DEST_CLIENT_ID is not set.   & pause & exit /b 1 )
if "%DEST_TENANT_ID%"==""   ( echo ERROR: DEST_TENANT_ID is not set.   & pause & exit /b 1 )

if not exist "%MAPPING_CSV%" (
    echo ERROR: TeamMapping.csv not found: %MAPPING_CSV%
    pause & exit /b 1
)

:: ============================================================
::  Build optional arguments
:: ============================================================

set EXTRA_ARGS=
if not "%SOURCE_CERT_THUMBPRINT%"=="" set EXTRA_ARGS=%EXTRA_ARGS% -SourceCertThumbprint "%SOURCE_CERT_THUMBPRINT%"
if not "%DEST_CERT_THUMBPRINT%"==""   set EXTRA_ARGS=%EXTRA_ARGS% -DestCertThumbprint   "%DEST_CERT_THUMBPRINT%"
if "%INCLUDE_PRIVATE_CHANNELS%"=="1"  set EXTRA_ARGS=%EXTRA_ARGS% -IncludePrivateChannels
if "%WHATIF%"=="1"                    set EXTRA_ARGS=%EXTRA_ARGS% -WhatIf
if not "%TEAM_LIMIT%"=="0"            set EXTRA_ARGS=%EXTRA_ARGS% -TeamLimit %TEAM_LIMIT%

:: ============================================================
::  Run
:: ============================================================

echo Starting Teams migration...
echo.

pwsh.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Invoke-BulkTeamsMigration.ps1" ^
    -MappingCsv   "%MAPPING_CSV%"    ^
    -ReportPath   "%REPORT_PATH%"    ^
    -CachePath    "%CACHE_PATH%"     ^
    -Mode         "%MODE%"           ^
    -SourceClientId  "%SOURCE_CLIENT_ID%"  ^
    -SourceTenantId  "%SOURCE_TENANT_ID%"  ^
    -DestClientId    "%DEST_CLIENT_ID%"    ^
    -DestTenantId    "%DEST_TENANT_ID%"    ^
    %EXTRA_ARGS%

echo.
echo Exit code: %errorlevel%
pause
