<#
.SYNOPSIS
    Executes Power Platform environment-level PAC CLI commands for a specific Dataverse environment,
    and exports each command's result to separate files.

.DESCRIPTION
    This script accepts an environment GUID as input and runs several PAC CLI commands at the environment level.
    Each PAC CLI command's result is exported to a separate file in an output folder named "PP-env-Reports-$environment".
    If the folder already exists, the script stops processing with an error.

    The commands executed are:
      - pac env list-settings --environment $environment
      - pac pages list --environment $environment
      - pac solution list --environment $environment
      - pac canvas list --environment $environment
      - pac connector list --environment $environment
      - pac connection list --environment $environment

.PARAMETER environment
    The GUID of the Dataverse environment.

.EXAMPLE
    .\T2T-Migration-Environment-pac-cli.ps1 -environment "xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx"
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$environment
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# Determine script root
$scriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Definition

# Create output folder with name "PP-env-Reports-$environment"
$outputDir = Join-Path -Path $scriptRoot -ChildPath "PP-env-Reports-$environment"

if (Test-Path -Path $outputDir) {
    Write-Error "Output folder '$outputDir' already exists. Remove or rename the folder and try again."
    exit 1
}

New-Item -Path $outputDir -ItemType Directory -Force | Out-Null

# Log file for errors
$ErrorLogFile = Join-Path -Path $outputDir -ChildPath "analysis_errors.log"

#region Functions

function Log-Error {
    param(
        [string]$Message
    )
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $logEntry = "[$timestamp] ERROR: $Message"
    Write-Error $logEntry
    try {
        Add-Content -Path $ErrorLogFile -Value $logEntry
    } catch {
        Write-Warning "Unable to write to error log: $ErrorLogFile"
    }
}

function Get-EnvListSettings {
    try {
        Write-Information "Running: pac env list-settings --environment $environment" -InformationAction Continue
        $result = & pac env list-settings --environment $environment
        $outputFile = Join-Path -Path $outputDir -ChildPath "env_list_settings.txt"
        $result | Out-File -FilePath $outputFile -Encoding UTF8
        Write-Information "Environment settings exported to: $outputFile" -InformationAction Continue
    }
    catch {
        Write-Warning "Failed to run 'pac env list-settings'. Error: $($_.Exception.Message)"
    }
}

function Get-PagesList {
    try {
        Write-Information "Running: pac pages list --environment $environment" -InformationAction Continue
        $result = & pac pages list --environment $environment
        $outputFile = Join-Path -Path $outputDir -ChildPath "pages_list.txt"
        $result | Out-File -FilePath $outputFile -Encoding UTF8
        Write-Information "Pages list exported to: $outputFile" -InformationAction Continue
    }
    catch {
        Write-Warning "Failed to run 'pac pages list'. Error: $($_.Exception.Message)"
    }
}

function Get-SolutionList {
    try {
        Write-Information "Running: pac solution list --environment $environment" -InformationAction Continue
        $result = & pac solution list --environment $environment
        $outputFile = Join-Path -Path $outputDir -ChildPath "solution_list.txt"
        $result | Out-File -FilePath $outputFile -Encoding UTF8
        Write-Information "Solution list exported to: $outputFile" -InformationAction Continue
    }
    catch {
        Write-Warning "Failed to run 'pac solution list'. Error: $($_.Exception.Message)"
    }
}

function Get-CanvasAppsList {
    try {
        Write-Information "Running: pac canvas list --environment $environment" -InformationAction Continue
        $result = & pac canvas list --environment $environment
        $outputFile = Join-Path -Path $outputDir -ChildPath "canvas_apps_list.txt"
        $result | Out-File -FilePath $outputFile -Encoding UTF8
        Write-Information "Canvas apps list exported to: $outputFile" -InformationAction Continue
    }
    catch {
        Write-Warning "Failed to run 'pac canvas list'. Error: $($_.Exception.Message)"
    }
}

function Get-ConnectorList {
    try {
        Write-Information "Running: pac connector list --environment $environment" -InformationAction Continue
        $result = & pac connector list --environment $environment
        $outputFile = Join-Path -Path $outputDir -ChildPath "connector_list.txt"
        $result | Out-File -FilePath $outputFile -Encoding UTF8
        Write-Information "Connector list exported to: $outputFile" -InformationAction Continue
    }
    catch {
        Write-Warning "Failed to run 'pac connector list'. Error: $($_.Exception.Message)"
    }
}

function Get-ConnectionList {
    try {
        Write-Information "Running: pac connection list --environment $environment" -InformationAction Continue
        $result = & pac connection list --environment $environment
        $outputFile = Join-Path -Path $outputDir -ChildPath "connection_list.txt"
        $result | Out-File -FilePath $outputFile -Encoding UTF8
        Write-Information "Connection list exported to: $outputFile" -InformationAction Continue
    }
    catch {
        Write-Warning "Failed to run 'pac connection list'. Error: $($_.Exception.Message)"
    }
}

#endregion

#region Main Execution

Get-EnvListSettings
Get-PagesList
Get-SolutionList
Get-CanvasAppsList
Get-ConnectorList
Get-ConnectionList

#endregion
