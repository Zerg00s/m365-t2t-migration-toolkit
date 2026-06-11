<#
.SYNOPSIS
    Runs a set of PAC CLI commands on the Power Platform tenant and exports results to separate files.

.DESCRIPTION
    For each of the provided PAC CLI commands, a corresponding function is created. Each function uses
    try/catch error handling and writes its output to a file in a common output folder. The script executes
    each function in sequence, so if one command fails, the rest will still run.
    
    Commands included:
      - pac admin list
      - pac admin list-service-principal
      - pac admin status
      - pac env list
      - pac application list

.NOTES
    - Authentication is assumed to be handled outside of this script.
    - Adjust the PAC CLI path (if needed) by specifying the -PacCliPath parameter.
#>

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# Set the output directory relative to the script location.
$scriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Definition
$outputDir = Join-Path -Path $scriptRoot -ChildPath "PP-Tenant-Reports"
if (-not (Test-Path -Path $outputDir)) {
    New-Item -Path $outputDir -ItemType Directory -Force | Out-Null
}

# Determine the PAC CLI command (if a custom path is provided, use that; otherwise, assume "pac" is in PATH)
# param(
#     [Parameter(Mandatory=$false)]
#     [string]$PacCliPath
# )
# $pacCommand = if ($PacCliPath -and (Test-Path $PacCliPath)) { $PacCliPath } else { "pac" }
$pacCommand = "pac"
#region Functions

function Get-AdminList {
    try {
        Write-Information "Executing: pac admin list" -InformationAction Continue
        $result = & $pacCommand admin list
        $outputFile = Join-Path -Path $outputDir -ChildPath "admin_list.txt"
        $result | Out-File -FilePath $outputFile -Encoding UTF8
        Write-Information "Admin list exported to: $outputFile" -InformationAction Continue
    }
    catch {
        Write-Warning "Failed to execute 'pac admin list'. Error: $($_.Exception.Message)"
    }
}

function Get-ServicePrincipalList {
    try {
        Write-Information "Executing: pac admin list-service-principal" -InformationAction Continue
        $result = & $pacCommand admin list-service-principal
        $outputFile = Join-Path -Path $outputDir -ChildPath "service_principal_list.txt"
        $result | Out-File -FilePath $outputFile -Encoding UTF8
        Write-Information "Service Principal list exported to: $outputFile" -InformationAction Continue
    }
    catch {
        Write-Warning "Failed to execute 'pac admin list-service-principal'. Error: $($_.Exception.Message)"
    }
}

function Get-AdminStatus {
    try {
        Write-Information "Executing: pac admin status" -InformationAction Continue
        $result = & $pacCommand admin status
        $outputFile = Join-Path -Path $outputDir -ChildPath "admin_status.txt"
        $result | Out-File -FilePath $outputFile -Encoding UTF8
        Write-Information "Admin status exported to: $outputFile" -InformationAction Continue
    }
    catch {
        Write-Warning "Failed to execute 'pac admin status'. Error: $($_.Exception.Message)"
    }
}

function Get-EnvironmentList {
    try {
        Write-Information "Executing: pac env list" -InformationAction Continue
        $result = & $pacCommand env list
        $outputFile = Join-Path -Path $outputDir -ChildPath "environment_list.txt"
        $result | Out-File -FilePath $outputFile -Encoding UTF8
        Write-Information "Environment list exported to: $outputFile" -InformationAction Continue
    }
    catch {
        Write-Warning "Failed to execute 'pac env list'. Error: $($_.Exception.Message)"
    }
}

# Optional: List Dataverse applications from AppSource.
function Get-ApplicationList {
    try {
        Write-Information "Executing: pac application list" -InformationAction Continue
        $result = & $pacCommand application list
        $outputFile = Join-Path -Path $outputDir -ChildPath "application_list.txt"
        $result | Out-File -FilePath $outputFile -Encoding UTF8
        Write-Information "Application list exported to: $outputFile" -InformationAction Continue
    }
    catch {
        Write-Warning "Failed to execute 'pac application list'. Error: $($_.Exception.Message)"
    }
}

#endregion

#region Main Execution
Get-AdminList
Get-ServicePrincipalList
Get-AdminStatus
Get-EnvironmentList
Get-ApplicationList
#endregion
