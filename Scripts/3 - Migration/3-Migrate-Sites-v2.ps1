# ======================================================================================= #
#                                  VARIABLES
# ======================================================================================= #
$MigrationLogsPath = "C:\Migration\Scripts\MigrationLogger\Migration Logs\SharePoint Sites\"
$ScriptLogsPath = "C:\Temp\Contoso Migration SharePoint Sites "
$ExcelFile = "C:\Migration\Scripts\1-PE\All SPO Sites Source.xlsx"
$RootSiteUrl = "https://fabrikam.sharepoint.com/"
$CentralizedCSVPath = "C:\Migration\Scripts\MigrationLogger\Migration Logs\MigrationResults.csv"
# ======================================================================================= #

# Load the reusable migration logger functions
. "C:\Migration\Scripts\MigrationLogger\MigrationLogger.ps1"

if (-not (Get-Module -Name ImportExcel -ListAvailable)) {
    Install-Module -Name ImportExcel -Scope CurrentUser -Force
}

Import-Module ImportExcel
Import-Module ShareGate


if (-not (Test-Path -Path "C:\Temp")) {
    New-Item -ItemType Directory -Path "C:\Temp"
}
$timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
Start-Transcript -Path $($ScriptLogsPath + $timestamp + ".txt") -NoClobber

$ErrorActionPreference = "Stop"

# Import data from Excel file
$rows = Import-Excel -Path $ExcelFile -WorksheetName "Sites"
$filteredRows = $rows | Where-Object { $_.'IsStandaloneSite' -eq "Yes" -and $_."Template" -notin @("RedirectSite#0", "RedirectSite#1", "APPCATALOG#0", "PWA#0") }
$filteredRows = $filteredRows | Where-Object { $_.'Target URL' -ne $RootSiteUrl -and  $_.'Target URL' -ne "" }


Write-Host "$($rows.Count) Total sites found" -ForegroundColor Cyan
Write-Host "$($filteredRows.Count) sites found" -ForegroundColor Yellow

$srcSite = Connect-Site -Url "https://Contoso-admin.sharepoint.com" -Browser # -DisableSSO
# svc-migration@contoso.onmicrosoft.com

$dstSite = Connect-Site -Url "https://fabrikam-admin.sharepoint.com" -Browser # -DisableSSO
# svc-migration@fabrikam.onmicrosoft.com

$copysettings = New-CopySettings -OnContentItemExists IncrementalUpdate

$mappings = New-MappingSettings
$mappings = Import-UserAndGroupMapping -MappingSettings $mappings -Path "C:\Migration\Scripts\1-PE\ShareGate Mappings\1_PE\PE-fabrikam-Premigration Mappings All Groups_2.sgum"


for ($i = 0; $i -lt $filteredRows.Count; $i++) {
    $row = $filteredRows[$i]
    $SiteTitle = $row.'Title'
    $SourceSiteUrl = $row.URL
    $TargetSiteUrl = $row.'Target URL'
   
    $TaskName = "$($i + 1) / $($FilteredRows.Count) | $($row.URL) | $($row.StorageUsageCurrentGB) GB " 
    $TaskNameTrimmed = $TaskName.Substring(0, [math]::Min($TaskName.Length, 200))
    Write-Host $TaskName -ForegroundColor Green

    $sourceSite = Connect-Site -Url $SourceSiteUrl -UseCredentialsFrom $srcSite
    $TargetSite = Connect-Site -Url $TargetSiteUrl -UseCredentialsFrom $dstSite

    $result = Copy-Site -Site $sourceSite -DestinationSite $TargetSite -Merge -Subsites  -CopySettings $copysettings -MappingSettings $mappings -TaskName $TaskNameTrimmed # -WhatIf #-NormalMode 
    
    # Log the migration results using the reusable function
    $MigrationLog = Write-MigrationLogFast -Result $result `
        -TaskName $TaskNameTrimmed `
        -TaskType "SharePoint Site" `
        -Source $row.URL `
        -Target $row.'Target URL' `
        -LogPath $MigrationLogsPath `
        -SizeGB $row.StorageUsageCurrentGB `
        -Files "N/A" `
        -CentralizedCSVPath $CentralizedCSVPath
    
    # Optionally show summary
    Show-MigrationSummary -MigrationResult $MigrationLog
   
}



Stop-Transcript