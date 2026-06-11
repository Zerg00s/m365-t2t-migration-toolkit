# ======================================================================================= #
#                                  VARIABLES
# ======================================================================================= #
$MigrationLogsPath = "C:\Migration\Scripts\MigrationLogger\Migration Logs\Team-Connected Sites\"
$ScriptLogsPath = "C:\Temp\Migrate Team-Connected Sites"

$ExcelFile = "C:\Migration\Scripts\2-Contoso\Contoso Mapping File - SharePoint, Teams and M365 Groups.xlsx"
$ExcelWorksheetName = "Team-Connected Sites"

$ShareGateIdentityMappingFile = "C:\Migration\Scripts\2-Contoso\ShareGate Mappings\Contoso - Pre-migration ALL IDENTITIES - UserAndGroupMappings.sgum"

$CentralizedCSVPath = "C:\Migration\Scripts\MigrationLogger\Migration Logs\Team-Connected Sites-MigrationResults.csv"
$MigrationTaskType = "Team-Connected Site"

# Load the reusable migration logger functions
. "C:\Migration\Scripts\2-Contoso\MigrationLogger\MigrationLogger.ps1"
# ======================================================================================= #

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
$rows = Import-Excel -Path $ExcelFile -WorksheetName $ExcelWorksheetName
$filteredRows = $rows | Where-Object { $_.Decision -ne "Do not migrate" }


Write-Host "$($rows.Count) Total sites found" -ForegroundColor Cyan
Write-Host "$($filteredRows.Count) sites found" -ForegroundColor Yellow

$srcSite = Connect-Site -Url "https://contoso-admin.sharepoint.com" -Browser # -DisableSSO
# svc-migration2@contoso.onmicrosoft.com

$dstSite = Connect-Site -Url "https://fabrikam-admin.sharepoint.com" -Browser # -DisableSSO
# svc-migration2@fabrikam.onmicrosoft.com

$copysettings = New-CopySettings -OnContentItemExists IncrementalUpdate

$mappings = New-MappingSettings
$mappings = Import-UserAndGroupMapping -MappingSettings $mappings -Path $ShareGateIdentityMappingFile

# Migration Stats
# - 7.6 TB
# - 693 sites
# - 3 M files

for ($i = 0; $i -lt $filteredRows.Count; $i++) {
    $row = $filteredRows[$i]
    $SiteTitle = $row.'Title'
    $SourceSiteUrl = $row.URL
    $TargetSiteUrl = $row.'Target URL'
    $Files = $row.Files
   
    $TaskName = "$($i + 1) / $($FilteredRows.Count) | $($row.URL) | $MigrationTaskType | $($Files.ToString("N0")) files | $($row.StorageUsageCurrentGB) GB " 
    $TaskNameTrimmed = $TaskName.Substring(0, [math]::Min($TaskName.Length, 200))
    Write-Host $TaskName -ForegroundColor Green

    $sourceSite = Connect-Site -Url $SourceSiteUrl -UseCredentialsFrom $srcSite
    $srcSite = $sourceSite

    $TargetSite = Connect-Site -Url $TargetSiteUrl -UseCredentialsFrom $dstSite
    $dstSite = $TargetSite

    $result = Copy-Site -Site  $sourceSite -DestinationSite $TargetSite -Merge -Subsites -CopySettings $copysettings -MappingSettings $mappings -TaskName $TaskNameTrimmed -NormalMode
    
    # Log the migration results using the reusable function
    $MigrationLog = Write-MigrationLogFast -Result $result `
        -TaskName $TaskNameTrimmed `
        -TaskType $MigrationTaskType `
        -Source $SourceSiteUrl `
        -Target $TargetSiteUrl `
        -LogPath $MigrationLogsPath `
        -SizeGB $row.StorageUsageCurrentGB `
        -Files $Files `
        -CentralizedCSVPath $CentralizedCSVPath
    
    # Optionally show summary
    Show-MigrationSummary -MigrationResult $MigrationLog   
}

Stop-Transcript