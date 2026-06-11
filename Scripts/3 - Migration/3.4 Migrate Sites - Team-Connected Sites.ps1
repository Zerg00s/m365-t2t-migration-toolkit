# ======================================================================================= #
#                                  VARIABLES
# ======================================================================================= #
$ErrorActionPreference = "Stop"

$ScriptLogsPath = "Logs"
$ExcelFile = ".\Contoso-ObjectMasterList.xlsx" 
$ExcelWorksheetName = "Contoso-SharePoint Sites"
$VersionLimit = 1

# ======================================================================================= #
if (-not (Get-Module -Name ImportExcel -ListAvailable)) {
    # Install-Module -Name ImportExcel -Scope CurrentUser -Force
}

Import-Module ShareGate
# Save-Module ImportExcel -Path "C:\Migration\PowerShell Scripts\Modules\"
Add-Type -Path "C:\Migration\PowerShell Scripts\Modules\ImportExcel\7.8.10\EPPlus.dll"
Import-module "C:\Migration\PowerShell Scripts\Modules\ImportExcel\7.8.10\ImportExcel.psm1"


if (-not (Test-Path -Path "C:\Temp")) {
    New-Item -ItemType Directory -Path "C:\Temp"
}
$timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
Start-Transcript -Path $($ScriptLogsPath + $timestamp + ".txt") -NoClobber

# Import data from Excel file
$rows = Import-Excel -Path $ExcelFile -WorksheetName $ExcelWorksheetName

$filteredRows = $rows | Where-Object { $_.'Batch' -eq "Team Sites 1" -or $_.'Batch' -eq "Team Sites 2" -or $_.'Batch' -eq "Team Sites 3" -or $_.'Batch' -eq "Team Sites 4" }
$filteredRows = $filteredRows | Where-Object {$_.'Migration Scope' -eq 'Yes'}
# $filteredRows = $rows | Where-Object { $_.'Batch' -eq "Team Sites 2" }
# $filteredRows = $rows | Where-Object { $_.'Batch' -eq "Team Sites 3" }
# $filteredRows = $rows | Where-Object { $_.'Batch' -eq "Team Sites 4" }

$filteredRows = $filteredRows | Select-Object -Skip 370 -First 15
# $filteredRows = $filteredRows | Select-Object -Skip 385
Write-Host "$($rows.Count) Total sites found" -ForegroundColor Cyan
Write-Host "$($filteredRows.Count) sites found" -ForegroundColor Yellow

$srcSite = Connect-Site -Url "https://contoso-admin.sharepoint.com" -Browser # -DisableSSO

$dstSite = Connect-Site -Url "https://fabrikam-admin.sharepoint.com" -Browser -DisableSSO

$CopySettings = New-CopySettings -OnContentItemExists IncrementalUpdate

$mappings = New-MappingSettings
$mappings = Import-UserAndGroupMapping -MappingSettings $mappings -Path ".\Updated_ShareGate_Mapping_6_Feb.sgum"

for ($i = 0; $i -lt $filteredRows.Count; $i++) {
    $row = $filteredRows[$i]
    $SourceSiteUrl = $row.URL
    $TargetSiteUrl = $row.'Final Target URL'
   
    $TaskName = "$($i + 1) / $($FilteredRows.Count) | $($row.URL) | $($row.StorageUsageCurrentGB) GB | $($row.Files) Files | Team Sites 1"
    $TaskNameTrimmed = $TaskName.Substring(0, [math]::Min($TaskName.Length, 200))    

    $sourceSite = Connect-Site -Url $SourceSiteUrl -UseCredentialsFrom $srcSite
    $TargetSite = Connect-Site -Url $TargetSiteUrl -UseCredentialsFrom $dstSite

    if($row.'Migrate all file versions' -eq "Yes"){
        $VersionLimitForCurrentMigration = 10000
    }else{
        $VersionLimitForCurrentMigration = $VersionLimit
    }

    Write-Host $TaskName "| Versions: $VersionLimitForCurrentMigration" -ForegroundColor Green

    Copy-Site -Site $sourceSite -DestinationSite $TargetSite -Merge -Subsites -CopySettings $CopySettings -MappingSettings $mappings -TaskName $TaskNameTrimmed -NormalMode -VersionLimit $VersionLimit # -WhatIf # 
    
    
}

Stop-Transcript