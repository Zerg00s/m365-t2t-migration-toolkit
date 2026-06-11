
# ======================================================================================= #
#                                  ABOUT THIS SCRIPT
# ======================================================================================= #
# Script to migrate folders from one SharePoint site to another SharePoint site
# using ShareGate PowerShell module.
# ======================================================================================= #
#                                  VARIABLES
# ======================================================================================= #

# TODO: Remove
Set-Location "C:\trash\sp-migration-scripts\3_Migration Scripts\SharePoint\Low-level migrations - ShareGate"

$ExcelFile = ".\Folders.xlsx"
$ExcelWorksheetName = "Folders"
$ScriptLogsPath = ".\Logs\"
# ======================================================================================= #

if (-not (Get-Module -Name ImportExcel -ListAvailable)) {
    Install-Module -Name ImportExcel -Scope CurrentUser -Force
}

Import-Module ImportExcel
Import-Module ShareGate


if (-not (Test-Path -Path $ScriptLogsPath)) {
    New-Item -ItemType Directory -Path $ScriptLogsPath
}

$timestamp = Get-Date -Format "yyyy-MM-dd-HH-mm-ss"
Start-Transcript -Path $($ScriptLogsPath + $timestamp + ".txt") -NoClobber

$ErrorActionPreference = "Stop"

# Import data from Excel file
$rows = Import-Excel -Path $ExcelFile -WorksheetName $ExcelWorksheetName
$filteredRows = @($rows | where-Object { $_.'Migrate' -ne "No" })

Write-Host "$($rows.Count) Total rows found" -ForegroundColor Cyan
Write-Host "$($filteredRows.Count) filtered" -ForegroundColor Yellow

$firstRow = $filteredRows[0]

$mypassword = ConvertTo-SecureString 'LitMemGu3' -AsPlainText -Force

$srcSite = Connect-Site -Url $firstRow.'Site URL' -Username "super\administrator" -Password $mypassword


$dstSite = Connect-Site -Url "https://fabrikam-admin.sharepoint.com" -Browser # -DisableSSO

$copysettings = New-CopySettings -OnContentItemExists Overwrite 

$mappings = New-MappingSettings
$mappings = Import-UserAndGroupMapping -MappingSettings $mappings -Path $ShareGateIdentityMappingFile

$propertyTemplate = New-PropertyTemplate -AuthorsAndTimestamps -ContentApproval SameAsCurrent

for ($i = 0; $i -lt $filteredRows.Count; $i++) {
    $row = $filteredRows[$i]
    $SiteTitle = $row.'Title'
    $SourceSiteUrl = $row.URL
    $TargetSiteUrl = $row.'Target URL Lookup'

    if($row.Template -eq "RedirectSite#0" -or $row.Template -eq "RedirectSite#1"){
        continue
    }
   
    $TaskName = "$($i + 1) / $($FilteredRows.Count) | $($row.URL) | $($row.StorageUsageCurrentGB) GB " 
    $TaskNameTrimmed = $TaskName.Substring(0, [math]::Min($TaskName.Length, 200))
    Write-Host $TaskName -ForegroundColor Green

    $sourceSite = Connect-Site -Url $SourceSiteUrl -UseCredentialsFrom $srcSite
    $srcSite = $sourceSite
    
    $TargetSite = Connect-Site -Url $TargetSiteUrl -UseCredentialsFrom $dstSite
    $dstSite = $TargetSite

    $srcList = Get-List -Site $sourceSite -Name "Site Pages"
    $dstList = Get-List -Site $TargetSite -Name "Site Pages"

    $result =  Copy-Content -SourceList $srcList -DestinationList $dstList -TaskName $TaskNameTrimmed -CopySettings $copysettings -NormalMode -MappingSettings $mappings -Template $propertyTemplate
    
    
   
}



Stop-Transcript