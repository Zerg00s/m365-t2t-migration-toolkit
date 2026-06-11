# ===================================================================== #
#   Migrate MS Teams Tenant-To-Tenant
# ===================================================================== #
#                                  VARIABLES
# ===================================================================== #
$ErrorActionPreference = "Stop"

# Enable transcription to log output to a file
$logFilePath = "Logs\ProvisioningLog_$(Get-Date -Format 'yyyyMMdd_HHmmss').txt"
Start-Transcript -Path $logFilePath  -NoClobber

$SourceDomain = 'contoso'
$TargetDomain = 'fabrikam'

$ExcelFile = ".\Contoso-ObjectMasterList.xlsx"
$ExcelWorksheetName = "Contoso-SharePoint Sites"
$ShareGateIdentityMappingFile = "C:\Migration\PowerShell Scripts\Generated_ShareGate_Mapping.sgum"
# $Batch = "Pilot" 
# $Batch = "Teams 1" # Approximately 500.000 files and 500 GB of data
# $Batch = "Teams 2" # Approximately 100.000 files and 270 GB of data. 10 channels
$Batch = "Teams 4" # Approximately 150 Teams
# ===================================================================== #
Import-Module ShareGate
# Save-Module ImportExcel -Path "C:\Migration\PowerShell Scripts\Modules\"
Add-Type -Path "C:\Migration\PowerShell Scripts\Modules\ImportExcel\7.8.10\EPPlus.dll"
Import-module "C:\Migration\PowerShell Scripts\Modules\ImportExcel\7.8.10\ImportExcel.psm1"

$ErrorActionPreference = 'Stop'

$mappings = New-MappingSettings
$mappings = Import-UserAndGroupMapping -MappingSettings $mappings -Path $ShareGateIdentityMappingFile

$TeamsCopyOptions = New-TeamCopyOptions
$TeamsCopyOptions.IncludeFiles = $true
$TeamsCopyOptions.IncludeMembership = $true

# $TeamsCopyOptions Default options
# IncludeMessages                                   : True
# IncludePlannerPlans                               : True
# IncludeFiles                                      : True <- Set it to $false if you need to limit number of versions and migrate files separately.
# IncludeTabs                                       : True
# IncludeApps                                       : True
# IncludeMembership                                 : True
# CopyPrivateChannelMembershipToPrivateTeamBehavior : DontAddUsers |  AddAllUsers < This parameter is only useful when migraiton private channels. If we copy entire team - this parameter is useless. So ignore it!
# PostedMessagesMigrationStartDate 

$sourceTeamsTenant = Connect-Tenant -Domain $SourceDomain      -Browser -DisableSSO # -DisableSSO Param is required when migrating Teams
$destinationTeamsTenant = Connect-Tenant -Domain $TargetDomain -Browser -DisableSSO # -DisableSSO Param is required when migrating Teams

# Import data from Excel file
$rows = Import-Excel -Path $ExcelFile -WorksheetName $ExcelWorksheetName

$filteredRows = $rows | Where-Object { $_.'Batch' -eq $Batch }

Write-Host "$($rows.Count) Total Teams found" -ForegroundColor Cyan
Write-Host "$($filteredRows.Count) Teams filtered" -ForegroundColor Yellow

$GroupIds = $filteredRows.GroupId
$GroupIds = $GroupIds  

# Copy multiple Teams:
$AllTeams = Get-Team -Tenant $sourceTeamsTenant -AllowMultiple 

$FilteredTeams = $AllTeams | Where-Object {$_.Id.ToString() -in $GroupIds}

$TaskName = "$($FilteredTeams.Count) Teams | $Batch "
Write-Host $TaskName -foreground Yellow

Copy-Team -Team $FilteredTeams -DestinationTenant $destinationTeamsTenant -CopyOptions $TeamsCopyOptions -TaskName $TaskName -NormalMode -MappingSettings $mappings      

Stop-Transcript