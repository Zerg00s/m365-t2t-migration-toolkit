# ===================================================================== #
#   Migrate MS Teams Tenant-To-Tenant
#    Source tenant: Contoso
#    Target tenant: fabrikam
# ===================================================================== #
#                                  VARIABLES
# ===================================================================== #
$SourceDomain = 'contoso'
$TargetDomain = 'fabrikam'
# $ScriptLogsPath = "C:\Temp\Contoso Migration SharePoint Sites"
$ExcelFile = "C:\Migration\Scripts\2-Contoso\Contoso Mapping File - SharePoint, Teams and M365 Groups.xlsx"
$ExcelWorksheetName = "Teams"
$ShareGateIdentityMappingFile = "C:\Migration\Scripts\2-Contoso\ShareGate Mappings\Contoso - Pre-migration ALL IDENTITIES - UserAndGroupMappings.sgum"
$Batch = "Batch 1"
# ===================================================================== #
Import-Module Sharegate
Import-Module ImportExcel

$ErrorActionPreference = 'Stop'

$mappings = New-MappingSettings

$mappings = Import-UserAndGroupMapping -MappingSettings $mappings -Path $ShareGateIdentityMappingFile
$copysettings = New-CopySettings -OnContentItemExists IncrementalUpdate 

$TeamsCopyOptions = New-TeamCopyOptions
$TeamsCopyOptions.IncludeFiles = $false

# $TeamsCopyOptions Default options
# IncludeMessages                                   : True
# IncludePlannerPlans                               : True
# IncludeFiles                                      : True <- Set it to $false if you need to limit number of versions and migrate files separately.
# IncludeTabs                                       : True
# IncludeApps                                       : True
# IncludeMembership                                 : True
# CopyPrivateChannelMembershipToPrivateTeamBehavior : DontAddUsers |  AddAllUsers < This parameter is only useful when migraiton private channels. If we copy entire team - this parameter is useless. So ignore it!
# PostedMessagesMigrationStartDate 

$sourceTeamsTenant = Connect-Tenant -Domain $SourceDomain -Browser -DisableSSO      # -DisableSSO Param is required when migrating Teams
$destinationTeamsTenant = Connect-Tenant -Domain $TargetDomain -Browser -DisableSSO # -DisableSSO Param is required when migrating Teams

# Import data from Excel file
$rows = Import-Excel -Path $ExcelFile -WorksheetName $ExcelWorksheetName

$filteredRows = $rows | Where-Object { $_.'Batch' -eq $Batch }

Write-Host "$($rows.Count) Total Teams found" -ForegroundColor Cyan
Write-Host "$($filteredRows.Count) Teams filtered" -ForegroundColor Yellow

$GroupIds = $filteredRows.'Groups Id'
$GroupIds = $GroupIds  # | select -First 3

# Copy multiple teams like so:
$AllTeams =  Get-Team -Tenant $sourceTeamsTenant -AllowMultiple 

$FilteredTeams = $AllTeams | Where-Object {$_.Id.ToString() -in $GroupIds}

$TaskName = "$($FilteredTeams.Count) Teams | $Batch | Contoso"
Write-Host $TaskName -foreground Yellow

# ℹ️ Note: This command might take several minutes to initialize. In ShareGate, the task might appear as canceled, but don't be fooled by it. Just wait.
$session = Copy-Team -Team $FilteredTeams -DestinationTenant $destinationTeamsTenant -CopyOptions $TeamsCopyOptions -TaskName $TaskName -NormalMode -MappingSettings $mappings      



