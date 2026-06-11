# ======================================== #
#          SECOND (NOT STARTED)
# ======================================== #


$ErrorActionPreference = 'Stop'


$rows = Import-Excel -Path "C:\Migration\T2T Migration Waves\2025 T2T Waves\Teams Mapping with Priorities.xlsx" -WorksheetName "Source and Target Sites Mapping"


$FilteredRows = $rows | Where-Object {  $_.Url -ne $null -and $_.Url -ne "" -and $_.'Target Url' -ne $null -and $_.'Target Url' -ne "" }

Write-Host $FilteredRows.Count Sites


$srcSite = Connect-Site -Url "https://contoso.sharepoint.com" -Browser
# SCMigrationAccount1@Fabrikam.com

$dstSite = Connect-Site -Url "https://fabrikam.sharepoint.com" -Browser -DisableSSO
# SCMigrationAccount2@Fabrikam.ca

$copysettings = New-CopySettings -OnContentItemExists IncrementalUpdate 

$mappings = New-MappingSettings
$mappings = Import-UserAndGroupMapping -MappingSettings $mappings -Path "C:\Migration\T2T Migration Waves\2025 T2T Waves\MappingsCompleted\0_V5_CONSOLIDATED Mappings Pre Cutover.sgum"
$propertyTemplate = New-PropertyTemplate -VersionHistory:$false -VersionLimit 1 -AuthorsAndTimestamps -ContentApproval SameAsCurrent

for($i = 0; $i -lt $FilteredRows.Count; $i ++){
   $row = $FilteredRows[$i] 

   $TaskName = "$($i + 1) / $($FilteredRows.Count) | $($row.URL) | $($row.StorageUsageCurrent) Storage | Channel " 
   Write-Host $TaskName -ForegroundColor Green

   $SourceSiteUrl = $row.URL
   $TargetSiteUrl = $row.'Target URL'

   $sourceSite = Connect-Site -Url $SourceSiteUrl -UseCredentialsFrom $srcSite
   $TargetSite = Connect-Site -Url $TargetSiteUrl -UseCredentialsFrom $dstSite
   
   # Copy-Site -Site $sourceSite -DestinationSite $TargetSite -Merge -Subsites  -CopySettings $copysettings -MappingSettings $mappings -VersionLimit 1 -NormalMode -TaskName $TaskName

   $srcList = Get-List -Site $sourceSite -Name "Documents"
   $dstList = Get-List -Site $TargetSite -Name "Documents"

   # TODO: UNCOMMENT to speed up the migration:
   # Copy-Content -SourceList $srcList -DestinationList $dstList -TaskName $TaskName -CopySettings $copysettings -NormalMode -MappingSettings $mappings -Template $propertyTemplate

   Copy-Site -Site $sourceSite -DestinationSite $TargetSite -Merge -Subsites  -CopySettings $copysettings -MappingSettings $mappings -VersionLimit 1 -NormalMode -TaskName $TaskName


}





# $FilteredRows.URL | clip