# ======================================== #
#     RUN On SATURDAY, at 9 PM
# ======================================== #

$ErrorActionPreference = 'Stop'

# Install-Module ImportExcel -Scope CurrentUser

$rows = Import-Excel -Path "C:\Migration\T2T Migration Waves\2025 T2T Waves\MappingsCompleted\Sites by priority.xlsx"


$FilteredRows = $rows | Where-Object { $_.Decision -ne "Do not migrate" -and $_.Teams -eq $false -and $_.'Microsoft 365 group' -eq $true }

Write-Host $FilteredRows.Count Groups



$srcSite = Connect-Site -Url "https://contoso.sharepoint.com" -Browser
# SCMigrationAccount1@Fabrikam.com


$dstSite = Connect-Site -Url "https://fabrikam.sharepoint.com" -Browser -DisableSSO
# SCMigrationAccount2@Fabrikam.ca



$copysettings = New-CopySettings -OnContentItemExists IncrementalUpdate 

$mappings = New-MappingSettings
$mappings = Import-UserAndGroupMapping -MappingSettings $mappings -Path "C:\Migration\T2T Migration Waves\2025 T2T Waves\MappingsCompleted\0_V5_CONSOLIDATED Mappings Pre Cutover.sgum"

# Uncomment to migrate after a specific date:
# it still crawls through all the folders so there is not a big gain in speed.
# You would have to add a date variable:
# $startDate = [DateTime]::ParseExact("01-01-2012", "MM-dd-yyyy", $null)
# $propertyTemplate = New-PropertyTemplate -VersionHistory:$false -VersionLimit 1 -AuthorsAndTimestamps -ContentApproval SameAsCurrent -From $startDate
$propertyTemplate = New-PropertyTemplate -VersionHistory:$false -VersionLimit 1 -AuthorsAndTimestamps -ContentApproval SameAsCurrent

for($i = 100; $i -lt $FilteredRows.Count; $i ++){
   $row = $FilteredRows[$i] 

   $TaskName = "$($i + 1) / $($FilteredRows.Count) | $($row.URL) | $($row.'Storage used (GB)') GB | Documents Incremental " 
   Write-Host $TaskName -ForegroundColor Green

   $SourceSiteUrl = $row.URL
   $TargetSiteUrl = $row.'Target URL'

   $sourceSite = Connect-Site -Url $SourceSiteUrl -UseCredentialsFrom $srcSite
   $TargetSite = Connect-Site -Url $TargetSiteUrl -UseCredentialsFrom $dstSite
   
   # TODO: UNCOMMENT TO MIGRATE MORE STUFF
   # Copy-Site -Site $sourceSite -DestinationSite $TargetSite -Merge -Subsites  -CopySettings $copysettings -MappingSettings $mappings -VersionLimit 1 -NormalMode -TaskName $TaskName

   $srcList = Get-List -Site $sourceSite -Name "Documents"
   $dstList = Get-List -Site $TargetSite -Name "Documents"

   Copy-Content -SourceList $srcList -DestinationList $dstList -TaskName $TaskName -CopySettings $copysettings -NormalMode -MappingSettings $mappings -Template $propertyTemplate

   # PAGES
   $TaskName = "$($i + 1) / $($FilteredRows.Count) | $($row.URL) | $($row.'Storage used (GB)') GB | PAGES Incremental " 
   $srcListPAGES = Get-List -Site $sourceSite -Name "Site Pages"
   $dstListPAGES = Get-List -Site $TargetSite -Name "Site Pages"

   # TODO: UNCOMMENT to speed up the migration:
   Copy-Content -SourceList $srcListPAGES -DestinationList $dstListPAGES -TaskName $TaskName -CopySettings $copysettings -NormalMode -MappingSettings $mappings -Template $propertyTemplate



}




