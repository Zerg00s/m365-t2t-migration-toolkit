$ErrorActionPreference = 'Stop'

# Install-Module ImportExcel -Scope CurrentUser

$rows = Import-Excel -Path "C:\T2T Migration Waves\2025 T2T Waves\MappingsCompleted\Teams Mapping with Priorities.xlsx"

$FilteredRows = $rows | Where-Object { $_.Batch -ne "" -and $_.Batch -ne $null }

Write-Host $FilteredRows.Count Teams


$srcSite = Connect-Site -Url "https://contoso.sharepoint.com" -Browser
# SCMigrationAccount1@Fabrikam.com


$dstSite = Connect-Site -Url "https://fabrikam.sharepoint.com" -Browser -DisableSSO
# SCMigrationAccount2@Fabrikam.ca


$copysettings = New-CopySettings -OnContentItemExists IncrementalUpdate

$mappings = New-MappingSettings
$mappings = Import-UserAndGroupMapping -MappingSettings $mappings -Path "C:\T2T Migration Waves\2025 T2T Waves\MappingsCompleted\0_V4_CONSOLIDATED Mappings Pre Cutover.sgum"

# Uncomment to migrate after a specific date:
# it still crawls through all the folders so there is not a big gain in speed.
# You would have to add a date variable:
# $startDate = [DateTime]::ParseExact("01-01-2012", "MM-dd-yyyy", $null)
# $propertyTemplate = New-PropertyTemplate -VersionHistory:$false -VersionLimit 1 -AuthorsAndTimestamps -ContentApproval SameAsCurrent -From $startDate
$propertyTemplate = New-PropertyTemplate -VersionHistory:$false -VersionLimit 1 -AuthorsAndTimestamps -ContentApproval SameAsCurrent

for($i = 68; $i -lt $FilteredRows.Count; $i ++){
   $row = $FilteredRows[$i]    

   $TaskName = "$($i + 1) / $($FilteredRows.Count) | Documents |  $($row.'Target URL') Team Delta " 

   $SourceSiteUrl = $row.'Source URL'
   $TargetSiteUrl = $row.'Target URL'

   if($TargetSiteUrl -eq "https://fabrikam.sharepoint.com/sites/contoso-Outils-Testsetcommunications"){
    continue
   }


   Write-Host "$TaskName $SourceSiteUrl "-ForegroundColor Green

   if($TargetSiteUrl -eq "https://fabrikam.sharepoint.com/sites/contoso-Outils-Testsetcommunications"){
    continue
   }

   $sourceSite = Connect-Site -Url $SourceSiteUrl -UseCredentialsFrom $srcSite
   $TargetSite = Connect-Site -Url $TargetSiteUrl -UseCredentialsFrom $dstSite

   $srcList = Get-List -Site $sourceSite -Name "Documents"
   $dstList = Get-List -Site $TargetSite -Name "Documents"

   # TODO: UNCOMMENT TO MIGRATE MORE STUFF
   # Copy-Content -SourceList $srcList -DestinationList $dstList -TaskName $TaskName -CopySettings $copysettings -NormalMode -MappingSettings $mappings -Template $propertyTemplate


   $TaskName = "$($i + 1) / $($FilteredRows.Count) | Documents |  $($row.'Target URL') Documents Delta " 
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




