$ErrorActionPreference = 'Stop'

# Install-Module ImportExcel -Scope CurrentUser

$rows = Import-Excel -Path "C:\Migration\T2T Migration Waves\2025 T2T Waves\MappingsCompleted\Sites by priority.xlsx"


$FilteredRows = $rows | Where-Object { $_.Decision -ne "Do not migrate" -and $_.Teams -eq $false -and $_.'Microsoft 365 group' -eq $true }

Write-Host $FilteredRows.Count Groups


$srcSite = Connect-Site -Url "https://contoso.sharepoint.com" -Browser
# SCMigrationAccount1@Fabrikam.com

$dstSite = Connect-Site -Url "https://fabrikam.sharepoint.com" -Browser -DisableSSO
# SCMigrationAccount2@Fabrikam.ca


$copysettings = New-CopySettings -OnContentItemExists Overwrite 

$mappings = New-MappingSettings
$mappings = Import-UserAndGroupMapping -MappingSettings $mappings -Path "C:\Migration\T2T Migration Waves\2025 T2T Waves\MappingsCompleted\0_V5_CONSOLIDATED Mappings Pre Cutover.sgum"
$propertyTemplate = New-PropertyTemplate -VersionHistory:$false -VersionLimit 1 -AuthorsAndTimestamps -ContentApproval SameAsCurrent

for($i = 0; $i -lt $FilteredRows.Count; $i ++){



    # ============================================== #
    #             TODO: RUN THIS NEXT
    # ============================================== #



   $row = $FilteredRows[$i] 

   $TaskName = "$($i + 1) / $($FilteredRows.Count) | $($row.URL) | $($row.'Storage used (GB)') GB | PAGES ONLY " 
   
   $SourceSiteUrl = $row.URL
   $TargetSiteUrl = $row.'Target URL'


   Write-Host $TaskName $SourceSiteUrl -ForegroundColor Green

   $sourceSite = Connect-Site -Url $SourceSiteUrl -UseCredentialsFrom $srcSite
   $TargetSite = Connect-Site -Url $TargetSiteUrl -UseCredentialsFrom $dstSite
   
   # Copy-Site -Site $sourceSite -DestinationSite $TargetSite -Merge -Subsites  -CopySettings $copysettings -MappingSettings $mappings -VersionLimit 1 -NormalMode -TaskName $TaskName
   
   $srcList = Get-List -Site $sourceSite -Name "Site Pages"
   $dstList = Get-List -Site $TargetSite -Name "Site Pages"

   Copy-Content -SourceList $srcList -DestinationList $dstList -TaskName $TaskName -CopySettings $copysettings -NormalMode -MappingSettings $mappings -Template $propertyTemplate



}




