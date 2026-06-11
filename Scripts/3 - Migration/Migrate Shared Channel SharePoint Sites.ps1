# =========================================== #
#   MIGRATE SHAREPOINT FILES
#    FOR SHARED CHANNELS ONLY
#   Use the primary DM accounts
# =========================================== #
$ErrorActionPreference = 'Stop'

# Install-Module ImportExcel -Scope CurrentUser

$rows = Import-Excel -Path "C:\T2T Migration Waves\2025 T2T Waves\MappingsCompleted\PV Source Teams - Shared Channels.xlsx"


$FilteredRows = $rows # | Where-Object { $_.Decision -ne "Do not migrate" -and $_.Teams -eq $false -and $_.'Microsoft 365 group' -eq $false }

Write-Host $FilteredRows.Count Sites


$srcSite = Connect-Site -Url "https://contoso.sharepoint.com" -Browser
# admin@fabrikam.com


$dstSite = Connect-Site -Url "https://fabrikam.sharepoint.com" -Browser -DisableSSO
# admin@fabrikam.onmicrosoft.com

$copysettings = New-CopySettings -OnContentItemExists IncrementalUpdate

$mappings = New-MappingSettings
$mappings = Import-UserAndGroupMapping -MappingSettings $mappings -Path "C:\T2T Migration Waves\2025 T2T Waves\MappingsCompleted\0_V3_CONSOLIDATED Mappings Pre Cutover.sgum"


for($i = 0; $i -lt $FilteredRows.Count; $i ++){
   $row = $FilteredRows[$i] 

   $TaskName = "$($i + 1) / $($FilteredRows.Count) | $($row.'Source URL') | Shared Channel | Incremental" 
   Write-Host $TaskName -ForegroundColor Green

   $SourceSiteUrl = $row.'Source URL'
   $TargetSiteUrl = $row.'Target URL'

   $sourceSite = Connect-Site -Url $SourceSiteUrl -UseCredentialsFrom $srcSite
   $TargetSite = Connect-Site -Url $TargetSiteUrl -UseCredentialsFrom $dstSite
   
   Copy-Site -Site $sourceSite -DestinationSite $TargetSite -Merge -Subsites  -CopySettings $copysettings -MappingSettings $mappings -VersionLimit 1 -NormalMode -TaskName $TaskName

}

