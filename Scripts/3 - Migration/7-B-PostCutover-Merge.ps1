Import-Module Sharegate

# ============================================= #
#              Load mapping file 
# ============================================= #

# ============================================= #
#             MERGE Migration
# ============================================= #

$mappings = New-MappingSettings
$mappings = Import-UserAndGroupMapping -MappingSettings $mappings -Path "C:\Migration\MappingFile-Post-Cutover.sgum"
If ($FullMigration){ 
    $copysettings = New-CopySettings -OnContentItemExists Overwrite  
}else{     
    $copysettings = New-CopySettings -OnContentItemExists IncrementalUpdate 
} 


$csvFile = "C:\Migration\SharePoint-OneDrive-Teams-Migration Mapping.csv"
$rows = Import-Csv $csvFile 

$SourceTenant = Connect-Site -Url "https://fabrikamshipping-admin.sharepoint.com/" -Browser
$TargetTenant = Connect-Site -Url "https://gestioncontoso-admin.sharepoint.com/" -Browser

Set-Variable sourceSite, targetSite, sourceList, targetList

# Filter rows before the for loop
$filteredRows = $rows | Where-Object {
    $_.Decision -eq "Merge" -and
    $_.Notes -notmatch "Target user unlicensed" -and
    $_.'Target Email' -ne "" -and
    $_.'Target Email' -ne $null
}

for ($i = 0; $i -lt $filteredRows.Count; $i++) {
    $row = $filteredRows[$i]
    Write-Host "$($i + 1) / $($filteredRows.Count)"
  
    Clear-Variable sourceSite
    Clear-Variable targetSite
    Clear-Variable sourceList
    Clear-Variable targetList
    $sourceSite = Connect-Site -Url $row.'Source Site URL' -UseCredentialsFrom $SourceTenant
    $targetSite = Connect-Site -Url $row.'Target Site URL' -UseCredentialsFrom $TargetTenant
    $sourceList = Get-List -Site $sourceSite -Name "Documents"
    $targetList = Get-List -Site $targetSite -Name "Documents"

    $TaskName = "$($row.Title) | $targetSite"
    Write-Host Migrating $TaskName -ForegroundColor Green
    Copy-Content -SourceList $sourceList -DestinationList $targetList -MappingSettings $mappings -TaskName $TaskName -NormalMode  -CopySettings $copysettings 
}
