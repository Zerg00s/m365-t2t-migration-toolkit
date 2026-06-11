Import-Module Sharegate

# ============================================= #
#              Load mapping file 
# ============================================= #


$csvFile =   "C:\Migration\SharePoint-OneDrive-Teams-Migration Mapping.csv"
$rows = Import-Csv $csvFile 

$SourceTenant = Connect-Site -Url "https://fabrikamshipping-admin.sharepoint.com/" -Browser
$TargetTenant = Connect-Site -Url "https://gestioncontoso-admin.sharepoint.com/" -Browser

$i = 0
foreach ($row in $rows) {
    $i++
    Write-Host "$i / $($rows.Count)"
    if($row.Decision -ne "Migrate" -and $row.Decision -ne "Merge" ) {
        Write-Host Skipping because $row.Decision -ForegroundColor Yellow
        continue;
    }

    if($row.Notes -match "Target user unlicensed") {
        Write-Host Skipping because Target user unlicensed -ForegroundColor Cyan
        continue;
    }  

    if($row.'Target Email' -eq "" -or $row.'Target Email' -eq $null) {
        Write-Host Skipping because Target URL is missing -ForegroundColor Red
        continue;
    }          
     Add-SiteCollectionAdministrator -CentralAdmin $SourceTenant.Site -SiteUrl  $row.'Source Site URL'
     Add-SiteCollectionAdministrator -CentralAdmin $TargetTenant.Site -SiteUrl $row.'Target Site URL' 
    
}