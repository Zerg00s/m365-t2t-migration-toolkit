Connect-PnPOnline -Url https://contoso-admin.sharepoint.com

$rows = Import-Excel -path "C:\Migration\Scripts\PowerShell\Migration Mapping.xlsx"

for($i = 1; $i -lt $rows.Count; $i++){
    $row = $rows[$i]
    # $SiteURL = $row.'Source URL'
    # $TargetURL = $row.'Target URL'
    $SiteURL = $row.'Target URL'
    $SiteURL = $SiteURL.TrimEnd('/')
    If($SiteTitle -eq "" -or $SiteTitle -eq $null){
        Write-Host Duplicate Site $SiteURL -ForegroundColor Yellow
        continue
    }
        
    Add-PnPHubSiteAssociation -Site $SiteURL -HubSite "https://contoso.sharepoint.com"
    Write-Host  $SiteURL Associated with the hub -ForegroundColor Green

}




