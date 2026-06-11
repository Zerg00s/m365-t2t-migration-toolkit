Connect-SPOService -Url https://contoso-admin.sharepoint.com

$rows = Import-Excel -path "C:\Migration\Scripts\PowerShell\Migration Mapping.xlsx"

$SiteOwner = "admin@contoso.com"


for($i = 2; $i -lt $rows.Count; $i++){
    $row = $rows[$i]
    # $SiteURL = $row.'Source URL'
    # $TargetURL = $row.'Target URL'
    $SiteURL = $row.'Target URL'
    $SiteURL = $SiteURL.TrimEnd('/')
    $SiteTitle = $row.'Target Site Title'
    If($SiteTitle -eq "" -or $SiteTitle -eq $null){
        Write-Host Duplicate Site $SiteURL -ForegroundColor Yellow
        continue
    }
    New-SPOSite -Url $SiteURL -Owner $SiteOwner -Template "SITEPAGEPUBLISHING#0" -Title $SiteTitle -TimeZoneId 13 -StorageQuota 250000
    Write-Host  $SiteURL Created -ForegroundColor Green


}




