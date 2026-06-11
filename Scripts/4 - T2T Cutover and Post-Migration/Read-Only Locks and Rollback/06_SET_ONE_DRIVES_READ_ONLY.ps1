
Connect-SPOService -URL https://contoso-admin.sharepoint.com

$sites = Get-Clipboard

for($i=0;$i -lt $sites.count;$i++){
    $SiteURL = $sites[$i]
    Set-SPOSite -Identity $SiteURL -LockState "ReadOnly"
    Write-Host $SiteURL ReadOnly
}
 
