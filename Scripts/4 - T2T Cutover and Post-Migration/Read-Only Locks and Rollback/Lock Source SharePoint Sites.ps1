# Install-Module Microsoft.Online.SharePoint.PowerShell -Scope CurrentUser

Connect-SPOService -URL "https://contoso-admin.sharepoint.com"
 
$SiteRows = Import-Excel "XXX"
$FilteredSites = Where-Object {$_.XXXXXXXXXXXX -eq "XXXXXXXXXXX"}

for($i = 0;$i -lt $FilteredSites.Count; $i++ ){
    $FilteredSite = $FilteredSites[$i]
    $SiteURL = $FilteredSite.XXXXXXXX
    Write-Host "$($i+1) / $($FilteredSites.Count) - $($FilteredSite.'XXXXX' )" -ForegroundColor Green
    	
    Set-SPOSite -Identity $SiteURL -LockState "Lock"


}