# Install-Module -Name PnP.PowerShell -Scope CurrentUser
# Import-Module PnP.PowerShell
# $tenant = "fabrikamshipping"
# $tenant = "gestioncontoso"
   
Connect-PnPOnline -Url "https://$tenant-admin.sharepoint.com" -UseWebLogin
 
#Get All OneDrive Sites
Get-PnPTenantSite -IncludeOneDriveSites -Filter "Url -like '-my.sharepoint.com/personal/'"

$CSVPath = "$tenant-OneDrive.csv" 

Get-PnPTenantSite -IncludeOneDriveSites -Filter "Url -like 'https://$tenant-my.sharepoint.com/personal/'" |
Select Title, URL, Owner, LastContentModifiedDate, StorageUsageCurrent, StorageQuota, Status, LocaleId, WebsCount |
Export-Csv -Path $CSVPath -NoTypeInformation


Connect-SPOService -Url "https://$tenant-admin.sharepoint.com"
$redirectSites = Get-SPOSite -Template  "REDIRECTSITE#0"

$AllSItes = Get-SPOSite -IncludePersonalSite:$true -Limit All
$AllSItes | Export-Csv -NoTypeInformation -Path "Sample.csv"
 