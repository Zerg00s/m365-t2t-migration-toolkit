$ErrorActionPreference = 'Stop'
# Allow Custom Scripts on all target sites
Connect-SPOService -Url https://contoso-admin.sharepoint.com

# SHAREPOINT
Set-SPOSite "https://contoso.sharepoint.com/sites/TeamSite" -DenyAddAndCustomizePages 1
Set-SPOSite "https://contoso.sharepoint.com/sites/operations-globalhr" -DenyAddAndCustomizePages 1
Set-SPOSite "https://contoso.sharepoint.com/sites/sales-GlobalHR" -DenyAddAndCustomizePages 1

