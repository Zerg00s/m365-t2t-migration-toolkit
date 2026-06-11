Connect-SPOService -Url https://xxx-admin.sharepoint.com

#Disable "Add Shortcut to OneDrive"
Set-SPOTenant -DisableAddShortCutsToOneDrive $True