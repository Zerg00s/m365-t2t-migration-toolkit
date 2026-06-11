$ErrorActionPreference = "Stop"

# Read Sharegate's Permission Matrix report for the site
$rows = Import-Excel "Permissions matrix report.xlsx"

# Save-Module -Name SharePointPnPPowerShell2016 -Path "C:\trash\"

# Import PnP PowerShell module
Import-Module (Get-ChildItem -Path "C:\trash\SharePointPnPPowerShell2016\3.29.2101.0\SharePointPnPPowerShell2016.psd1").FullName -DisableNameChecking

$Credentials = Get-Credential

Connect-PnPOnline -url http://sharepoint-server/ -Credentials $Credentials

# TODO: Check the list of site colleciton administrators. 
# These might need to be removed too.

# TODO: Break inheritance for specific Lists libraries. 
# This will make sure these libraries are still accessible to the users

