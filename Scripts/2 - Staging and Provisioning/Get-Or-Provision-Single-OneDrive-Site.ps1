Import-Module ShareGate
$ErrorActionPreference = "Stop"

$tenant = Connect-Site -Url "https://gestioncontoso-admin.sharepoint.com" -Browser

Get-OneDriveUrl -Tenant $tenant -Email marivick.nacionales@gestioncontoso.onmicrosoft.com -ProvisionIfRequired






