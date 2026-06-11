# Install prerequisites
# Check if the modules are installed, and install them if they are not
if (-not (Get-Module -ListAvailable -Name Microsoft.PowerApps.Administration.PowerShell)) {
    Install-Module -Name Microsoft.PowerApps.Administration.PowerShell -Scope CurrentUser -Force
}

if (-not (Get-Module -ListAvailable -Name Microsoft.PowerApps.PowerShell)) {
    Install-Module -Name Microsoft.PowerApps.PowerShell -AllowClobber -Scope CurrentUser -Force
}

# Sign in
Add-PowerAppsAccount

$Environments = Get-AdminPowerAppEnvironment
$Environments | Format-Table
$Environments | Export-Csv -Path '.\Environments.csv'


$PowerApps = Get-AdminPowerApp 
$PowerApps | Format-Table
$PowerApps | Export-Csv -Path '.\Power Apps.csv'

$Flows = Get-AdminFlow
Write-host $($Flows.count) Flows found

# Export all flows to the CSV file
$Flows  | Export-Csv -Path '.\Flows.csv'

# Export a list of assigned user licenses
Get-AdminPowerAppLicenses -OutputFilePath 'PowerApps Licenses.csv'
