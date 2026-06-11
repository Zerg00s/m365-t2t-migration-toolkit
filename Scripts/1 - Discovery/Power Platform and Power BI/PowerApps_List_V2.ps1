# ================================================
# PowerShell Script: Power Apps Inventory
# Requirements:
#   - Microsoft Power Platform PowerShell Module
#   - Admin Access to Power Platform Environments
#   - Output CSV with App Name, Environment, Owner, Type, Status
# ================================================

# Install Microsoft.PowerPlatform module if not installed
# Install-Module -Name Microsoft.PowerApps.Administration.PowerShell -Force
# Install-Module -Name Microsoft.PowerApps.PowerShell -Force

# Import modules
Import-Module Microsoft.PowerApps.Administration.PowerShell
Import-Module Microsoft.PowerApps.PowerShell

# Authenticate (interactive login)
Write-Host "Logging into Power Platform..." -ForegroundColor Cyan
Add-PowerAppsAccount

# Fetch all environments
Write-Host "Fetching Power Platform environments..." -ForegroundColor Cyan
$environments = Get-AdminPowerAppEnvironment

if (-not $environments) {
    Write-Host "No environments found or insufficient permissions." -ForegroundColor Red
    exit
}

# Prepare an array to collect apps info
$appInventory = @()

# Loop through environments to collect Apps
foreach ($env in $environments) {
    Write-Host "Processing Environment: $($env.DisplayName) ($($env.EnvironmentName))" -ForegroundColor Yellow

    try {
        # Get Apps in Environment
        $apps = Get-AdminPowerApp -EnvironmentName $env.EnvironmentName

        foreach ($app in $apps) {
            $appDetails = [PSCustomObject]@{
                AppName          = $app.DisplayName
                AppID            = $app.AppName
                Environment      = $env.DisplayName
                EnvironmentName  = $env.EnvironmentName
                Owner            = $app.Owner.DisplayName
                #OwnerEmail       = $app.Owner.Email
                CreatedTime      = $app.CreatedTime
                LastModifiedTime = $app.LastModifiedTime
                #AppType          = $app.AppType # Canvas, ModelDriven, Portal, etc.
                #Status           = if ($app.IsDeleted) { "Deleted" } else { "Active" }
                #SharingType      = $app.SharingType
            }
            $appInventory += $appDetails
        }

    } catch {
        Write-Warning "Failed to retrieve apps for environment $($env.DisplayName): $_"
    }
}

# Export to CSV
$outputFile = "PowerApps_Inventory_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
$appInventory | Export-Csv -Path $outputFile -NoTypeInformation -Encoding UTF8

Write-Host "Inventory export completed. File saved to: $outputFile" -ForegroundColor Green
