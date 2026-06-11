# ================================================
# PowerShell Script: Power Platform Environment Inventory
# Requirements:
#   - Microsoft Power Platform PowerShell Modules
#   - Admin Access to Power Platform Environments
#   - Output CSV with Environment, Virtual Connectors, DLP Policies, and Connections

# ================================================

# Install required modules if they are not already installed
# try {
#     Install-Module -Name Microsoft.PowerApps.Administration.PowerShell -Force -AllowClobber -ErrorAction Stop
#     Install-Module -Name Microsoft.PowerApps.PowerShell -Force -AllowClobber -ErrorAction Stop
# } catch {
#     Write-Error "Failed to install required modules: $($_.Exception.Message)"
#     exit 1
# }

# Import the modules
try {
    Import-Module Microsoft.PowerApps.Administration.PowerShell -ErrorAction Stop
    Import-Module Microsoft.PowerApps.PowerShell -ErrorAction Stop
} catch {
    Write-Error "Failed to import required modules: $($_.Exception.Message)"
    exit 1
}

# Authenticate to Power Platform (interactive login)
Write-Host "Logging into Power Platform..." -ForegroundColor Cyan
try {
    Add-PowerAppsAccount -ErrorAction Stop
} catch {
    Write-Error "Authentication failed: $($_.Exception.Message)"
    exit 1
}
    
    try {
        # Get Virtual 
        Write-Host "virtual connectors" -ForegroundColor Red
        $virtualConnectors = Get-AdminVirtualConnectors 
        $outputFile = "PowerPlatform_Environment_virtualConnectors_$(Get-Date -Format 'yyyyMMdd_HHmmss').json"
        $virtualConnectors | ConvertTo-Json -Depth 3 | Set-Content -Path $outputFile -Encoding utf8

        # Get DLP Policies
        Write-Host "dlp policies" -ForegroundColor Red
        $dlpPolicies = Get-DlpPolicy 
        $outputFile = "PowerPlatform_Environment_dlpPolicies_$(Get-Date -Format 'yyyyMMdd_HHmmss').json"
        $dlpPolicies | ConvertTo-Json -Depth 3 | Set-Content -Path $outputFile -Encoding utf8


        # Get Power App Connections
        Write-Host "connections" -ForegroundColor Red
        $connections = Get-AdminPowerAppConnection 
        $outputFile = "PowerPlatform_Environment_connections_$(Get-Date -Format 'yyyyMMdd_HHmmss').json"
        $connections | ConvertTo-Json -Depth 3 | Set-Content -Path $outputFile -Encoding utf8

        $outputFile = "PowerPlatform_Environment_licenses_$(Get-Date -Format 'yyyyMMdd_HHmmss').json"
        Get-AdminPowerAppLicenses -OutputFilePath $outputFile


    } catch {
        Write-Warning "Failed to retrieve data ': $($_.Exception.Message)"
    }

Write-Host "Script completed successfully." -ForegroundColor Green
