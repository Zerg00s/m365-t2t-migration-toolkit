# ================================================
# PowerShell Script: Power Automate Flows Inventory
# Requirements:
#   - Microsoft Power Platform PowerShell Modules
#   - Admin Access to Power Platform Environments
#   - Output CSV with Flow Name, Environment, Owner, Type, Status, and more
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

# Fetch all Power Platform environments
Write-Host "Fetching Power Platform environments..." -ForegroundColor Cyan
try {
    $environments = Get-AdminPowerAppEnvironment -ErrorAction Stop
} catch {
    Write-Error "Failed to retrieve environments: $($_.Exception.Message)"
    exit 1
}

if (-not $environments) {
    Write-Host "No environments found or insufficient permissions." -ForegroundColor Red
    exit 1
}

# Prepare an array to collect flows inventory
$flowInventory = @()

# Loop through each environment to collect flows
foreach ($env in $environments) {
    Write-Host "Processing Environment: $($env.DisplayName) ($($env.EnvironmentName))" -ForegroundColor Yellow
    
    try {
        # Get flows for the current environment
        $flows = Get-AdminFlow -EnvironmentName $env.EnvironmentName -ErrorAction Stop
        
        foreach ($flow in $flows) {
            $flowInventory += [PSCustomObject]@{
                Enabled             = $flow.Enabled
                State               = $flow.Internal.properties.state
                DisplayName         = $flow.DisplayName
                FlowName            = $flow.FlowName
                FlowId              = $flow.Name 
                Owner               = $flow.Creator.UserPrincipalName
                CreatedTime         = $flow.CreatedTime
                CreatedBy           = $flow.CreatedBy
                LastModifiedTime    = $flow.LastModifiedTime
                LastModifiedBy      = $flow.Internal.properties.lastModifiedBy
                Template            = $flow.Internal.properties.templateName
                Creator             = $flow.Internal.properties.creator.userId
                Connections         = $flow.Internal.properties.connectionReferences
                Trigger             = $flow.Internal.properties.trigger
                Actions             = $flow.Internal.properties.actions
                Definition          = $flow.Internal.properties.definition
                ReferencedResources = $flow.Internal.properties.referencedResources
                DefinitionSummary   = $flow.Internal.properties.definitionSummary
                Environment         = $env.DisplayName
                EnvironmentName     = $env.EnvironmentName
                ClientData          = $flow.Internal.properties.clientData
                FlowFailureAlert    = $flow.Internal.properties.flowFailureAlertSubscribed
                JSON                = $flow | ConvertTo-Json -Depth 10
            }
        }
    } catch {
        Write-Warning "Failed to retrieve flows for environment '$($env.DisplayName)': $($_.Exception.Message)"
    }
}

# If no flows were found, log and exit
if ($flowInventory.Count -eq 0) {
    Write-Host "No flows found across the environments." -ForegroundColor Red
    exit 1
}

# Export the flows inventory to a timestamped CSV file
$outputFile = "PowerAutomate_Flows_Inventory_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
try {
    $flowInventory | Export-Csv -Path $outputFile -NoTypeInformation -Encoding UTF8 -ErrorAction Stop
    Write-Host "Flows exported successfully to: $outputFile" -ForegroundColor Green
} catch {
    Write-Error "Failed to export flows to CSV: $($_.Exception.Message)"
    exit 1
}

Write-Host "Script completed successfully." -ForegroundColor Green
