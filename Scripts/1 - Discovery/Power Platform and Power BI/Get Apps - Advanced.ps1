# Import required modules
Import-Module ImportExcel
Import-Module Microsoft.PowerApps.Administration.PowerShell
Import-Module Microsoft.PowerApps.PowerShell

# Connect to Power Platform
Add-PowerAppsAccount

# Get all environments with detailed information
$ppEnvironments = Get-AdminPowerAppEnvironment

# Create a mapping of environment GUIDs to display names
$environmentNames = @{}
foreach ($env in $ppEnvironments) {
    $environmentNames[$env.EnvironmentName] = $env.DisplayName
}

# Set the file path for the Excel output
$ExcelPath = ".\PowerAppsDetails_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsx"

# Get all Power Apps
$Apps = Get-AdminPowerApp

# Create empty arrays to store data for each sheet
$appGeneralInfo = @()
$connectorDetails = @()
$roleAssignments = @()
$appComponents = @()
$sharePointFormApps = @()
$appEndpointInfo = @()

# Process each Power App
ForEach ($App in $Apps) {
    try {
        # Get detailed app information
        $AppInfo = Get-AdminPowerApp -AppName $App.AppName -EnvironmentName $App.EnvironmentName
        
        # Extract properties
        $properties = $AppInfo.Internal.properties
        
        # Get clean environment name
        $cleanEnvironmentName = if ($environmentNames.ContainsKey($App.EnvironmentName)) {
            $environmentNames[$App.EnvironmentName]
        } else {
            $App.EnvironmentName
        }
        
        # General app information
        $appData = [PSCustomObject]@{
            "App Name" = $App.DisplayName
            "App Id" = $App.AppName
            "Environment ID" = $App.EnvironmentName
            "Environment" = $cleanEnvironmentName
            "Environment Type" = if ($properties.environment.type) { 
                $properties.environment.type 
            } elseif ($ppEnvironments | Where-Object { $_.EnvironmentName -eq $App.EnvironmentName } | Select-Object -ExpandProperty EnvironmentType) { 
                ($ppEnvironments | Where-Object { $_.EnvironmentName -eq $App.EnvironmentName } | Select-Object -ExpandProperty EnvironmentType)
            } else { 
                "N/A" 
            }
            "Environment Location" = if ($properties.environment.location) { 
                $properties.environment.location 
            } elseif ($ppEnvironments | Where-Object { $_.EnvironmentName -eq $App.EnvironmentName } | Select-Object -ExpandProperty Location) { 
                ($ppEnvironments | Where-Object { $_.EnvironmentName -eq $App.EnvironmentName } | Select-Object -ExpandProperty Location)
            } else { 
                "N/A" 
            }
            "App Type" = $properties.appType
            "App Version" = $properties.appVersion
            "Created Time" = $properties.createdTime
            "Last Modified Time" = $properties.lastModifiedTime
            "Owner" = $properties.owner.email
            "Owner ID" = $properties.owner.id
            "Owner Type" = $properties.owner.type
            "Is Canvas App" = $(if ($properties.appType -eq "CanvasApp") { $true } else { $false })
            "Is Model-driven App" = $(if ($properties.appType -eq "ModelApp") { $true } else { $false })
            "Is Component Library" = $(if ($properties.isComponentLibrary) { $true } else { $false })
            "Created By" = $properties.createdBy.displayName
            "Created By Email" = $properties.createdBy.email
            "Last Modified By" = $properties.lastModifiedBy.displayName
            "Last Modified By Email" = $properties.lastModifiedBy.email
            "Shared Groups Count" = $properties.sharedGroupsCount
            "Shared Users Count" = $properties.sharedUsersCount
            "Shared With Others" = $(if ($properties.userShared) { $true } else { $false })
            "Is AppSource App" = $(if ($properties.isAppSourceApp) { $true } else { $false })
            "Solution Name" = $properties.solutionName
            "State" = $properties.state
            "App Play URL" = $properties.appPlayUri
            "App Play Embedded URL" = $properties.appPlayEmbeddedUri
            "Is Featured App" = $properties.isFeaturedApp
            "Is Hero App" = $properties.isHeroApp
            "Bypass Consent" = $properties.bypassConsent
            "ALM Mode" = $properties.almMode
            "Performance Optimization Enabled" = $properties.performanceOptimizationEnabled
            "Uses Premium API" = $properties.usesPremiumApi
            "Uses Only Grandfathered Premium APIs" = $properties.usesOnlyGrandfatheredPremiumApis
            "Uses Custom API" = $properties.usesCustomApi
            "Uses On-Premise Gateway" = $properties.usesOnPremiseGateway
            "Is Customizable" = $properties.isCustomizable
            "Copilot Features Enabled" = $(
                $copilotFeatures = @()
                if ($properties.chatPaneCopilotEnabled -eq $true) { $copilotFeatures += "Chat Pane" }
                if ($properties.draftingCopilotEnabled -eq $true) { $copilotFeatures += "Drafting" }
                if ($properties.canvasGalleryFilteringCopilotEnabled -eq $true) { $copilotFeatures += "Gallery Filtering" }
                if ($copilotFeatures.Count -gt 0) { $copilotFeatures -join ", " } else { "None" }
            )
        }
        
        $appGeneralInfo += $appData
        
        # Process connection references, connections, and datasources to gather all connector information
        # First, check connectionReferences (commonly used in newer app structures)
        if ($properties.connectionReferences) {
            Write-Verbose "Processing connectionReferences for app: $($App.DisplayName)"
            
            foreach ($connectorId in $properties.connectionReferences.PSObject.Properties.Name) {
                $connector = $properties.connectionReferences.$connectorId
                
                # Get connector name, with fallbacks for different property structures
                $connectorName = if ($connector.displayName) { 
                    $connector.displayName 
                } elseif ($connector.apiName) { 
                    $connector.apiName 
                } elseif ($connectorId -match '\/(?<name>[^\/]+)$') { 
                    $Matches['name'] -replace '\..+$', '' 
                } else { 
                    "Unknown" 
                }
                
                $connectionData = [PSCustomObject]@{
                    "App Name" = $App.DisplayName
                    "App Id" = $App.AppName
                    "Environment ID" = $App.EnvironmentName
                    "Environment" = $cleanEnvironmentName
                    "Connection Id" = $connectorId
                    "Connection Name" = $connectorName
                    "Connection Type" = if ($connector.connectionReferenceLogicalName) { "Connection Reference" } else { "Standard" }
                    "Connector Name" = $connectorName
                    "Connector Id" = $connectorId
                    "API Id" = if ($connector.id) { $connector.id } else { "N/A" }
                    "Is On-Premises" = if ($null -ne $connector.isOnPremiseConnection) { $connector.isOnPremiseConnection } else { "Unknown" }
                    "Source" = "ConnectionReferences"
                }
                
                $connectorDetails += $connectionData
                Write-Verbose "Added connector: $connectorName"
            }
        }
        
        # Next, check regular connections (used in some app structures)
        if ($properties.connections) {
            Write-Verbose "Processing connections for app: $($App.DisplayName)"
            
            foreach ($connection in $properties.connections) {
                # Extract connection details, handling different possible structures
                $connectionId = if ($connection.id) { $connection.id } else { "Unknown" }
                $connectionName = if ($connection.displayName) { $connection.displayName } else { "Unknown" }
                
                # Handle different object structures
                $connectionRef = if ($connection.connectionRef) { $connection.connectionRef } else { $connection }
                
                $connectorName = if ($connectionRef.displayName) { 
                    $connectionRef.displayName 
                } elseif ($connectionRef.apiName) { 
                    $connectionRef.apiName 
                } else { 
                    "Unknown" 
                }
                
                $connectionData = [PSCustomObject]@{
                    "App Name" = $App.DisplayName
                    "App Id" = $App.AppName
                    "Environment ID" = $App.EnvironmentName
                    "Environment" = $cleanEnvironmentName
                    "Connection Id" = $connectionId
                    "Connection Name" = $connectionName
                    "Connection Type" = if ($connectionRef.type) { $connectionRef.type } else { "Standard" }
                    "Connector Name" = $connectorName
                    "Connector Id" = if ($connectionRef.id) { $connectionRef.id } else { "N/A" }
                    "API Id" = if ($connectionRef.apiId) { $connectionRef.apiId } else { "N/A" }
                    "Is On-Premises" = if ($null -ne $connectionRef.isOnPremiseConnection) { $connectionRef.isOnPremiseConnection } else { "Unknown" }
                    "Source" = "Connections"
                }
                
                $connectorDetails += $connectionData
                Write-Verbose "Added connector: $connectorName"
            }
        }
        
        # Process dataSources (another way connections are sometimes stored)
        if ($properties.dataSources) {
            Write-Verbose "Processing dataSources for app: $($App.DisplayName)"
            
            # DataSources can be an array or an object with properties
            if ($properties.dataSources -is [System.Management.Automation.PSObject]) {
                $properties.dataSources.PSObject.Properties | ForEach-Object {
                    $dsName = $_.Name
                    $dsValue = $_.Value
                    
                    $datasourceData = [PSCustomObject]@{
                        "App Name" = $App.DisplayName
                        "App Id" = $App.AppName
                        "Environment ID" = $App.EnvironmentName
                        "Environment" = $cleanEnvironmentName
                        "Connection Id" = "N/A"
                        "Connection Name" = $dsName
                        "Connection Type" = "DataSource"
                        "Connector Name" = $dsName
                        "Connector Id" = "N/A"
                        "API Id" = "N/A"
                        "Is On-Premises" = "Unknown"
                        "Source" = "DataSources"
                    }
                    
                    $connectorDetails += $datasourceData
                    Write-Verbose "Added datasource: $dsName"
                }
            } else {
                foreach ($dataSource in $properties.dataSources) {
                    # Handle if it's a complex object or a simple string/value
                    if ($dataSource -is [System.Management.Automation.PSCustomObject]) {
                        $dsName = if ($dataSource.name) { $dataSource.name } else { "Unknown" }
                        $dsType = if ($dataSource.type) { $dataSource.type } else { "DataSource" }
                    } else {
                        $dsName = $dataSource.ToString()
                        $dsType = "DataSource"
                    }
                    
                    $datasourceData = [PSCustomObject]@{
                        "App Name" = $App.DisplayName
                        "App Id" = $App.AppName
                        "Environment ID" = $App.EnvironmentName
                        "Environment" = $cleanEnvironmentName
                        "Connection Id" = "N/A"
                        "Connection Name" = $dsName
                        "Connection Type" = $dsType
                        "Connector Name" = $dsName
                        "Connector Id" = "N/A"
                        "API Id" = "N/A"
                        "Is On-Premises" = "Unknown"
                        "Source" = "DataSources"
                    }
                    
                    $connectorDetails += $datasourceData
                    Write-Verbose "Added datasource: $dsName"
                }
            }
        }
        
        # Try to infer connectors from app definition if we still have no connectors
        # For SharePoint form apps, add SharePoint as a connector
        if ($properties.embeddedApp -and $properties.embeddedApp.type -eq "SharepointFormApp") {
            $connectorData = [PSCustomObject]@{
                "App Name" = $App.DisplayName
                "App Id" = $App.AppName
                "Environment ID" = $App.EnvironmentName
                "Environment" = $cleanEnvironmentName
                "Connection Id" = "Inferred"
                "Connection Name" = "SharePoint"
                "Connection Type" = "Inferred-SharePointForm"
                "Connector Name" = "SharePoint"
                "Connector Id" = "N/A"
                "API Id" = "N/A"
                "Is On-Premises" = "No"
                "Source" = "Inferred from SharePoint Form"
            }
            
            $connectorDetails += $connectorData
            Write-Verbose "Added inferred SharePoint connector for form app"
        }
        
        # If we have no connectors yet, try to extract from raw properties for inspection
        if ($connectorDetails.Count -eq 0) {
            Write-Warning "No connectors found using standard methods for app: $($App.DisplayName). Trying raw property inspection."
            
            # Convert the properties to JSON to inspect all properties
            $propJson = $properties | ConvertTo-Json -Depth 10
            
            # Look for common connector patterns in the JSON
            if ($propJson -match 'SharePoint|Dataverse|SQL|Excel|OneDrive|Twitter|Dynamics|Outlook|Office') {
                foreach ($match in ($propJson | Select-String -Pattern 'SharePoint|Dataverse|SQL|Excel|OneDrive|Twitter|Dynamics|Outlook|Office' -AllMatches).Matches) {
                    $connectorData = [PSCustomObject]@{
                        "App Name" = $App.DisplayName
                        "App Id" = $App.AppName
                        "Environment ID" = $App.EnvironmentName
                        "Environment" = $cleanEnvironmentName
                        "Connection Id" = "Pattern-Match"
                        "Connection Name" = $match.Value
                        "Connection Type" = "Pattern-Match"
                        "Connector Name" = $match.Value
                        "Connector Id" = "N/A"
                        "API Id" = "N/A"
                        "Is On-Premises" = "Unknown"
                        "Source" = "Pattern Match"
                    }
                    
                    $connectorDetails += $connectorData
                    Write-Verbose "Added pattern-matched connector: $($match.Value)"
                }
            }
        }
        
        # Process SharePoint form app details if available
        if ($properties.embeddedApp) {
            # Create basic SharePoint form app info
            $formAppData = [PSCustomObject]@{
                "App Name" = $App.DisplayName
                "App Id" = $App.AppName
                "Environment ID" = $App.EnvironmentName
                "Environment" = $cleanEnvironmentName
                "Is SharePoint Form" = $true
                "Form Type" = $properties.embeddedApp.type
                "Site URL" = $properties.embeddedApp.siteId
                "List ID" = $properties.embeddedApp.listId
                "List URL" = $properties.embeddedApp.listUrl
                "Screen Width" = $properties.embeddedApp.screenWidth
                "Screen Height" = $properties.embeddedApp.screenHeight
            }
            
            # Add to a separate collection for SharePoint form apps
            $sharePointFormApps += $formAppData
        }
        else {
            # Add a dummy record to indicate it's not a SharePoint form app
            $formAppData = [PSCustomObject]@{
                "App Name" = $App.DisplayName
                "App Id" = $App.AppName
                "Environment ID" = $App.EnvironmentName
                "Environment" = $cleanEnvironmentName
                "Is SharePoint Form" = $false
                "Form Type" = "N/A"
                "Site URL" = "N/A"
                "List ID" = "N/A"
                "List URL" = "N/A"
                "Screen Width" = "N/A"
                "Screen Height" = "N/A"
            }
            
            $sharePointFormApps += $formAppData
        }
        
        # Process app components if available
        if ($properties.appComponents) {
            foreach ($component in $properties.appComponents) {
                $componentData = [PSCustomObject]@{
                    "App Name" = $App.DisplayName
                    "App Id" = $App.AppName
                    "Environment ID" = $App.EnvironmentName
                    "Environment" = $cleanEnvironmentName
                    "Component Type" = if ($component.type) { $component.type } else { "Unknown" }
                    "Component Name" = if ($component.name) { $component.name } else { "Unknown" }
                    "Component ID" = if ($component.id) { $component.id } else { "Unknown" }
                }
                
                $appComponents += $componentData
            }
        }
    }
    catch {
        Write-Warning "Error processing app $($App.DisplayName): $_"
    }
}

# Find apps using Dataverse connector
$dataverseConnectorNames = @("Dataverse", "Common Data Service", "CDS", "Microsoft Dataverse")
$appsUsingDataverse = @()

foreach ($app in $appGeneralInfo) {
    $appId = $app."App Id"
    $appConnectors = $connectorDetails | Where-Object { $_."App Id" -eq $appId } | Select-Object -ExpandProperty "Connector Name"
    
    $usesDataverse = $false
    foreach ($connectorName in $appConnectors) {
        if ($dataverseConnectorNames -contains $connectorName) {
            $usesDataverse = $true
            break
        }
    }
    
    # Add "Uses Dataverse" property to each app in appGeneralInfo
    $app | Add-Member -NotePropertyName "Uses Dataverse" -NotePropertyValue $usesDataverse -Force
    
    if ($usesDataverse) {
        $appsUsingDataverse += $appId
    }
}

# Export to Excel with multiple sheets
$appGeneralInfo | Export-Excel -Path $ExcelPath -WorksheetName "General App Info" -AutoSize -TableName "AppInfo" -TableStyle Medium2

if ($connectorDetails.Count -gt 0) {
    $connectorDetails | Export-Excel -Path $ExcelPath -WorksheetName "Connector Details" -AutoSize -TableName "ConnectorInfo" -TableStyle Medium2
}

if ($roleAssignments.Count -gt 0) {
    $roleAssignments | Export-Excel -Path $ExcelPath -WorksheetName "Role Assignments" -AutoSize -TableName "RoleInfo" -TableStyle Medium2
}

if ($appComponents.Count -gt 0) {
    $appComponents | Export-Excel -Path $ExcelPath -WorksheetName "App Components" -AutoSize -TableName "ComponentInfo" -TableStyle Medium2
}

if ($sharePointFormApps.Count -gt 0) {
    $sharePointFormApps | Export-Excel -Path $ExcelPath -WorksheetName "SharePoint Form Apps" -AutoSize -TableName "FormAppInfo" -TableStyle Medium2
}

if ($appEndpointInfo.Count -gt 0) {
    $appEndpointInfo | Export-Excel -Path $ExcelPath -WorksheetName "App Endpoints" -AutoSize -TableName "EndpointInfo" -TableStyle Medium2
}

# Create a summary sheet
$summary = [PSCustomObject]@{
    "Total Apps" = $appGeneralInfo.Count
    "Canvas Apps" = ($appGeneralInfo | Where-Object { $_."Is Canvas App" -eq $true }).Count
    "Model-driven Apps" = ($appGeneralInfo | Where-Object { $_."Is Model-driven App" -eq $true }).Count
    "Component Libraries" = ($appGeneralInfo | Where-Object { $_."Is Component Library" -eq $true }).Count
    "SharePoint Form Apps" = ($sharePointFormApps | Where-Object { $_."Is SharePoint Form" -eq $true }).Count
    "Unique Connectors Used" = ($connectorDetails | Select-Object "Connector Name" -Unique).Count
    "Apps Using Dataverse" = $appsUsingDataverse.Count
    "Apps Using Premium APIs" = ($appGeneralInfo | Where-Object { $_."Uses Premium API" -eq $true }).Count
    "Apps Using On-Premise Gateway" = ($appGeneralInfo | Where-Object { $_."Uses On-Premise Gateway" -eq $true }).Count
    "Apps Using Custom APIs" = ($appGeneralInfo | Where-Object { $_."Uses Custom API" -eq $true }).Count
    "Shared With Users/Groups" = ($appGeneralInfo | Where-Object { $_."Shared With Others" -eq $true }).Count
    "Total Role Assignments" = $roleAssignments.Count
    "Total App Components" = $appComponents.Count
    "Report Generated" = Get-Date
}

$summary | Export-Excel -Path $ExcelPath -WorksheetName "Summary" -AutoSize -TableName "SummaryInfo" -TableStyle Medium2

# Create Environments Summary sheet
$environments = $appGeneralInfo | Select-Object -ExpandProperty "Environment ID" -Unique

$environmentSummary = @()

foreach ($envId in $environments) {
    # Get clean environment name
    $cleanEnvironmentName = if ($environmentNames.ContainsKey($envId)) {
        $environmentNames[$envId]
    } else {
        $envId
    }
    
    # Get apps for this environment
    $envApps = $appGeneralInfo | Where-Object { $_."Environment ID" -eq $envId }
    $envAppIds = $envApps | Select-Object -ExpandProperty "App Id"
    
    # Get canvas and model apps counts
    $envCanvasApps = $envApps | Where-Object { $_."Is Canvas App" -eq $true }
    $envModelApps = $envApps | Where-Object { $_."Is Model-driven App" -eq $true }
    $envComponentLibraries = $envApps | Where-Object { $_."Is Component Library" -eq $true }
    
    # Get connectors used in this environment
    $envConnectors = $connectorDetails | Where-Object { $envAppIds -contains $_."App Id" } | Select-Object "Connector Name" -Unique
    
    # Get dataverse apps for this environment
    $envDataverseApps = $envApps | Where-Object { $_."Uses Dataverse" -eq $true }
    
    # Get role assignments for this environment
    $envRoles = $roleAssignments | Where-Object { $envAppIds -contains $_."App Id" }
    
    # Get components for this environment
    $envComponents = $appComponents | Where-Object { $envAppIds -contains $_."App Id" }
    
    # Get additional environment details from Power Platform Admin API
    $envDetails = $ppEnvironments | Where-Object { $_.EnvironmentName -eq $envId }
    
    # Create summary object for this environment
    $envSummaryObj = [PSCustomObject]@{
        "Environment ID" = $envId
        "Environment" = $cleanEnvironmentName
        "Type" = if ($envDetails) { $envDetails.EnvironmentType } else { "N/A" }
        "Region" = if ($envDetails) { $envDetails.Location } else { "N/A" }
        "Created Time" = if ($envDetails) { $envDetails.CreatedTime } else { "N/A" }
        "Created By" = if ($envDetails) { $envDetails.CreatedBy.DisplayName } else { "N/A" }
        "Total Apps" = $envApps.Count
        "Canvas Apps" = $envCanvasApps.Count
        "Model-driven Apps" = $envModelApps.Count
        "Component Libraries" = $envComponentLibraries.Count
        "Unique Connectors Used" = $envConnectors.Count
        "Apps Using Dataverse" = $envDataverseApps.Count
        "Total Role Assignments" = $envRoles.Count
        "Total App Components" = $envComponents.Count
        "IsDefault" = if ($envDetails) { $envDetails.IsDefault } else { $false }
        "Database Type" = if ($envDetails -and $envDetails.Properties.linkedEnvironmentMetadata) { 
            $envDetails.Properties.linkedEnvironmentMetadata.instanceType 
        } else { 
            "None" 
        }
    }
    
    $environmentSummary += $envSummaryObj
}

# Export environment summary to Excel
$environmentSummary | Export-Excel -Path $ExcelPath -WorksheetName "Environments Summary" -AutoSize -TableName "EnvironmentsSummary" -TableStyle Medium2

# Add a sheet with all connectors used in the tenant, including count of apps using each
$allConnectors = $connectorDetails | Group-Object "Connector Name" | ForEach-Object {
    # Get the connector name
    $connectorName = $_.Name
    
    # Skip entries with blank or null connector names
    if ([string]::IsNullOrEmpty($connectorName)) {
        return
    }
    
    # Get all unique app IDs that use this connector
    $appIds = $_.Group | Select-Object -ExpandProperty "App Id" -Unique
    
    # Count canvas, model apps and component libraries
    $canvasCount = 0
    $modelCount = 0
    $componentCount = 0
    $formAppCount = 0
    
    foreach ($appId in $appIds) {
        $app = $appGeneralInfo | Where-Object { $_."App Id" -eq $appId } | Select-Object -First 1
        if ($app) {
            if ($app."Is Canvas App" -eq $true) { $canvasCount++ }
            if ($app."Is Model-driven App" -eq $true) { $modelCount++ }
            if ($app."Is Component Library" -eq $true) { $componentCount++ }
            
            # Check if it's a SharePoint form app
            $formApp = $sharePointFormApps | Where-Object { $_."App Id" -eq $appId -and $_."Is SharePoint Form" -eq $true } | Select-Object -First 1
            if ($formApp) { $formAppCount++ }
        }
    }
    
    # Determine API tier based on available information
    $apiTier = "Standard"  # Default value
    
    # Check if any connection in this group is marked as premium
    foreach ($conn in $_.Group) {
        if ($conn.Connection -and $conn.Connection -match "Premium") {
            $apiTier = "Premium"
            break
        }
    }
    
    $apiTiersStr = $apiTier
    
    # Similarly, we'll handle Actions the same way since they aren't defined earlier
    $actionsStr = "None"
    
    # Count how many use on-premises connections
    $onPremisesCount = ($_.Group | Where-Object { $_."Is On-Premises" -eq $true }).Count
    
    # Create the connector summary object
    [PSCustomObject]@{
        "Connector Name" = $connectorName
        "App Count" = $appIds.Count
        "Canvas Apps Count" = $canvasCount
        "Model-driven Apps Count" = $modelCount
        "Component Libraries Count" = $componentCount
        "SharePoint Form Apps Count" = $formAppCount
        "API Tier" = $apiTiersStr
        "Actions Used" = $actionsStr
        "On-Premises Connection Count" = $onPremisesCount
        "Is Standard" = if ($apiTier -eq "Standard") { "Yes" } else { "No" }
        "Is Premium" = if ($apiTier -eq "Premium") { "Yes" } else { "No" }
    }
} | Where-Object { $_ -ne $null } | Sort-Object "App Count" -Descending

if ($allConnectors.Count -gt 0) {
    $allConnectors | Export-Excel -Path $ExcelPath -WorksheetName "All Connectors" -AutoSize -TableName "AllConnectors" -TableStyle Medium2
} else {
    # Create a dummy record to avoid empty sheet error
    [PSCustomObject]@{
        "Connector Name" = "No connectors found"
        "App Count" = 0
        "Canvas Apps Count" = 0
        "Model-driven Apps Count" = 0
        "Component Libraries Count" = 0
        "SharePoint Form Apps Count" = 0
        "API Tier" = "N/A"
        "Actions Used" = "N/A"
        "On-Premises Connection Count" = 0
        "Is Standard" = "N/A"
        "Is Premium" = "N/A"
    } | Export-Excel -Path $ExcelPath -WorksheetName "All Connectors" -AutoSize -TableName "AllConnectors" -TableStyle Medium2
}

# Create a dedicated Dataverse apps sheet
if ($appsUsingDataverse.Count -gt 0) {
    $dataverseAppsDetails = $appGeneralInfo | Where-Object { $appsUsingDataverse -contains $_."App Id" }
    $dataverseAppsDetails | Export-Excel -Path $ExcelPath -WorksheetName "Dataverse Apps" -AutoSize -TableName "DataverseAppsInfo" -TableStyle Medium2
}

# Create a user access report - group by user
$userAccessReport = @()

$allRoleAssignments = $roleAssignments | Where-Object { $_.PrincipalType -eq "User" }
$uniqueUsers = $allRoleAssignments | Select-Object -Property "Principal Email", "Principal Display Name", "Principal Object ID" -Unique

foreach ($user in $uniqueUsers) {
    $userEmail = $user."Principal Email"
    $userRoles = $allRoleAssignments | Where-Object { $_."Principal Email" -eq $userEmail }
    
    $userApps = @()
    $userEnvironments = @()
    $roleNames = @()
    
    foreach ($role in $userRoles) {
        if (-not $userApps.Contains($role."App Name")) {
            $userApps += $role."App Name"
        }
        
        if (-not $userEnvironments.Contains($role."Environment")) {
            $userEnvironments += $role."Environment"
        }
        
        if (-not $roleNames.Contains($role."Role Name")) {
            $roleNames += $role."Role Name"
        }
    }
    
    $userAccessData = [PSCustomObject]@{
        "User Email" = $userEmail
        "User Display Name" = $user."Principal Display Name"
        "User Object ID" = $user."Principal Object ID"
        "Number of Apps" = $userApps.Count
        "App Names" = ($userApps -join ", ")
        "Number of Environments" = $userEnvironments.Count
        "Environment Names" = ($userEnvironments -join ", ")
        "Role Names" = ($roleNames -join ", ")
    }
    
    $userAccessReport += $userAccessData
}

# Export user access report to Excel
if ($userAccessReport.Count -gt 0) {
    $userAccessReport | Sort-Object "Number of Apps" -Descending | 
    Export-Excel -Path $ExcelPath -WorksheetName "User Access Report" -AutoSize -TableName "UserAccessInfo" -TableStyle Medium2
}

Write-Host "Power Apps details exported to $ExcelPath with multiple sheets for different aspects of the apps."