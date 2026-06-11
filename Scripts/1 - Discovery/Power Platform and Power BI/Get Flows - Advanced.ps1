# Import required modules
Import-Module ImportExcel
Import-Module Microsoft.PowerApps.Administration.PowerShell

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
$ExcelPath = ".\FlowDetails_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsx"

# Get all flows
$Flows = Get-AdminFlow

# Create empty arrays to store data for each sheet
$flowGeneralInfo = @()
$connectorDetails = @()
$resourceReferenceDetails = @()
$triggerActionDetails = @()

# Process each flow
ForEach ($Flow in $Flows) {
    try {
        # Get detailed flow information
        $FlowInfo = Get-AdminFlow -FlowName $Flow.FlowName -EnvironmentName $Flow.EnvironmentName
        
        # Extract properties
        $properties = $FlowInfo.Internal.properties
        
        # Get clean environment name
        $cleanEnvironmentName = if ($environmentNames.ContainsKey($Flow.EnvironmentName)) {
            $environmentNames[$Flow.EnvironmentName]
        } else {
            $Flow.EnvironmentName
        }
        
        # General flow information
        $flowData = [PSCustomObject]@{
            "Flow Name" = $Flow.DisplayName
            "Flow Id" = $Flow.FlowName
            "Environment ID" = $Flow.EnvironmentName
            "Environment" = $cleanEnvironmentName
            "Environment Type" = if ($properties.environment.type) { $properties.environment.type } else { "N/A" }
            "Enabled" = $Flow.Enabled
            "State" = $properties.state
            "Created Time" = $properties.createdTime
            "Last Modified Time" = $properties.lastModifiedTime
            "API Id" = $properties.apiId
            "Flow Suspension Reason" = $properties.flowSuspensionReason
            "Is Managed" = $properties.isManaged
            "Creator User Id" = $properties.creator.userId
            "Creator Tenant Id" = $properties.creator.tenantId
            "Creator Type" = $properties.creator.userType
            "Provisioning Method" = $properties.provisioningMethod
            "Failure Alert Subscribed" = $properties.flowFailureAlertSubscribed
            "Is Consequential" = $properties.flowOpenAiData.isConsequential
            "Is Consequential Flag Overwritten" = $properties.flowOpenAiData.isConsequentialFlagOverwritten
        }
        
        $flowGeneralInfo += $flowData
        
        # Process connection references
        if ($properties.connectionReferences) {
            $properties.connectionReferences.PSObject.Properties | ForEach-Object {
                $connectorId = $_.Name
                $connector = $_.Value
                
        # Create base connector data
                $connectorData = [PSCustomObject]@{
                    "Flow Name" = $Flow.DisplayName
                    "Flow Id" = $Flow.FlowName
                    "Environment ID" = $Flow.EnvironmentName
                    "Environment" = $cleanEnvironmentName
                    "Connector Name" = if ($null -ne $connector.displayName) { $connector.displayName } else { "" }
                    "Connector Id" = $connectorId
                }
                
                $connectorDetails += $connectorData
            }
        }
        
        # Process triggers and actions
        if ($properties.definitionSummary) {
            # Process triggers
            if ($properties.definitionSummary.triggers) {
                foreach ($trigger in $properties.definitionSummary.triggers) {
                    # Create basic trigger data
                    $triggerData = [PSCustomObject]@{
                        "Flow Name" = $Flow.DisplayName
                        "Flow Id" = $Flow.FlowName
                        "Environment ID" = $Flow.EnvironmentName
                        "Environment" = $cleanEnvironmentName
                        "Type" = "Trigger"
                        "Action Name" = ""
                        "Display Name" = ""
                        "Connector Name" = ""
                        "Operation Id" = ""
                        "Swagger Operation Id" = ""
                        "Kind" = ""
                        "API" = ""
                    }
                    
                    # Try to extract action name
                    if ($null -ne $trigger.name) {
                        $triggerData."Action Name" = $trigger.name
                    }
                    
                    # Try to extract display name
                    if ($null -ne $trigger.displayName) {
                        $triggerData."Display Name" = $trigger.displayName
                    }
                    
                    # Try to extract connector name
                    # Method 1: From API
                    if ($null -ne $trigger.api) {
                        if ($trigger.api -match '/providers/[^/]+/([^/]+)') {
                            $triggerData."Connector Name" = $Matches[1]
                        }
                        $triggerData."API" = $trigger.api
                    }
                    
                    # Method 2: From operation ID
                    if ($null -ne $trigger.swaggerOperationId) {
                        $triggerData."Operation Id" = $trigger.swaggerOperationId
                        $triggerData."Swagger Operation Id" = $trigger.swaggerOperationId
                        
                        # If connector name still unknown, try to extract from swagger operation ID
                        if ($triggerData."Connector Name" -eq "") {
                            $parts = $trigger.swaggerOperationId -split '_'
                            if ($parts.Count -gt 0) {
                                $triggerData."Connector Name" = $parts[0]
                            }
                        }
                    }
                    
                    # Try to extract kind
                    if ($null -ne $trigger.kind) {
                        $triggerData."Kind" = $trigger.kind
                    }
                    
                    # For certain common connectors, try more specific detection methods
                    # For Dataverse/CDS triggers
                    if ($trigger.swaggerOperationId -match 'GetItem|CreateItem|UpdateItem|DeleteItem|GetItemRows|GetRelevantRows' -or
                        $trigger.api -match 'dataverse|commondataservice|cds') {
                        $triggerData."Connector Name" = "Dataverse"
                    }
                    
                    # For SharePoint triggers
                    if ($trigger.swaggerOperationId -match 'GetItem|CreateItem|UpdateItem|DeleteItem|GetItemRows' -or
                        $trigger.api -match 'sharepoint') {
                        $triggerData."Connector Name" = "SharePoint"
                    }
                    
                    # For HTTP triggers
                    if ($trigger.swaggerOperationId -match 'Http|Request' -or
                        $trigger.api -match 'http') {
                        $triggerData."Connector Name" = "HTTP"
                    }
                    
                    $triggerActionDetails += $triggerData
                }
            }
            
            # Process actions
            if ($properties.definitionSummary.actions) {
                foreach ($action in $properties.definitionSummary.actions) {
                    # Create basic action data
                    $actionData = [PSCustomObject]@{
                        "Flow Name" = $Flow.DisplayName
                        "Flow Id" = $Flow.FlowName
                        "Environment ID" = $Flow.EnvironmentName
                        "Environment" = $cleanEnvironmentName
                        "Type" = "Action"
                        "Action Name" = ""
                        "Display Name" = ""
                        "Connector Name" = ""
                        "Operation Id" = ""
                        "Swagger Operation Id" = ""
                        "Action Type" = ""
                        "Kind" = ""
                        "API" = ""
                    }
                    
                    # Try to extract action name
                    if ($null -ne $action.name) {
                        $actionData."Action Name" = $action.name
                    }
                    
                    # Try to extract display name
                    if ($null -ne $action.displayName) {
                        $actionData."Display Name" = $action.displayName
                    }
                    
                    # Try to extract connector name
                    # Method 1: From API
                    if ($null -ne $action.api) {
                        if ($action.api -match '/providers/[^/]+/([^/]+)') {
                            $actionData."Connector Name" = $Matches[1]
                        }
                        $actionData."API" = $action.api
                    }
                    
                    # Method 2: From operation ID
                    if ($null -ne $action.swaggerOperationId) {
                        $actionData."Operation Id" = $action.swaggerOperationId
                        $actionData."Swagger Operation Id" = $action.swaggerOperationId
                        
                        # If connector name still unknown, try to extract from swagger operation ID
                        if ($actionData."Connector Name" -eq "") {
                            $parts = $action.swaggerOperationId -split '_'
                            if ($parts.Count -gt 0) {
                                $actionData."Connector Name" = $parts[0]
                            }
                        }
                    }
                    
                    # Try to extract kind
                    if ($null -ne $action.kind) {
                        $actionData."Kind" = $action.kind
                    }
                    
                    # For certain common connectors, try more specific detection methods
                    # For Dataverse/CDS actions
                    if ($action.swaggerOperationId -match 'GetItem|CreateItem|UpdateItem|DeleteItem|GetItemRows|GetRelevantRows' -or
                        $action.api -match 'dataverse|commondataservice|cds') {
                        $actionData."Connector Name" = "Dataverse"
                    }
                    
                    # For SharePoint actions
                    if ($action.swaggerOperationId -match 'GetItem|CreateItem|UpdateItem|DeleteItem|GetItemRows' -or
                        $action.api -match 'sharepoint') {
                        $actionData."Connector Name" = "SharePoint"
                    }
                    
                    # For HTTP actions
                    if ($action.swaggerOperationId -match 'Http|Request' -or
                        $action.api -match 'http') {
                        $actionData."Connector Name" = "HTTP"
                    }
                    
                    $triggerActionDetails += $actionData
                }
            }
        }
        
        # Process referenced resources
        if ($properties.referencedResources) {
            foreach ($resource in $properties.referencedResources) {
                # Convert resource to hashtable for easier handling
                $resourceData = [PSCustomObject]@{
                    "Flow Name" = $Flow.DisplayName
                    "Flow Id" = $Flow.FlowName
                    "Environment ID" = $Flow.EnvironmentName
                    "Environment" = $cleanEnvironmentName
                    "Service" = $resource.service
                }
                
                # Add resource properties
                if ($resource.resource -is [System.Management.Automation.PSCustomObject]) {
                    $resource.resource.PSObject.Properties | ForEach-Object {
                        $resourceData | Add-Member -NotePropertyName $_.Name -NotePropertyValue $_.Value
                    }
                }
                elseif ($resource.resource -is [string]) {
                    $resourceData | Add-Member -NotePropertyName "Resource Value" -NotePropertyValue $resource.resource
                }
                
                # Add referencers information
                if ($resource.referencers) {
                    $referencerInfo = ""
                    foreach ($referencer in $resource.referencers) {
                        $referencerInfo += "$($referencer.action), "
                    }
                    $resourceData | Add-Member -NotePropertyName "Referencers" -NotePropertyValue $referencerInfo.TrimEnd(', ')
                }
                
                $resourceReferenceDetails += $resourceData
            }
        }
    }
    catch {
        Write-Warning "Error processing flow $($Flow.DisplayName): $_"
    }
}

# Find flows using Dataverse connector
$dataverseConnectorNames = @("Dataverse", "Common Data Service", "CDS", "Microsoft Dataverse")
$flowsUsingDataverse = @()

foreach ($flow in $flowGeneralInfo) {
    $flowId = $flow."Flow Id"
    $flowConnectors = $connectorDetails | Where-Object { $_."Flow Id" -eq $flowId } | Select-Object -ExpandProperty "Connector Name"
    
    $usesDataverse = $false
    foreach ($connectorName in $flowConnectors) {
        if ($dataverseConnectorNames -contains $connectorName) {
            $usesDataverse = $true
            break
        }
    }
    
    # Add "Uses Dataverse" property to each flow in flowGeneralInfo
    $flow | Add-Member -NotePropertyName "Uses Dataverse" -NotePropertyValue $usesDataverse -Force
    
    if ($usesDataverse) {
        $flowsUsingDataverse += $flowId
    }
}

# Count enabled Dataverse flows
$enabledDataverseFlows = 0
foreach ($flowId in $flowsUsingDataverse) {
    $flow = $flowGeneralInfo | Where-Object { $_."Flow Id" -eq $flowId } | Select-Object -First 1
    if ($flow -and $flow.Enabled -eq $true) {
        $enabledDataverseFlows++
    }
}

# Export to Excel with multiple sheets
$flowGeneralInfo | Export-Excel -Path $ExcelPath -WorksheetName "General Flow Info" -AutoSize -TableName "FlowInfo" -TableStyle Medium2

if ($connectorDetails.Count -gt 0) {
    $connectorDetails | Export-Excel -Path $ExcelPath -WorksheetName "Connector Details" -AutoSize -TableName "ConnectorInfo" -TableStyle Medium2
}

if ($resourceReferenceDetails.Count -gt 0) {
    $resourceReferenceDetails | Export-Excel -Path $ExcelPath -WorksheetName "Resource References" -AutoSize -TableName "ResourceInfo" -TableStyle Medium2
}

# Split Triggers and Actions into separate sheets
if ($triggerActionDetails.Count -gt 0) {
    # Define column order for Actions sheet - Remove specified columns
    $actionColumns = @(
        "Flow Name", "Flow Id", "Connector Name", 
        "Operation Id", "Kind"
    )
    
    # Define reduced column set for Triggers sheet
    $triggerColumns = @(
        "Flow Name", "Flow Id", "Kind", "Action Name", "Display Name", "Connector Name", 
        "Operation Id", "Swagger Operation Id"
    )
    
    # Separate triggers and actions
    $triggers = $triggerActionDetails | Where-Object { $_."Type" -eq "Trigger" } | 
                Select-Object -Property $triggerColumns
                
    $actions = $triggerActionDetails | Where-Object { $_."Type" -eq "Action" } |
               Select-Object -Property $actionColumns
    
    # Export triggers to their own sheet
    if ($triggers.Count -gt 0) {
        $triggers | Export-Excel -Path $ExcelPath -WorksheetName "Triggers" -AutoSize -TableName "TriggersInfo" -TableStyle Medium2
    }
    
    # Export actions to their own sheet
    if ($actions.Count -gt 0) {
        $actions | Export-Excel -Path $ExcelPath -WorksheetName "Actions" -AutoSize -TableName "ActionsInfo" -TableStyle Medium2
    }
}

# Create a summary sheet
$summary = [PSCustomObject]@{
    "Total Flows" = $flowGeneralInfo.Count
    "Enabled Flows" = ($flowGeneralInfo | Where-Object { $_.Enabled -eq $true }).Count
    "Disabled Flows" = ($flowGeneralInfo | Where-Object { $_.Enabled -eq $false }).Count
    "Unique Connectors Used" = ($connectorDetails | Select-Object "Connector Name" -Unique).Count
    "Flows Using Dataverse" = $flowsUsingDataverse.Count
    "Enabled Flows Using Dataverse" = $enabledDataverseFlows
    "Total References" = $resourceReferenceDetails.Count
    "Total Triggers" = ($triggerActionDetails | Where-Object { $_."Type" -eq "Trigger" }).Count
    "Total Actions" = ($triggerActionDetails | Where-Object { $_."Type" -eq "Action" }).Count
    "Report Generated" = Get-Date
}

$summary | Export-Excel -Path $ExcelPath -WorksheetName "Summary" -AutoSize -TableName "SummaryInfo" -TableStyle Medium2

# Create Environments Summary sheet
$environments = $flowGeneralInfo | Select-Object -ExpandProperty "Environment ID" -Unique

$environmentSummary = @()

foreach ($envId in $environments) {
    # Get clean environment name
    $cleanEnvironmentName = if ($environmentNames.ContainsKey($envId)) {
        $environmentNames[$envId]
    } else {
        $envId
    }
    
    # Get flows for this environment
    $envFlows = $flowGeneralInfo | Where-Object { $_."Environment ID" -eq $envId }
    $envFlowIds = $envFlows | Select-Object -ExpandProperty "Flow Id"
    
    # Get enabled flows for this environment
    $envEnabledFlows = $envFlows | Where-Object { $_.Enabled -eq $true }
    
    # Get connectors used in this environment
    $envConnectors = $connectorDetails | Where-Object { $envFlowIds -contains $_."Flow Id" } | Select-Object "Connector Name" -Unique
    
    # Get dataverse flows for this environment
    $envDataverseFlows = $envFlows | Where-Object { $_."Uses Dataverse" -eq $true }
    $envEnabledDataverseFlows = $envDataverseFlows | Where-Object { $_.Enabled -eq $true }
    
    # Get references for this environment
    $envReferences = $resourceReferenceDetails | Where-Object { $envFlowIds -contains $_."Flow Id" }
    
    # Get triggers and actions for this environment
    $envTriggerActions = $triggerActionDetails | Where-Object { $envFlowIds -contains $_."Flow Id" }
    $envTriggers = $envTriggerActions | Where-Object { $_."Type" -eq "Trigger" }
    $envActions = $envTriggerActions | Where-Object { $_."Type" -eq "Action" }
    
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
        "Total Flows" = $envFlows.Count
        "Enabled Flows" = $envEnabledFlows.Count
        "Disabled Flows" = ($envFlows.Count - $envEnabledFlows.Count)
        "Unique Connectors Used" = $envConnectors.Count
        "Flows Using Dataverse" = $envDataverseFlows.Count
        "Enabled Flows Using Dataverse" = $envEnabledDataverseFlows.Count
        "Total References" = $envReferences.Count
        "Total Triggers" = $envTriggers.Count
        "Total Actions" = $envActions.Count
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

# Add a sheet with all connectors used in the tenant, including count of flows using each
$allConnectors = $connectorDetails | Group-Object "Connector Name" | ForEach-Object {
    # Get the connector name
    $connectorName = $_.Name
    
    # Get all unique flow IDs that use this connector
    $flowIds = $_.Group | Select-Object -ExpandProperty "Flow Id" -Unique
    
    # Count enabled flows
    $enabledCount = 0
    foreach ($flowId in $flowIds) {
        $flow = $flowGeneralInfo | Where-Object { $_."Flow Id" -eq $flowId } | Select-Object -First 1
        if ($flow -and $flow.Enabled -eq $true) {
            $enabledCount++
        }
    }
    
    # Create the connector summary object
    [PSCustomObject]@{
        "Connector Name" = $connectorName
        "Flow Count" = $flowIds.Count
        "Enabled Flow Count" = $enabledCount
    }
} | Sort-Object "Flow Count" -Descending

$allConnectors | Export-Excel -Path $ExcelPath -WorksheetName "All Connectors" -AutoSize -TableName "AllConnectors" -TableStyle Medium2

# Create a dedicated Dataverse flows sheet
if ($flowsUsingDataverse.Count -gt 0) {
    $dataverseFlowsDetails = $flowGeneralInfo | Where-Object { $flowsUsingDataverse -contains $_."Flow Id" }
    $dataverseFlowsDetails | Export-Excel -Path $ExcelPath -WorksheetName "Dataverse Flows" -AutoSize -TableName "DataverseFlowsInfo" -TableStyle Medium2
}

Write-Host "Flow details exported to $ExcelPath with multiple sheets for different aspects of the flows."