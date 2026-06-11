# Script to Inventory Power BI Environment: Connects to Power BI, gathers data on workspaces,
# reports, datasets, and users, then exports it to a CSV file.

#region Module Installation and Connection
# Install Power BI management modules if needed (currently commented out).
# Install-Module -Name MicrosoftPowerBIMgmt.Profile -Scope CurrentUser -Force
# Install-Module -Name MicrosoftPowerBIMgmt -Scope CurrentUser -Force

# Connect to Power BI Service (prompts for login if not already authenticated).
Connect-PowerBIServiceAccount
$connectedAt = Get-Date
Write-Host "Token Refreshed on : $($connectedAt) " # Log connection time.
#endregion

#region Module Import
# Import necessary Power BI modules for managing different aspects of the service.
Import-Module -Name MicrosoftPowerBIMgmt
Import-Module -Name MicrosoftPowerBIMgmt.Workspaces
Import-Module -Name MicrosoftPowerBIMgmt.Reports
Import-Module -Name MicrosoftPowerBIMgmt.Data
#endregion

#region File Configuration
# Define output CSV file name and path.
$staticFileNamePart = "PowerBI-Environment_Inventory"
$currentDateTime = Get-Date -Format "yyyyMMdd_HHmmss" # Timestamp for unique filenames.
$fileName = "$($staticFileNamePart)_$($currentDateTime).csv"
$directoryPath = ".\" # Current directory. Change if needed (e.g., "C:\Your\Folder").
$FilePath = Join-Path -Path $directoryPath -ChildPath $fileName
#endregion

#region Data Collection Array
# Initialize an array to hold all the data objects to be exported to CSV.
$allOutputRows = @()
#endregion

#region Main Data Retrieval - Get Workspaces
try {
    # API pagination parameters for fetching workspaces.
    # Note: run again if there are more workspaces, and change the skip value to 899 etc
    $top = 900  # Max items per call .
    $skip = 0   # Offset for pagination.

    Write-Host "Attempting to retrieve workspaces..."
    # Get all workspaces with expanded details.
    $workspacesJSON = Invoke-PowerBIRestMethod -Url "/admin/groups?%24top=$top&%24skip=$skip&%24expand=users%2Creports%2Cdashboards%2Cdatasets%2Cdataflows%2Cworkbooks" -Method Get
    $workspaceObject = ($workspacesJSON | ConvertFrom-Json).value 
    Write-Host "Workspaces count :  $($workspaceObject.Length)"
}
catch {
    Write-Host "Error retrieving workspaces: $($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)"
   
}
#endregion

#region Process Each Workspace and its Assets
if ($null -ne $workspaceObject) {
    # Proceed only if workspaces were retrieved
    try {
        $totalReportsCount = 0 # Counter for API throttling.

        # Loop through each workspace.
        foreach ($workspaceRow in $workspaceObject) {
            $currentWorkspaceID = $workspaceRow.id
            $currentWorkspaceName = $workspaceRow.Name
            $currentWorkspaceIsReadOnly = $workspaceRow.isReadOnly
            $currentWorkspaceState = $workspaceRow.state # e.g., "Active", "Orphaned"
            $currentWS_Users = ""
            $currentDashboards_List = ""

            # Collect workspace user emails.
            foreach ($workspaceUser in $workspaceRow.users) {
                if ($null -ne $workspaceUser -and $workspaceUser.PSObject.Properties['emailAddress']) {
                    $currentWS_Users += "$($workspaceUser.emailAddress); " 
                }
            }
            $currentWS_Users = $currentWS_Users.TrimEnd("; ")

            # Collect dashboard details.
            foreach ($dashboard in $workspaceRow.dashboards) {
                $currentDashboards_List += "Name:$($dashboard.displayName),IsReadOnly:$($dashboard.IsReadOnly); "
            }
            $currentDashboards_List = $currentDashboards_List.TrimEnd("; ")


            Write-Host "Processing WorkplaceID :  $($currentWorkspaceID) - Reports count: $($workspaceRow.reports.count)"
            $totalReportsCount += $workspaceRow.reports.count
            Write-Host "Cumulative Reports count for throttling check: $($totalReportsCount)"

            # API Throttling.
            if ($totalReportsCount -ge 200) {
                Write-Host "Pausing for 70 minutes to avoid API throttling..."
                Start-Sleep -Seconds 4200
                Write-Host "Resuming script. Re-authenticating..."
                $totalReportsCount = 0
                Connect-PowerBIServiceAccount
                $connectedAt = Get-Date
                Write-Host "Token Refreshed on : $($connectedAt) "
            }

            # If no reports, still log workspace info
            if ($workspaceRow.reports.Count -eq 0) {
                $outputRow = [PSCustomObject]@{
                    WorkspaceID      = $currentWorkspaceID
                    WorkspaceName    = $currentWorkspaceName
                    IsReadOnly       = $currentWorkspaceIsReadOnly
                    IsOrphaned       = $currentWorkspaceState
                    WorkspaceUsers   = $currentWS_Users
                    DashboardList    = $currentDashboards_List
                    ReportId         = ""
                    ReportName       = ""
                    ReportUsers      = ""
                    DatasetId        = ""
                    DatasetName      = ""
                    ConfiguredBy     = ""
                    IsRefreshable    = ""
                    DatasourceType   = ""
                    ConnectionDetail = ""
                }
                $allOutputRows += $outputRow
            }
            else {
                # Loop through reports in the current workspace.
                foreach ($reportItem in $workspaceRow.reports) {
                    $currentReportName = $reportItem.name
                    $currentReportId = $reportItem.id
                    $currentReportDatasetId = if ($reportItem.PSObject.Properties['datasetId']) { $reportItem.datasetId } else { "" }
                    $currentReportUsers = ""

                    # Get users for the current report.
                    try {
                        $reportUsersJSON = Invoke-PowerBIRestMethod -Url "admin/reports/$($currentReportId)/users" -TimeoutSec 10 -Method Get # Increased timeout
                        $reportUserAccessList = ($reportUsersJSON | ConvertFrom-Json).value
                        foreach ($userAccessEntry in $reportUserAccessList) {
                            if ($null -ne $userAccessEntry -and $userAccessEntry.PSObject.Properties['emailAddress']) {
                                $currentReportUsers += "$($userAccessEntry.emailAddress); "
                            }
                        }
                        $currentReportUsers = $currentReportUsers.TrimEnd("; ")
                    }
                    catch {
                        Write-Warning "Could not get users for report '$($currentReportName)' ($($currentReportId)): $($_.Exception.Message)"
                        $currentReportUsers = "Error fetching users"
                    }


                    if ($null -ne $currentReportDatasetId -and $currentReportDatasetId -ne "") {
                        $datasetItem = $workspaceRow.datasets | Where-Object { $_.id -eq $currentReportDatasetId } | Select-Object -First 1

                        if ($datasetItem) {
                            $currentDatasetId = $datasetItem.id
                            $currentDatasetName = $datasetItem.name
                            $currentConfiguredBy = if ($datasetItem.PSObject.Properties['configuredBy']) { $datasetItem.configuredBy } else { "" }
                            $currentIsRefreshable = $datasetItem.isRefreshable
                            $currentDatasourceType = ""
                            $currentConnectionDetails = ""

                            try {
                                $datasourcesJSON = Invoke-PowerBIRestMethod -Url "admin/datasets/$($currentDatasetId)/datasources" -TimeoutSec 10 -Method Get # Increased timeout
                                $datasourcesList = ($datasourcesJSON | ConvertFrom-Json).value

                                if ($null -ne $datasourcesList -and $datasourcesList.Count -gt 0) {
                                    foreach ($datasourceRow in $datasourcesList) {
                                        # For multiple datasources per dataset, create a row for each
                                        $currentDatasourceType = $datasourceRow.datasourceType
                                        # ConnectionDetails can be complex; converting to JSON for CSV is one option.
                                        $currentConnectionDetails = $datasourceRow.ConnectionDetails | ConvertTo-Json -Compress -Depth 3 # Limit depth

                                        $outputRow = [PSCustomObject]@{
                                            WorkspaceID      = $currentWorkspaceID
                                            WorkspaceName    = $currentWorkspaceName
                                            IsReadOnly       = $currentWorkspaceIsReadOnly
                                            IsOrphaned       = $currentWorkspaceState
                                            WorkspaceUsers   = $currentWS_Users
                                            DashboardList    = $currentDashboards_List
                                            ReportId         = $currentReportId
                                            ReportName       = $currentReportName
                                            ReportUsers      = $currentReportUsers
                                            DatasetId        = $currentDatasetId
                                            DatasetName      = $currentDatasetName
                                            ConfiguredBy     = $currentConfiguredBy
                                            IsRefreshable    = $currentIsRefreshable
                                            DatasourceType   = $currentDatasourceType
                                            ConnectionDetail = $currentConnectionDetails
                                        }
                                        $allOutputRows += $outputRow
                                    }
                                }
                                else {
                                    # Dataset has no datasources
                                    $outputRow = [PSCustomObject]@{
                                        WorkspaceID      = $currentWorkspaceID
                                        WorkspaceName    = $currentWorkspaceName
                                        IsReadOnly       = $currentWorkspaceIsReadOnly
                                        IsOrphaned       = $currentWorkspaceState
                                        WorkspaceUsers   = $currentWS_Users
                                        DashboardList    = $currentDashboards_List
                                        ReportId         = $currentReportId
                                        ReportName       = $currentReportName
                                        ReportUsers      = $currentReportUsers
                                        DatasetId        = $currentDatasetId
                                        DatasetName      = $currentDatasetName
                                        ConfiguredBy     = $currentConfiguredBy
                                        IsRefreshable    = $currentIsRefreshable
                                        DatasourceType   = "N/A"
                                        ConnectionDetail = "N/A"
                                    }
                                    $allOutputRows += $outputRow
                                }
                            }
                            catch {
                                Write-Warning "Could not get datasources for dataset '$($currentDatasetName)' ($($currentDatasetId)): $($_.Exception.Message)"
                                # Log row with dataset info but error for datasource
                                $outputRow = [PSCustomObject]@{
                                    WorkspaceID      = $currentWorkspaceID
                                    WorkspaceName    = $currentWorkspaceName
                                    IsReadOnly       = $currentWorkspaceIsReadOnly
                                    IsOrphaned       = $currentWorkspaceState
                                    WorkspaceUsers   = $currentWS_Users
                                    DashboardList    = $currentDashboards_List
                                    ReportId         = $currentReportId
                                    ReportName       = $currentReportName
                                    ReportUsers      = $currentReportUsers
                                    DatasetId        = $currentDatasetId
                                    DatasetName      = $currentDatasetName
                                    ConfiguredBy     = $currentConfiguredBy
                                    IsRefreshable    = $currentIsRefreshable
                                    DatasourceType   = "Error fetching"
                                    ConnectionDetail = "Error fetching"
                                }
                                $allOutputRows += $outputRow
                            }
                        }
                        else {
                            # Dataset ID in report, but dataset not found in workspace's expanded list.
                            $outputRow = [PSCustomObject]@{
                                WorkspaceID      = $currentWorkspaceID
                                WorkspaceName    = $currentWorkspaceName
                                IsReadOnly       = $currentWorkspaceIsReadOnly
                                IsOrphaned       = $currentWorkspaceState
                                WorkspaceUsers   = $currentWS_Users
                                DashboardList    = $currentDashboards_List
                                ReportId         = $currentReportId
                                ReportName       = $currentReportName
                                ReportUsers      = $currentReportUsers
                                DatasetId        = $currentReportDatasetId # Log the ID we have
                                DatasetName      = "Dataset not found in workspace expansion"
                                ConfiguredBy     = ""
                                IsRefreshable    = ""
                                DatasourceType   = ""
                                ConnectionDetail = ""
                            }
                            $allOutputRows += $outputRow
                        }
                    }
                    else {
                        # Report has no dataset.
                        $outputRow = [PSCustomObject]@{
                            WorkspaceID      = $currentWorkspaceID
                            WorkspaceName    = $currentWorkspaceName
                            IsReadOnly       = $currentWorkspaceIsReadOnly
                            IsOrphaned       = $currentWorkspaceState
                            WorkspaceUsers   = $currentWS_Users
                            DashboardList    = $currentDashboards_List
                            ReportId         = $currentReportId
                            ReportName       = $currentReportName
                            ReportUsers      = $currentReportUsers
                            DatasetId        = "N/A"
                            DatasetName      = "N/A"
                            ConfiguredBy     = "N/A"
                            IsRefreshable    = "N/A"
                            DatasourceType   = "N/A"
                            ConnectionDetail = "N/A"
                        }
                        $allOutputRows += $outputRow
                    }
                } # End foreach reportItem
            } # End else (workspace has reports)
        } # End foreach workspaceRow
    }
    catch {
        Write-Error "An error occurred during main processing: $($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)"
        Write-Error "Script stack trace: $($_.ScriptStackTrace)"
    }
    finally {
        # Ensure data is written even if an error occurs mid-processing
        if ($allOutputRows.Count -gt 0) {
            Write-Host "Writing $($allOutputRows.Count) rows to CSV: $FilePath"
            try {
                $allOutputRows | Export-Csv -Path $FilePath -NoTypeInformation -Encoding UTF8
                Write-Host "Successfully wrote data to $FilePath"
            }
            catch {
                Write-Error "CRITICAL ERROR writing to CSV file '$FilePath': $($_.Exception.Message)"
                Write-Error "Data might be lost. Check available data in `$allOutputRows` if script is run interactively."
            }
        }
        else {
            Write-Host "No data collected to write to CSV."
        }
    }
}
else {
    Write-Warning "No workspace objects were retrieved. CSV export will be skipped or empty."
}
#endregion

Write-Host "Script finished."