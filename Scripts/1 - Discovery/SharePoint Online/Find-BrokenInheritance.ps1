param(
    [Parameter(Mandatory=$false)]
    [string]$SiteUrl
)

# ============================================================================
# Find Broken Inheritance - SharePoint Online
# ============================================================================

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# Script-level variables
$script:CancelRequested = $false
$script:Connected = $false
$script:CurrentSiteUrl = ""
$script:Results = @()

# Background processing variables
$script:Runspace = $null
$script:PowerShell = $null
$script:AsyncResult = $null
$script:Timer = $null
$script:SyncHash = [hashtable]::Synchronized(@{
    Status = "Ready"
    Progress = 0
    IsRunning = $false
    IsCancelled = $false
    Results = @()
    Error = $null
    Complete = $false
})

# Spinner animation variables
$script:SpinnerAngle = 0
$script:picSpinner = $null

# Folder loading variables
$script:FolderRunspace = $null
$script:FolderPowerShell = $null
$script:FolderAsyncResult = $null
$script:FolderTimer = $null
$script:FolderSyncHash = [hashtable]::Synchronized(@{
    Folders = @()
    IsComplete = $false
    Error = $null
    ParentNode = $null
    ListTitle = ""
})

# ============================================================================
# Module Check Section
# ============================================================================

function Test-PnPModuleVersion {
    $requiredVersion = "1.12.0"
    $module = Get-Module -Name PnP.PowerShell -ListAvailable | Sort-Object Version -Descending | Select-Object -First 1

    if (-not $module) {
        return @{
            Status = "NotInstalled"
            Message = "PnP.PowerShell module is not installed.`n`nPlease install it using:`nInstall-Module -Name PnP.PowerShell -RequiredVersion 1.12.0 -Scope CurrentUser -Force"
        }
    }

    $installedVersion = $module.Version.ToString()

    if ($installedVersion -ne $requiredVersion) {
        return @{
            Status = "WrongVersion"
            Message = "PnP.PowerShell version $installedVersion is installed, but version $requiredVersion is required.`n`nPlease install the correct version using:`nInstall-Module -Name PnP.PowerShell -RequiredVersion 1.12.0 -Scope CurrentUser -Force"
        }
    }

    return @{
        Status = "OK"
        Message = "PnP.PowerShell version $requiredVersion is installed."
    }
}

# ============================================================================
# SharePoint Connection Functions
# ============================================================================

function Connect-ToSharePoint {
    param([string]$Url)

    try {
        Connect-PnPOnline -Url $Url -UseWebLogin
        $script:Connected = $true
        $script:CurrentSiteUrl = $Url
        return @{ Success = $true; Message = "Connected successfully" }
    }
    catch {
        $script:Connected = $false
        return @{ Success = $false; Message = "Connection failed: $($_.Exception.Message)" }
    }
}

function Get-SiteLists {
    if (-not $script:Connected) { return @() }

    try {
        $lists = Get-PnPList -Includes RootFolder | Where-Object {
            -not $_.Hidden -and
            ($_.BaseType -eq "DocumentLibrary" -or $_.BaseType -eq "GenericList")
        }
        return $lists
    }
    catch {
        return @()
    }
}

function Get-FolderChildren {
    param(
        [string]$ListTitle,
        [string]$FolderServerRelativeUrl
    )

    try {
        $folders = Get-PnPFolderItem -FolderSiteRelativeUrl $FolderServerRelativeUrl -ItemType Folder -ErrorAction SilentlyContinue
        return $folders
    }
    catch {
        return @()
    }
}

# ============================================================================
# REST API Item Discovery (Fast)
# ============================================================================

function Get-ListItemsViaREST {
    param(
        [string]$ListTitle,
        [string]$WebUrl
    )

    $allItems = @()
    $selectFields = "ID,HasUniqueRoleAssignments,FileRef,FileLeafRef,Title,FileSystemObjectType"
    $encodedTitle = [System.Web.HttpUtility]::UrlEncode($ListTitle)
    $restUrl = "$WebUrl/_api/web/lists/getbytitle('$ListTitle')/items?`$select=$selectFields&`$top=5000"

    try {
        $nextLink = $restUrl

        while ($nextLink -and -not $script:CancelRequested) {
            $response = Invoke-PnPSPRestMethod -Url $nextLink -Method Get

            if ($response.value) {
                $allItems += $response.value
            }

            $nextLink = $response.'odata.nextLink'

            [System.Windows.Forms.Application]::DoEvents()
        }

        return $allItems
    }
    catch {
        Write-Host "REST API Error: $($_.Exception.Message)"
        return @()
    }
}

# ============================================================================
# CSOM Permission Extraction
# ============================================================================

function Get-ItemPermissions {
    param(
        [Microsoft.SharePoint.Client.ListItem]$ListItem,
        [string]$ItemType,
        [string]$ItemPath,
        [string]$ItemName
    )

    $permissions = @()

    try {
        $ctx = Get-PnPContext
        $ctx.Load($ListItem.RoleAssignments)
        $ctx.ExecuteQuery()

        $hasUniquePerms = $ListItem.HasUniqueRoleAssignments
        $permType = if ($hasUniquePerms) { "Unique" } else { "Inherited" }

        foreach ($roleAssignment in $ListItem.RoleAssignments) {
            if ($script:CancelRequested) { break }

            $ctx.Load($roleAssignment.Member)
            $ctx.Load($roleAssignment.RoleDefinitionBindings)
            $ctx.ExecuteQuery()

            $member = $roleAssignment.Member
            $principalType = $member.PrincipalType.ToString()
            $principalName = $member.Title
            $principalLogin = if ($member.LoginName) { $member.LoginName } else { "N/A" }

            foreach ($roleDefinition in $roleAssignment.RoleDefinitionBindings) {
                $permissions += [PSCustomObject]@{
                    ItemType = $ItemType
                    ItemPath = $ItemPath
                    ItemName = $ItemName
                    HasUniquePermissions = $hasUniquePerms
                    PermissionType = $permType
                    PrincipalType = $principalType
                    PrincipalName = $principalName
                    PrincipalLoginName = $principalLogin
                    PermissionLevel = $roleDefinition.Name
                    RoleDescription = $roleDefinition.Description
                }
            }
        }
    }
    catch {
        Write-Host "Permission extraction error: $($_.Exception.Message)"
    }

    return $permissions
}

function Get-ItemPermissionsById {
    param(
        [string]$ListTitle,
        [int]$ItemId,
        [string]$ItemType,
        [string]$ItemPath,
        [string]$ItemName
    )

    try {
        $listItem = Get-PnPListItem -List $ListTitle -Id $ItemId
        return Get-ItemPermissions -ListItem $listItem -ItemType $ItemType -ItemPath $ItemPath -ItemName $ItemName
    }
    catch {
        Write-Host "Error getting item $ItemId : $($_.Exception.Message)"
        return @()
    }
}

# ============================================================================
# Scan Functions
# ============================================================================

function Start-SiteScan {
    param(
        [string]$ExportPath,
        [System.Windows.Forms.Label]$StatusLabel,
        [System.Windows.Forms.ProgressBar]$ProgressBar
    )

    $script:CancelRequested = $false
    $script:Results = [System.Collections.ArrayList]::new()

    $StatusLabel.Text = "Loading site lists..."
    [System.Windows.Forms.Application]::DoEvents()

    $lists = Get-SiteLists
    $totalLists = $lists.Count
    $listIndex = 0

    $StatusLabel.Text = "Found $totalLists lists/libraries to scan..."
    [System.Windows.Forms.Application]::DoEvents()

    foreach ($list in $lists) {
        if ($script:CancelRequested) { break }

        $listIndex++
        $StatusLabel.Text = "Scanning list [$listIndex / $totalLists]: $($list.Title)"
        $ProgressBar.Value = [math]::Min(100, [int](($listIndex / $totalLists) * 100))
        [System.Windows.Forms.Application]::DoEvents()

        $results = Start-LibraryScanInternal -ListTitle $list.Title -StatusLabel $StatusLabel -ProgressBar $ProgressBar
        if ($results) {
            [void]$script:Results.AddRange($results)
        }
    }

    if (-not $script:CancelRequested -and $script:Results.Count -gt 0) {
        $StatusLabel.Text = "Exporting $($script:Results.Count) permission entries..."
        [System.Windows.Forms.Application]::DoEvents()
        $script:Results | Export-Csv -Path $ExportPath -NoTypeInformation -Encoding UTF8
        $StatusLabel.Text = "Scan complete. Exported $($script:Results.Count) permission entries to $ExportPath"
    }
    elseif ($script:CancelRequested) {
        $StatusLabel.Text = "Scan cancelled."
    }
    else {
        $StatusLabel.Text = "Scan complete. No permissions found."
    }

    $ProgressBar.Value = 100
}

function Start-LibraryScan {
    param(
        [string]$ListTitle,
        [string]$ExportPath,
        [System.Windows.Forms.Label]$StatusLabel,
        [System.Windows.Forms.ProgressBar]$ProgressBar
    )

    $script:CancelRequested = $false
    $script:Results = @()

    $StatusLabel.Text = "Scanning library: $ListTitle"
    [System.Windows.Forms.Application]::DoEvents()

    $results = Start-LibraryScanInternal -ListTitle $ListTitle -StatusLabel $StatusLabel -ProgressBar $ProgressBar
    $script:Results = $results

    if (-not $script:CancelRequested -and $script:Results.Count -gt 0) {
        $script:Results | Export-Csv -Path $ExportPath -NoTypeInformation -Encoding UTF8
        $StatusLabel.Text = "Scan complete. Exported $($script:Results.Count) permission entries to $ExportPath"
    }
    elseif ($script:CancelRequested) {
        $StatusLabel.Text = "Scan cancelled."
    }
    else {
        $StatusLabel.Text = "Scan complete. No permissions found."
    }

    $ProgressBar.Value = 100
}

function Start-LibraryScanInternal {
    param(
        [string]$ListTitle,
        [System.Windows.Forms.Label]$StatusLabel,
        [System.Windows.Forms.ProgressBar]$ProgressBar
    )

    $results = [System.Collections.ArrayList]::new()

    $StatusLabel.Text = "Getting items from: $ListTitle (this may take a moment for large libraries)..."
    [System.Windows.Forms.Application]::DoEvents()

    $items = Get-ListItemsViaREST -ListTitle $ListTitle -WebUrl $script:CurrentSiteUrl
    $totalItems = $items.Count
    $itemIndex = 0

    $StatusLabel.Text = "Found $totalItems items in $ListTitle. Starting permission scan..."
    [System.Windows.Forms.Application]::DoEvents()

    foreach ($item in $items) {
        if ($script:CancelRequested) { break }

        $itemIndex++
        $itemType = if ($item.FileSystemObjectType -eq 1) { "Folder" } else { "File" }
        $itemPath = $item.FileRef
        $itemName = if ($item.FileLeafRef) { $item.FileLeafRef } else { $item.Title }

        # Update UI on every item for responsiveness
        $StatusLabel.Text = "[$itemIndex / $totalItems] Processing $itemType : $itemName"
        $ProgressBar.Value = [math]::Min(100, [int](($itemIndex / $totalItems) * 100))
        [System.Windows.Forms.Application]::DoEvents()

        $permissions = Get-ItemPermissionsById -ListTitle $ListTitle -ItemId $item.ID -ItemType $itemType -ItemPath $itemPath -ItemName $itemName
        if ($permissions) {
            [void]$results.AddRange(@($permissions))
        }
    }

    return $results.ToArray()
}

function Start-FolderScan {
    param(
        [string]$ListTitle,
        [string]$FolderPath,
        [string]$ExportPath,
        [System.Windows.Forms.Label]$StatusLabel,
        [System.Windows.Forms.ProgressBar]$ProgressBar
    )

    $script:CancelRequested = $false
    $script:Results = [System.Collections.ArrayList]::new()

    $StatusLabel.Text = "Scanning folder: $FolderPath (loading items...)"
    [System.Windows.Forms.Application]::DoEvents()

    # Get items in the folder and subfolders via CAML query
    try {
        $camlQuery = "<View Scope='RecursiveAll'><Query><Where><BeginsWith><FieldRef Name='FileRef'/><Value Type='Text'>$FolderPath</Value></BeginsWith></Where></Query></View>"
        $items = Get-PnPListItem -List $ListTitle -Query $camlQuery

        $totalItems = $items.Count
        $itemIndex = 0

        $StatusLabel.Text = "Found $totalItems items. Starting permission scan..."
        [System.Windows.Forms.Application]::DoEvents()

        foreach ($item in $items) {
            if ($script:CancelRequested) { break }

            $itemIndex++
            $itemType = if ($item.FileSystemObjectType -eq "Folder") { "Folder" } else { "File" }
            $itemPath = $item["FileRef"]
            $itemName = $item["FileLeafRef"]

            # Update UI on every item for responsiveness
            $StatusLabel.Text = "[$itemIndex / $totalItems] Processing $itemType : $itemName"
            $ProgressBar.Value = [math]::Min(100, [int](($itemIndex / $totalItems) * 100))
            [System.Windows.Forms.Application]::DoEvents()

            $permissions = Get-ItemPermissions -ListItem $item -ItemType $itemType -ItemPath $itemPath -ItemName $itemName
            if ($permissions) {
                [void]$script:Results.AddRange(@($permissions))
            }
        }

        if (-not $script:CancelRequested -and $script:Results.Count -gt 0) {
            $script:Results | Export-Csv -Path $ExportPath -NoTypeInformation -Encoding UTF8
            $StatusLabel.Text = "Scan complete. Exported $($script:Results.Count) permission entries to $ExportPath"
        }
        elseif ($script:CancelRequested) {
            $StatusLabel.Text = "Scan cancelled."
        }
        else {
            $StatusLabel.Text = "Scan complete. No permissions found."
        }
    }
    catch {
        $StatusLabel.Text = "Error scanning folder: $($_.Exception.Message)"
    }

    $ProgressBar.Value = 100
}

# ============================================================================
# Background Processing Functions
# ============================================================================

function Start-BackgroundScan {
    param(
        [string]$ScanType,  # "Site", "Library", or "Folder"
        [string]$ListTitle,
        [string]$FolderPath,
        [string]$ExportPath,
        [string]$SiteUrl
    )

    # Reset sync hash
    $script:SyncHash.Status = "Starting scan..."
    $script:SyncHash.Progress = 0
    $script:SyncHash.IsRunning = $true
    $script:SyncHash.IsCancelled = $false
    $script:SyncHash.Results = [System.Collections.ArrayList]::new()
    $script:SyncHash.Error = $null
    $script:SyncHash.Complete = $false
    $script:SyncHash.ExportPath = $ExportPath

    # Create runspace
    $script:Runspace = [runspacefactory]::CreateRunspace()
    $script:Runspace.ApartmentState = "STA"
    $script:Runspace.ThreadOptions = "ReuseThread"
    $script:Runspace.Open()
    $script:Runspace.SessionStateProxy.SetVariable("SyncHash", $script:SyncHash)

    # Create PowerShell instance
    $script:PowerShell = [powershell]::Create()
    $script:PowerShell.Runspace = $script:Runspace

    # Add the scan script
    [void]$script:PowerShell.AddScript({
        param($ScanType, $ListTitle, $FolderPath, $ExportPath, $SiteUrl)

        # Helper function for library scan using REST API with pagination
        # Gets HasUniqueRoleAssignments directly - no CSOM needed
        function Scan-Library {
            param($LibTitle, $LibSiteUrl, $ProgressOffset, $ProgressRange)

            $SyncHash.Status = "Getting item count from: $LibTitle"
            $libResults = [System.Collections.ArrayList]::new()

            # First get the list item count to calculate expected pages
            $list = Get-PnPList -Identity $LibTitle
            $itemCount = $list.ItemCount
            $pageSize = 5000
            $expectedPages = [Math]::Max(1, [Math]::Ceiling($itemCount / $pageSize))

            # Split progress: 50% for fetching, 50% for processing
            $fetchProgressRange = [int]($ProgressRange * 0.5)
            $processProgressRange = $ProgressRange - $fetchProgressRange

            $SyncHash.Status = "Fetching ~$itemCount items from: $LibTitle (expecting $expectedPages pages)"

            # REST API with pagination - gets HasUniqueRoleAssignments in batch
            $selectFields = "Id,FileRef,FileLeafRef,Title,FileSystemObjectType,HasUniqueRoleAssignments"
            $restUrl = "$LibSiteUrl/_api/web/lists/getbytitle('$LibTitle')/items?`$select=$selectFields&`$top=$pageSize"
            $allItems = [System.Collections.ArrayList]::new()
            $nextLink = $restUrl
            $pageCount = 0

            # Fetch all items via pagination with progress
            while ($nextLink -and -not $SyncHash.IsCancelled) {
                $pageCount++
                $fetchProgress = [int](($pageCount / $expectedPages) * $fetchProgressRange)
                $SyncHash.Progress = $ProgressOffset + [Math]::Min($fetchProgress, $fetchProgressRange)
                $SyncHash.Status = "Fetching page $pageCount of ~$expectedPages from: $LibTitle ($($allItems.Count) items so far)"

                $response = Invoke-PnPSPRestMethod -Url $nextLink -Method Get
                if ($response.value) {
                    [void]$allItems.AddRange($response.value)
                }
                $nextLink = $response.'odata.nextLink'
            }

            $totalItems = $allItems.Count
            $processProgressOffset = $ProgressOffset + $fetchProgressRange
            $SyncHash.Status = "Processing $totalItems items from $LibTitle"
            $SyncHash.Progress = $processProgressOffset

            # Process all items - just extract the data, no additional API calls
            for ($i = 0; $i -lt $totalItems; $i++) {
                if ($SyncHash.IsCancelled) { break }

                $item = $allItems[$i]
                $itemType = if ($item.FileSystemObjectType -eq 1) { "Folder" } else { "File" }
                $itemPath = $item.FileRef
                $itemName = if ($item.FileLeafRef) { $item.FileLeafRef } else { $item.Title }
                $hasUnique = $item.HasUniqueRoleAssignments

                [void]$libResults.Add([PSCustomObject]@{
                    ItemType = $itemType
                    ItemPath = $itemPath
                    ItemName = $itemName
                    HasUniquePermissions = $hasUnique
                })

                # Update progress every 100 items
                if ($i % 100 -eq 0) {
                    $SyncHash.Status = "[$($i + 1) / $totalItems] Processing: $itemName"
                    $SyncHash.Progress = $processProgressOffset + [int](($i / $totalItems) * $processProgressRange)
                }
            }

            return $libResults
        }

        # Main scan logic
        try {
            Import-Module PnP.PowerShell -RequiredVersion 1.12.0 -ErrorAction Stop

            $SyncHash.Status = "Connecting to SharePoint..."
            Connect-PnPOnline -Url $SiteUrl -UseWebLogin

            $results = [System.Collections.ArrayList]::new()

            if ($ScanType -eq "Site") {
                $SyncHash.Status = "Loading site lists..."
                $lists = Get-PnPList -Includes RootFolder | Where-Object {
                    -not $_.Hidden -and
                    ($_.BaseType -eq "DocumentLibrary" -or $_.BaseType -eq "GenericList")
                }
                $totalLists = @($lists).Count
                $listIndex = 0

                foreach ($list in $lists) {
                    if ($SyncHash.IsCancelled) { break }

                    $listIndex++
                    $progressOffset = [int](($listIndex - 1) / $totalLists * 100)
                    $progressRange = [int](100 / $totalLists)

                    $listResults = Scan-Library -LibTitle $list.Title -LibSiteUrl $SiteUrl -ProgressOffset $progressOffset -ProgressRange $progressRange
                    if ($listResults) { [void]$results.AddRange($listResults) }
                }
            }
            elseif ($ScanType -eq "Library") {
                $listResults = Scan-Library -LibTitle $ListTitle -LibSiteUrl $SiteUrl -ProgressOffset 0 -ProgressRange 100
                if ($listResults) { [void]$results.AddRange($listResults) }
            }
            elseif ($ScanType -eq "Folder") {
                # For folder scan, use Get-PnPListItem with PageSize to handle large lists
                $SyncHash.Status = "Loading folder items..."

                $allItems = Get-PnPListItem -List $ListTitle -PageSize 2000 -Fields "FileRef","FileLeafRef","FileDirRef","FSObjType","HasUniqueRoleAssignments"

                # Filter for items under the target folder
                $folderItems = $allItems | Where-Object { $_["FileRef"] -like "$FolderPath*" }
                $totalItems = @($folderItems).Count
                $itemIndex = 0

                $SyncHash.Status = "Processing $totalItems items in folder"

                foreach ($item in $folderItems) {
                    if ($SyncHash.IsCancelled) { break }

                    $itemIndex++
                    $itemType = if ($item["FSObjType"] -eq 1) { "Folder" } else { "File" }
                    $itemPath = $item["FileRef"]
                    $itemName = $item["FileLeafRef"]
                    $hasUnique = $item["HasUniqueRoleAssignments"]

                    [void]$results.Add([PSCustomObject]@{
                        ItemType = $itemType
                        ItemPath = $itemPath
                        ItemName = $itemName
                        HasUniquePermissions = $hasUnique
                    })

                    if ($itemIndex % 100 -eq 0) {
                        $SyncHash.Status = "[$itemIndex / $totalItems] Processing: $itemName"
                        $SyncHash.Progress = [int](($itemIndex / $totalItems) * 100)
                    }
                }
            }

            # Export results
            if (-not $SyncHash.IsCancelled -and $results.Count -gt 0) {
                $SyncHash.Status = "Exporting $($results.Count) entries..."
                $results | Export-Csv -Path $ExportPath -NoTypeInformation -Encoding UTF8
                $SyncHash.Status = "Complete! Exported $($results.Count) entries to $ExportPath"
            }
            elseif ($SyncHash.IsCancelled) {
                $SyncHash.Status = "Scan cancelled."
            }
            else {
                $SyncHash.Status = "Complete. No items found."
            }

            $SyncHash.Results = $results
            $SyncHash.Progress = 100
        }
        catch {
            $SyncHash.Error = $_.Exception.Message
            $SyncHash.Status = "Error: $($_.Exception.Message)"
        }
        finally {
            $SyncHash.IsRunning = $false
            $SyncHash.Complete = $true
            try { Disconnect-PnPOnline -ErrorAction SilentlyContinue } catch {}
        }
    })

    # Add parameters
    [void]$script:PowerShell.AddParameter("ScanType", $ScanType)
    [void]$script:PowerShell.AddParameter("ListTitle", $ListTitle)
    [void]$script:PowerShell.AddParameter("FolderPath", $FolderPath)
    [void]$script:PowerShell.AddParameter("ExportPath", $ExportPath)
    [void]$script:PowerShell.AddParameter("SiteUrl", $SiteUrl)

    # Start async
    $script:AsyncResult = $script:PowerShell.BeginInvoke()
}

function Stop-BackgroundScan {
    $script:SyncHash.IsCancelled = $true
    $script:SyncHash.Status = "Cancelling..."
}

function Update-ScanProgress {
    # Show spinner while running and animate rotation
    if ($script:picSpinner -and -not $script:SyncHash.Complete) {
        $script:picSpinner.Visible = $true
        $script:SpinnerAngle = ($script:SpinnerAngle + 30) % 360
        $script:picSpinner.Invalidate()
    }

    # Update UI from sync hash
    if ($script:lblStatus) {
        $script:lblStatus.Text = $script:SyncHash.Status
    }
    if ($script:progressBar) {
        $progress = $script:SyncHash.Progress
        # Switch from marquee to blocks when we have actual progress
        if ($progress -gt 0 -and $script:progressBar.Style -eq [System.Windows.Forms.ProgressBarStyle]::Marquee) {
            $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Blocks
        }
        if ($script:progressBar.Style -eq [System.Windows.Forms.ProgressBarStyle]::Blocks) {
            $script:progressBar.Value = [math]::Min(100, [math]::Max(0, $progress))
        }
    }

    # Check if complete
    if ($script:SyncHash.Complete) {
        if ($script:Timer) {
            $script:Timer.Stop()
        }

        # Hide spinner
        if ($script:picSpinner) {
            $script:picSpinner.Visible = $false
        }

        # Cleanup runspace
        if ($script:PowerShell) {
            try { $script:PowerShell.EndInvoke($script:AsyncResult) } catch {}
            $script:PowerShell.Dispose()
            $script:PowerShell = $null
        }
        if ($script:Runspace) {
            $script:Runspace.Close()
            $script:Runspace.Dispose()
            $script:Runspace = $null
        }

        # Reset progress bar
        $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Blocks
        $script:progressBar.Value = 100

        # Re-enable buttons
        $script:btnStartScan.Enabled = $true
        $script:btnCancel.Enabled = $false
        $script:btnConnect.Enabled = $true
    }
}

# ============================================================================
# TreeView Functions
# ============================================================================

function Initialize-TreeView {
    param(
        [System.Windows.Forms.TreeView]$TreeView
    )

    $TreeView.Nodes.Clear()

    try {
        $web = Get-PnPWeb
        $rootNode = New-Object System.Windows.Forms.TreeNode
        $rootNode.Text = $web.Title
        $rootNode.Tag = @{ Type = "Site"; Url = $web.ServerRelativeUrl }
        $rootNode.ImageIndex = 0

        $lists = Get-SiteLists

        foreach ($list in $lists) {
            $listNode = New-Object System.Windows.Forms.TreeNode
            $listNode.Text = $list.Title
            $listNode.Tag = @{
                Type = "List"
                Title = $list.Title
                RootFolder = $list.RootFolder.ServerRelativeUrl
                BaseType = $list.BaseType.ToString()
            }
            $listNode.ImageIndex = 1

            # Add dummy node for lazy loading
            $dummyNode = New-Object System.Windows.Forms.TreeNode
            $dummyNode.Text = "Loading..."
            $dummyNode.Tag = @{ Type = "Dummy" }
            $listNode.Nodes.Add($dummyNode) | Out-Null

            $rootNode.Nodes.Add($listNode) | Out-Null
        }

        $TreeView.Nodes.Add($rootNode) | Out-Null
        $rootNode.Expand()
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show("Error loading site structure: $($_.Exception.Message)", "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    }
}

function Start-AsyncFolderLoad {
    param(
        [System.Windows.Forms.TreeNode]$ParentNode
    )

    $tag = $ParentNode.Tag
    $folderPath = ""
    $listTitle = ""

    if ($tag.Type -eq "List") {
        $folderPath = $tag.RootFolder
        $listTitle = $tag.Title
    }
    elseif ($tag.Type -eq "Folder") {
        $folderPath = $tag.FolderPath
        $listTitle = $tag.ListTitle
    }
    else {
        return
    }

    # Update the node to show loading
    $ParentNode.Nodes.Clear()
    $loadingNode = New-Object System.Windows.Forms.TreeNode
    $loadingNode.Text = "Loading..."
    $loadingNode.Tag = @{ Type = "Loading" }
    $ParentNode.Nodes.Add($loadingNode) | Out-Null

    # Reset sync hash
    $script:FolderSyncHash.Folders = @()
    $script:FolderSyncHash.IsComplete = $false
    $script:FolderSyncHash.Error = $null
    $script:FolderSyncHash.ParentNode = $ParentNode
    $script:FolderSyncHash.ListTitle = $listTitle

    # Create runspace
    $script:FolderRunspace = [runspacefactory]::CreateRunspace()
    $script:FolderRunspace.ApartmentState = "STA"
    $script:FolderRunspace.ThreadOptions = "ReuseThread"
    $script:FolderRunspace.Open()
    $script:FolderRunspace.SessionStateProxy.SetVariable("FolderSyncHash", $script:FolderSyncHash)

    # Create PowerShell instance
    $script:FolderPowerShell = [powershell]::Create()
    $script:FolderPowerShell.Runspace = $script:FolderRunspace

    [void]$script:FolderPowerShell.AddScript({
        param($FolderPath, $SiteUrl, $ListTitle)

        try {
            Import-Module PnP.PowerShell -RequiredVersion 1.12.0 -ErrorAction Stop
            Connect-PnPOnline -Url $SiteUrl -UseWebLogin

            $folderList = @()

            # Use Get-PnPListItem with -PageSize to bypass list view threshold
            # This iterates through ALL items in batches, filtering client-side
            # It's slower but it WORKS on large lists
            $allItems = Get-PnPListItem -List $ListTitle -PageSize 2000 -Fields "FileLeafRef","FileRef","FileDirRef","FSObjType"

            foreach ($item in $allItems) {
                # Filter for folders that are immediate children of target path
                if ($item["FSObjType"] -eq 1 -and $item["FileDirRef"] -eq $FolderPath) {
                    $folderName = $item["FileLeafRef"]

                    # Skip system folders
                    if ($folderName -ne "Forms" -and $folderName -notlike "_*") {
                        $folderList += @{
                            Name = $folderName
                            ServerRelativeUrl = $item["FileRef"]
                        }
                    }
                }
            }

            # Sort alphabetically
            $FolderSyncHash.Folders = $folderList | Sort-Object { $_.Name }
        }
        catch {
            $FolderSyncHash.Error = $_.Exception.Message
        }
        finally {
            $FolderSyncHash.IsComplete = $true
            try { Disconnect-PnPOnline -ErrorAction SilentlyContinue } catch {}
        }
    })

    [void]$script:FolderPowerShell.AddParameter("FolderPath", $folderPath)
    [void]$script:FolderPowerShell.AddParameter("SiteUrl", $script:CurrentSiteUrl)
    [void]$script:FolderPowerShell.AddParameter("ListTitle", $listTitle)

    # Start async
    $script:FolderAsyncResult = $script:FolderPowerShell.BeginInvoke()

    # Start timer to check completion
    $script:FolderTimer = New-Object System.Windows.Forms.Timer
    $script:FolderTimer.Interval = 100
    $script:FolderTimer.Add_Tick({ Update-FolderLoadProgress })
    $script:FolderTimer.Start()
}

function Update-FolderLoadProgress {
    # Show spinner while loading and animate rotation
    if ($script:picSpinner -and -not $script:FolderSyncHash.IsComplete) {
        $script:picSpinner.Visible = $true
        $script:SpinnerAngle = ($script:SpinnerAngle + 30) % 360
        $script:picSpinner.Invalidate()
        $script:lblStatus.Text = "Loading folders from library..."
    }

    if ($script:FolderSyncHash.IsComplete) {
        # Hide spinner
        if ($script:picSpinner) {
            $script:picSpinner.Visible = $false
        }
        $script:FolderTimer.Stop()

        # Cleanup runspace
        if ($script:FolderPowerShell) {
            try { $script:FolderPowerShell.EndInvoke($script:FolderAsyncResult) } catch {}
            $script:FolderPowerShell.Dispose()
            $script:FolderPowerShell = $null
        }
        if ($script:FolderRunspace) {
            $script:FolderRunspace.Close()
            $script:FolderRunspace.Dispose()
            $script:FolderRunspace = $null
        }

        # Update tree nodes
        $parentNode = $script:FolderSyncHash.ParentNode
        $listTitle = $script:FolderSyncHash.ListTitle

        $parentNode.Nodes.Clear()

        if ($script:FolderSyncHash.Error) {
            Write-Host "ERROR loading folders: $($script:FolderSyncHash.Error)"
            $errorNode = New-Object System.Windows.Forms.TreeNode
            $errorNode.Text = "(Error loading)"
            $errorNode.Tag = @{ Type = "Error" }
            $parentNode.Nodes.Add($errorNode) | Out-Null
            $script:lblStatus.Text = "Error loading folders: $($script:FolderSyncHash.Error)"
        }
        else {
            foreach ($folder in $script:FolderSyncHash.Folders) {
                $folderNode = New-Object System.Windows.Forms.TreeNode
                $folderNode.Text = $folder.Name
                $folderNode.Tag = @{
                    Type = "Folder"
                    FolderPath = $folder.ServerRelativeUrl
                    ListTitle = $listTitle
                }
                $folderNode.ImageIndex = 2

                # Add dummy node for lazy loading
                $dummyNode = New-Object System.Windows.Forms.TreeNode
                $dummyNode.Text = "Loading..."
                $dummyNode.Tag = @{ Type = "Dummy" }
                $folderNode.Nodes.Add($dummyNode) | Out-Null

                $parentNode.Nodes.Add($folderNode) | Out-Null
            }

            $folderCount = $script:FolderSyncHash.Folders.Count
            $script:lblStatus.Text = "Loaded $folderCount folder(s). Ready."
        }

        # Reset progress bar and cursor
        $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Blocks
        $script:progressBar.Value = 0
        $script:MainForm.Cursor = [System.Windows.Forms.Cursors]::Default
    }
}

# ============================================================================
# WinForms UI
# ============================================================================

# Script-level UI controls for event handler access
$script:MainForm = $null
$script:txtSiteUrl = $null
$script:treeView = $null
$script:rbEntireSite = $null
$script:rbSelectedLibrary = $null
$script:rbSelectedFolder = $null
$script:lblSelection = $null
$script:txtExportPath = $null
$script:lblStatus = $null
$script:progressBar = $null
$script:btnStartScan = $null
$script:btnCancel = $null
$script:btnConnect = $null

function Build-MainForm {
    # Main Form
    $script:MainForm = New-Object System.Windows.Forms.Form
    $script:MainForm.Text = "Find Broken Inheritance - SharePoint Online"
    $script:MainForm.Size = New-Object System.Drawing.Size(900, 650)
    $script:MainForm.StartPosition = "CenterScreen"
    $script:MainForm.FormBorderStyle = "FixedDialog"
    $script:MainForm.MaximizeBox = $false

    # Site URL Label
    $lblSiteUrlLabel = New-Object System.Windows.Forms.Label
    $lblSiteUrlLabel.Text = "Site URL:"
    $lblSiteUrlLabel.Location = New-Object System.Drawing.Point(15, 15)
    $lblSiteUrlLabel.Size = New-Object System.Drawing.Size(60, 20)
    $script:MainForm.Controls.Add($lblSiteUrlLabel)

    # Site URL TextBox
    $script:txtSiteUrl = New-Object System.Windows.Forms.TextBox
    $script:txtSiteUrl.Location = New-Object System.Drawing.Point(80, 12)
    $script:txtSiteUrl.Size = New-Object System.Drawing.Size(680, 20)
    if ($SiteUrl) { $script:txtSiteUrl.Text = $SiteUrl }
    $script:MainForm.Controls.Add($script:txtSiteUrl)

    # Connect Button
    $script:btnConnect = New-Object System.Windows.Forms.Button
    $script:btnConnect.Text = "Connect"
    $script:btnConnect.Location = New-Object System.Drawing.Point(770, 10)
    $script:btnConnect.Size = New-Object System.Drawing.Size(100, 25)
    $script:MainForm.Controls.Add($script:btnConnect)

    # TreeView Group
    $grpTreeView = New-Object System.Windows.Forms.GroupBox
    $grpTreeView.Text = "Site Structure"
    $grpTreeView.Location = New-Object System.Drawing.Point(15, 45)
    $grpTreeView.Size = New-Object System.Drawing.Size(400, 400)
    $script:MainForm.Controls.Add($grpTreeView)

    # TreeView
    $script:treeView = New-Object System.Windows.Forms.TreeView
    $script:treeView.Location = New-Object System.Drawing.Point(10, 20)
    $script:treeView.Size = New-Object System.Drawing.Size(380, 370)
    $grpTreeView.Controls.Add($script:treeView)

    # Scan Scope Group
    $grpScope = New-Object System.Windows.Forms.GroupBox
    $grpScope.Text = "Scan Scope"
    $grpScope.Location = New-Object System.Drawing.Point(430, 45)
    $grpScope.Size = New-Object System.Drawing.Size(440, 160)
    $script:MainForm.Controls.Add($grpScope)

    # Radio Buttons
    $script:rbEntireSite = New-Object System.Windows.Forms.RadioButton
    $script:rbEntireSite.Text = "Entire Site"
    $script:rbEntireSite.Location = New-Object System.Drawing.Point(15, 25)
    $script:rbEntireSite.Size = New-Object System.Drawing.Size(150, 20)
    $script:rbEntireSite.Checked = $true
    $grpScope.Controls.Add($script:rbEntireSite)

    $script:rbSelectedLibrary = New-Object System.Windows.Forms.RadioButton
    $script:rbSelectedLibrary.Text = "Selected Library"
    $script:rbSelectedLibrary.Location = New-Object System.Drawing.Point(15, 50)
    $script:rbSelectedLibrary.Size = New-Object System.Drawing.Size(150, 20)
    $grpScope.Controls.Add($script:rbSelectedLibrary)

    $script:rbSelectedFolder = New-Object System.Windows.Forms.RadioButton
    $script:rbSelectedFolder.Text = "Selected Folder"
    $script:rbSelectedFolder.Location = New-Object System.Drawing.Point(15, 75)
    $script:rbSelectedFolder.Size = New-Object System.Drawing.Size(150, 20)
    $grpScope.Controls.Add($script:rbSelectedFolder)

    # Selection Label
    $script:lblSelection = New-Object System.Windows.Forms.Label
    $script:lblSelection.Text = "Selection: (none)"
    $script:lblSelection.Location = New-Object System.Drawing.Point(15, 105)
    $script:lblSelection.Size = New-Object System.Drawing.Size(410, 45)
    $script:lblSelection.ForeColor = [System.Drawing.Color]::Gray
    $grpScope.Controls.Add($script:lblSelection)

    # Export Path Group
    $grpExport = New-Object System.Windows.Forms.GroupBox
    $grpExport.Text = "Export Path"
    $grpExport.Location = New-Object System.Drawing.Point(430, 215)
    $grpExport.Size = New-Object System.Drawing.Size(440, 80)
    $script:MainForm.Controls.Add($grpExport)

    # Export Path TextBox
    $script:txtExportPath = New-Object System.Windows.Forms.TextBox
    $script:txtExportPath.Location = New-Object System.Drawing.Point(15, 30)
    $script:txtExportPath.Size = New-Object System.Drawing.Size(330, 20)
    $timestamp = Get-Date -Format "yyyy-MM-dd_HH-mm-ss"
    $script:txtExportPath.Text = [System.IO.Path]::Combine($PWD.Path, "BrokenInheritance_$timestamp.csv")
    $grpExport.Controls.Add($script:txtExportPath)

    # Browse Button
    $btnBrowse = New-Object System.Windows.Forms.Button
    $btnBrowse.Text = "Browse..."
    $btnBrowse.Location = New-Object System.Drawing.Point(350, 28)
    $btnBrowse.Size = New-Object System.Drawing.Size(75, 25)
    $grpExport.Controls.Add($btnBrowse)

    # Status Group
    $grpStatus = New-Object System.Windows.Forms.GroupBox
    $grpStatus.Text = "Status"
    $grpStatus.Location = New-Object System.Drawing.Point(15, 455)
    $grpStatus.Size = New-Object System.Drawing.Size(855, 80)
    $script:MainForm.Controls.Add($grpStatus)

    # Spinner PictureBox with custom drawing
    $script:picSpinner = New-Object System.Windows.Forms.PictureBox
    $script:picSpinner.Location = New-Object System.Drawing.Point(15, 22)
    $script:picSpinner.Size = New-Object System.Drawing.Size(18, 18)
    $script:picSpinner.BackColor = [System.Drawing.Color]::Transparent
    $script:picSpinner.Visible = $false

    # Custom paint event for spinning arc
    $script:picSpinner.Add_Paint({
        param($sender, $e)
        $g = $e.Graphics
        $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias

        $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(0, 120, 212), 2)
        $rect = New-Object System.Drawing.Rectangle(2, 2, 12, 12)

        # Draw spinning arc
        $g.DrawArc($pen, $rect, $script:SpinnerAngle, 270)
        $pen.Dispose()
    })
    $grpStatus.Controls.Add($script:picSpinner)

    # Status Label (offset to make room for spinner)
    $script:lblStatus = New-Object System.Windows.Forms.Label
    $script:lblStatus.Text = "Ready. Enter a site URL and click Connect."
    $script:lblStatus.Location = New-Object System.Drawing.Point(40, 25)
    $script:lblStatus.Size = New-Object System.Drawing.Size(800, 20)
    $grpStatus.Controls.Add($script:lblStatus)

    # Progress Bar
    $script:progressBar = New-Object System.Windows.Forms.ProgressBar
    $script:progressBar.Location = New-Object System.Drawing.Point(15, 50)
    $script:progressBar.Size = New-Object System.Drawing.Size(825, 20)
    $script:progressBar.Minimum = 0
    $script:progressBar.Maximum = 100
    $grpStatus.Controls.Add($script:progressBar)

    # Start Scan Button
    $script:btnStartScan = New-Object System.Windows.Forms.Button
    $script:btnStartScan.Text = "Start Scan"
    $script:btnStartScan.Location = New-Object System.Drawing.Point(300, 545)
    $script:btnStartScan.Size = New-Object System.Drawing.Size(120, 35)
    $script:btnStartScan.Enabled = $false
    $script:MainForm.Controls.Add($script:btnStartScan)

    # Cancel Button
    $script:btnCancel = New-Object System.Windows.Forms.Button
    $script:btnCancel.Text = "Cancel"
    $script:btnCancel.Location = New-Object System.Drawing.Point(480, 545)
    $script:btnCancel.Size = New-Object System.Drawing.Size(120, 35)
    $script:btnCancel.Enabled = $false
    $script:MainForm.Controls.Add($script:btnCancel)

    # ============================================================================
    # Event Handlers
    # ============================================================================

    # Connect Button Click
    $script:btnConnect.Add_Click({
        $url = $script:txtSiteUrl.Text.Trim()
        if ([string]::IsNullOrEmpty($url)) {
            [System.Windows.Forms.MessageBox]::Show("Please enter a SharePoint Online site URL.", "Validation Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
            return
        }

        $script:lblStatus.Text = "Connecting to $url..."
        $script:MainForm.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        [System.Windows.Forms.Application]::DoEvents()

        $result = Connect-ToSharePoint -Url $url

        if ($result.Success) {
            $script:lblStatus.Text = "Connected. Loading site structure..."
            [System.Windows.Forms.Application]::DoEvents()

            Initialize-TreeView -TreeView $script:treeView

            $script:btnStartScan.Enabled = $true
            $script:lblStatus.Text = "Connected successfully. Select scan scope and click Start Scan."
        }
        else {
            [System.Windows.Forms.MessageBox]::Show($result.Message, "Connection Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
            $script:lblStatus.Text = "Connection failed."
        }

        $script:MainForm.Cursor = [System.Windows.Forms.Cursors]::Default
    })

    # TreeView BeforeExpand (Lazy Loading)
    $script:treeView.Add_BeforeExpand({
        param($sender, $e)

        $node = $e.Node
        if ($node.Nodes.Count -eq 1 -and $node.Nodes[0].Tag.Type -eq "Dummy") {
            $script:MainForm.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
            $script:lblStatus.Text = "Loading folders..."
            $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Marquee
            Start-AsyncFolderLoad -ParentNode $node
        }
    })

    # TreeView AfterSelect
    $script:treeView.Add_AfterSelect({
        param($sender, $e)

        $node = $e.Node
        $tag = $node.Tag

        if ($tag.Type -eq "List") {
            $script:lblSelection.Text = "Selection: $($tag.Title)"
            $script:rbSelectedLibrary.Checked = $true
        }
        elseif ($tag.Type -eq "Folder") {
            $script:lblSelection.Text = "Selection: $($tag.FolderPath)"
            $script:rbSelectedFolder.Checked = $true
        }
        else {
            $script:lblSelection.Text = "Selection: (site root)"
        }
    })

    # Browse Button Click
    $btnBrowse.Add_Click({
        $saveDialog = New-Object System.Windows.Forms.SaveFileDialog
        $saveDialog.Filter = "CSV files (*.csv)|*.csv|All files (*.*)|*.*"
        $saveDialog.DefaultExt = "csv"
        $saveDialog.FileName = "BrokenInheritance.csv"

        if ($saveDialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $script:txtExportPath.Text = $saveDialog.FileName
        }
    })

    # Start Scan Button Click
    $script:btnStartScan.Add_Click({
        $exportPath = $script:txtExportPath.Text.Trim()
        if ([string]::IsNullOrEmpty($exportPath)) {
            [System.Windows.Forms.MessageBox]::Show("Please specify an export path.", "Validation Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
            return
        }

        # Determine scan type and parameters
        $scanType = ""
        $listTitle = ""
        $folderPath = ""

        if ($script:rbEntireSite.Checked) {
            $scanType = "Site"
        }
        elseif ($script:rbSelectedLibrary.Checked) {
            $selectedNode = $script:treeView.SelectedNode
            if ($selectedNode -and $selectedNode.Tag.Type -eq "List") {
                $scanType = "Library"
                $listTitle = $selectedNode.Tag.Title
            }
            else {
                [System.Windows.Forms.MessageBox]::Show("Please select a library from the tree view.", "Validation Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
                return
            }
        }
        elseif ($script:rbSelectedFolder.Checked) {
            $selectedNode = $script:treeView.SelectedNode
            if ($selectedNode -and $selectedNode.Tag.Type -eq "Folder") {
                $scanType = "Folder"
                $listTitle = $selectedNode.Tag.ListTitle
                $folderPath = $selectedNode.Tag.FolderPath
            }
            else {
                [System.Windows.Forms.MessageBox]::Show("Please select a folder from the tree view.", "Validation Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
                return
            }
        }

        # Disable buttons and set progress bar to marquee
        $script:btnStartScan.Enabled = $false
        $script:btnCancel.Enabled = $true
        $script:btnConnect.Enabled = $false
        $script:progressBar.Value = 0
        $script:progressBar.Style = [System.Windows.Forms.ProgressBarStyle]::Marquee
        $script:lblStatus.Text = "Starting scan..."

        # Create and start the timer for UI updates
        $script:Timer = New-Object System.Windows.Forms.Timer
        $script:Timer.Interval = 200  # Update every 200ms
        $script:Timer.Add_Tick({ Update-ScanProgress })
        $script:Timer.Start()

        # Start background scan
        Start-BackgroundScan -ScanType $scanType -ListTitle $listTitle -FolderPath $folderPath -ExportPath $exportPath -SiteUrl $script:CurrentSiteUrl
    })

    # Cancel Button Click
    $script:btnCancel.Add_Click({
        Stop-BackgroundScan
        $script:lblStatus.Text = "Cancelling..."
        $script:btnCancel.Enabled = $false
    })

    return $script:MainForm
}

# ============================================================================
# Main Entry Point
# ============================================================================

# Check PnP.PowerShell module
$moduleCheck = Test-PnPModuleVersion

if ($moduleCheck.Status -ne "OK") {
    [System.Windows.Forms.MessageBox]::Show($moduleCheck.Message, "Module Check", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)

    if ($moduleCheck.Status -eq "NotInstalled") {
        exit 1
    }
    # For wrong version, show warning but allow user to proceed (they may want to try anyway)
}

# Build and show the form
Build-MainForm
[void]$script:MainForm.ShowDialog()

# Cleanup
if ($script:Connected) {
    try {
        Disconnect-PnPOnline -ErrorAction SilentlyContinue
    }
    catch { }
}
