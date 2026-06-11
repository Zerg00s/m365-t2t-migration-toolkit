#Requires -Modules ExchangeOnlineManagement, ImportExcel

<#
.SYNOPSIS
    Detailed folder-level breakdown report for all M365 Group mailboxes.

.DESCRIPTION
    Connects to Exchange Online, retrieves all Unified Groups (M365 Groups),
    pulls mailbox folder statistics to show a detailed breakdown of content types:
    Inbox, Sent Items, Calendar, Contacts, Tasks, Conversation History,
    Teams Chat, Deleted Items, and more.

    Includes a "Has Teams" column to distinguish Teams-connected groups.

    Produces a Summary sheet (one row per Group with columns per folder type),
    a Folder Detail sheet (one row per folder per Group), and a Totals sheet.

.NOTES
    Requires ExchangeOnlineManagement and ImportExcel modules.
    Run as a user with Exchange Online admin permissions.
#>

param(
    [string]$ExportPath = (Join-Path $PSScriptRoot "M365GroupMailboxDetailed_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsx")
)

# Folders we want to track as separate columns in the summary
$TrackedFolders = @(
    "Inbox",
    "Sent Items",
    "Drafts",
    "Calendar",
    "Contacts",
    "Tasks",
    "Conversation History",
    "Team Chat",
    "Files",
    "Deleted Items",
    "Recoverable Items"
)

function Format-Size {
    param([long]$Bytes)
    if ($Bytes -ge 1GB) { return "{0:N2} GB" -f ($Bytes / 1GB) }
    if ($Bytes -ge 1MB) { return "{0:N2} MB" -f ($Bytes / 1MB) }
    if ($Bytes -ge 1KB) { return "{0:N1} KB" -f ($Bytes / 1KB) }
    return "$Bytes B"
}

try {
    Write-Host "Connecting to Exchange Online..." -ForegroundColor Cyan
    Connect-ExchangeOnline -ShowBanner:$false

    # --- Step 1: Get all Unified Groups (M365 Groups) ---
    Write-Host "Retrieving all M365 Groups..." -ForegroundColor Cyan
    $allGroups = Get-UnifiedGroup -ResultSize Unlimited

    if (-not $allGroups) {
        Write-Host "No M365 Groups found." -ForegroundColor Yellow
        return
    }

    Write-Host "Found $($allGroups.Count) M365 Group(s). Collecting folder statistics..." -ForegroundColor Green

    # --- Step 2: Gather folder-level statistics ---
    $summaryRows = [System.Collections.Generic.List[PSCustomObject]]::new()
    $folderDetailRows = [System.Collections.Generic.List[PSCustomObject]]::new()
    $i = 0

    foreach ($group in $allGroups) {
        $i++
        $groupName = $group.DisplayName
        $groupId = $group.ExternalDirectoryObjectId
        $hasTeams = if ($group.ResourceProvisioningOptions -contains "Team") { "Yes" } else { "No" }
        Write-Progress -Activity "Collecting folder stats" -Status "$i of $($allGroups.Count) - $groupName" -PercentComplete (($i / $allGroups.Count) * 100)

        # Get overall mailbox stats first
        $mailboxStats = $null
        try {
            $mailboxStats = Get-EXOMailboxStatistics -Identity $groupId -ErrorAction Stop
        } catch { }

        $totalSizeBytes = 0
        $totalItems = 0
        $lastLogon = $null
        if ($mailboxStats) {
            if ($mailboxStats.TotalItemSize -and $mailboxStats.TotalItemSize.Value) {
                $totalSizeBytes = $mailboxStats.TotalItemSize.Value.ToBytes()
            }
            $totalItems = $mailboxStats.ItemCount
            $lastLogon = $mailboxStats.LastLogonTime
        }

        # Get folder-level statistics
        $folderStats = @()
        try {
            $folderStats = Get-EXOMailboxFolderStatistics -Identity $groupId -ErrorAction Stop
        } catch {
            Write-Host "  Could not get folder stats for $groupName : $($_.Exception.Message)" -ForegroundColor Red
        }

        # Build a lookup of folder name -> stats
        # Some folders appear multiple times (subfolders), so aggregate by FolderType or Name
        $folderLookup = @{}
        # Track newest/oldest dates for key folders
        $lastReceivedDate = $null   # from Inbox
        $lastSentDate = $null       # from Sent Items
        $lastCalendarDate = $null   # from Calendar
        $lastTeamChatDate = $null   # from Team Chat

        foreach ($folder in $folderStats) {
            $folderName = $folder.Name
            $folderType = $folder.FolderType
            $itemCount = $folder.ItemsInFolder
            $sizeBytes = 0
            if ($folder.FolderSize) {
                # FolderSize is a string like "1.234 MB (1,294,123 bytes)"
                $match = [regex]::Match($folder.FolderSize.ToString(), '\(([0-9,]+) bytes?\)')
                if ($match.Success) {
                    $sizeBytes = [long]($match.Groups[1].Value -replace ',', '')
                }
            }

            # Capture newest/oldest item dates
            $newestDate = $folder.NewestItemReceivedDate
            $oldestDate = $folder.OldestItemReceivedDate

            # Track dates for key folders (use top-level folder match)
            if ($folderName -eq "Inbox" -or $folderType -eq "Inbox") {
                if ($newestDate -and (-not $lastReceivedDate -or $newestDate -gt $lastReceivedDate)) {
                    $lastReceivedDate = $newestDate
                }
            }
            if ($folderName -eq "Sent Items" -or $folderType -eq "SentItems") {
                if ($newestDate -and (-not $lastSentDate -or $newestDate -gt $lastSentDate)) {
                    $lastSentDate = $newestDate
                }
            }
            if ($folderName -eq "Calendar" -or $folderType -eq "Calendar") {
                if ($newestDate -and (-not $lastCalendarDate -or $newestDate -gt $lastCalendarDate)) {
                    $lastCalendarDate = $newestDate
                }
            }
            if ($folderName -eq "Team Chat" -or $folderType -eq "TeamChat") {
                if ($newestDate -and (-not $lastTeamChatDate -or $newestDate -gt $lastTeamChatDate)) {
                    $lastTeamChatDate = $newestDate
                }
            }

            # Add to folder detail
            $folderDetailRows.Add([PSCustomObject]@{
                "Group Name"          = $groupName
                "Mailbox Address"     = $group.PrimarySmtpAddress
                "Has Teams"           = $hasTeams
                "Folder Name"         = $folderName
                "Folder Path"         = $folder.FolderPath
                "Folder Type"         = $folderType
                "Items"               = $itemCount
                "Size (Bytes)"        = $sizeBytes
                "Size"                = Format-Size $sizeBytes
                "Newest Item Date"    = $newestDate
                "Oldest Item Date"    = $oldestDate
            })

            # Aggregate into tracked folder categories
            # Match by folder name (case-insensitive) or by known folder types
            $matchedTracker = $null
            foreach ($tracked in $TrackedFolders) {
                if ($folderName -eq $tracked) {
                    $matchedTracker = $tracked
                    break
                }
            }
            # Also map common FolderType values
            if (-not $matchedTracker) {
                switch ($folderType) {
                    "Inbox"               { $matchedTracker = "Inbox" }
                    "SentItems"           { $matchedTracker = "Sent Items" }
                    "Drafts"              { $matchedTracker = "Drafts" }
                    "Calendar"            { $matchedTracker = "Calendar" }
                    "Contacts"            { $matchedTracker = "Contacts" }
                    "Tasks"               { $matchedTracker = "Tasks" }
                    "ConversationHistory" { $matchedTracker = "Conversation History" }
                    "TeamChat"            { $matchedTracker = "Team Chat" }
                    "DeletedItems"        { $matchedTracker = "Deleted Items" }
                    "RecoverableItems"    { $matchedTracker = "Recoverable Items" }
                }
            }

            if ($matchedTracker) {
                if (-not $folderLookup.ContainsKey($matchedTracker)) {
                    $folderLookup[$matchedTracker] = @{ Items = 0; SizeBytes = 0 }
                }
                $folderLookup[$matchedTracker].Items += $itemCount
                $folderLookup[$matchedTracker].SizeBytes += $sizeBytes
            }
        }

        # Calculate "Other" bucket (items not in tracked folders)
        $trackedItems = 0
        $trackedSizeBytes = 0
        foreach ($tracked in $TrackedFolders) {
            if ($folderLookup.ContainsKey($tracked)) {
                $trackedItems += $folderLookup[$tracked].Items
                $trackedSizeBytes += $folderLookup[$tracked].SizeBytes
            }
        }
        $otherItems = [math]::Max(0, $totalItems - $trackedItems)

        # Days since last activity
        $daysSinceActivity = if ($lastLogon) { [math]::Round(((Get-Date) - $lastLogon).TotalDays, 0) } else { $null }
        $activityStatus = if (-not $lastLogon) { "No Activity" }
            elseif ($daysSinceActivity -le 30) { "Active" }
            elseif ($daysSinceActivity -le 90) { "Low Activity" }
            else { "Inactive" }

        # Build summary row with one column per tracked folder
        $row = [ordered]@{
            "Group Name"          = $groupName
            "Primary SMTP"        = $group.PrimarySmtpAddress
            "Has Teams"           = $hasTeams
            "Access Type"         = $group.AccessType
            "Total Items"         = $totalItems
            "Total Size"          = Format-Size $totalSizeBytes
            "Total Size (MB)"     = [math]::Round($totalSizeBytes / 1MB, 2)
            "Last Activity"       = $lastLogon
            "Days Since Activity" = $daysSinceActivity
            "Activity Status"     = $activityStatus
            "Last Received"       = $lastReceivedDate
            "Last Sent"           = $lastSentDate
            "Last Calendar Item"  = $lastCalendarDate
            "Last Team Chat"      = $lastTeamChatDate
        }

        foreach ($tracked in $TrackedFolders) {
            $items = if ($folderLookup.ContainsKey($tracked)) { $folderLookup[$tracked].Items } else { 0 }
            $size  = if ($folderLookup.ContainsKey($tracked)) { Format-Size $folderLookup[$tracked].SizeBytes } else { "0 B" }
            $row["$tracked Items"] = $items
            $row["$tracked Size"]  = $size
        }

        $row["Other Items"] = $otherItems
        $row["Total Folders"] = $folderStats.Count

        $summaryRows.Add([PSCustomObject]$row)

        $lastRecvStr = if ($lastReceivedDate) { $lastReceivedDate.ToString('yyyy-MM-dd') } else { 'N/A' }
        $lastSentStr = if ($lastSentDate) { $lastSentDate.ToString('yyyy-MM-dd') } else { 'N/A' }
        $inboxItems = if ($folderLookup.ContainsKey('Inbox')) { $folderLookup['Inbox'].Items } else { 0 }
        $sentItems  = if ($folderLookup.ContainsKey('Sent Items')) { $folderLookup['Sent Items'].Items } else { 0 }
        $teamsFlag = if ($hasTeams -eq "Yes") { " [Teams]" } else { "" }
        Write-Host "  $groupName$teamsFlag - Items: $totalItems, Folders: $($folderStats.Count), Inbox: $inboxItems, Sent: $sentItems, Last Received: $lastRecvStr, Last Sent: $lastSentStr" -ForegroundColor DarkGray
    }

    Write-Progress -Activity "Collecting folder stats" -Completed

    # --- Step 3: Build totals ---
    $totalsRows = [System.Collections.Generic.List[PSCustomObject]]::new()
    foreach ($tracked in $TrackedFolders) {
        $colName = "$tracked Items"
        $totalItemsForFolder = ($summaryRows | Measure-Object -Property $colName -Sum -ErrorAction SilentlyContinue).Sum
        $totalsRows.Add([PSCustomObject]@{
            "Content Type"       = $tracked
            "Total Items"        = $totalItemsForFolder
            "Groups With Content" = ($summaryRows | Where-Object { $_.$colName -gt 0 }).Count
        })
    }
    $totalsRows.Add([PSCustomObject]@{
        "Content Type"       = "Other"
        "Total Items"        = ($summaryRows | Measure-Object -Property "Other Items" -Sum).Sum
        "Groups With Content" = ($summaryRows | Where-Object { $_."Other Items" -gt 0 }).Count
    })

    # --- Step 4: Export to XLSX ---
    Write-Host "Generating XLSX report..." -ForegroundColor Cyan

    if (Test-Path $ExportPath) { Remove-Item $ExportPath -Force }

    # Conditional formatting
    $cfActive   = New-ConditionalText -Text "Active"       -BackgroundColor LightGreen  -ConditionalTextColor Black
    $cfLow      = New-ConditionalText -Text "Low Activity"  -BackgroundColor Khaki       -ConditionalTextColor Black
    $cfInactive = New-ConditionalText -Text "Inactive"      -BackgroundColor LightSalmon -ConditionalTextColor Black
    $cfNoAct    = New-ConditionalText -Text "No Activity"   -BackgroundColor LightGray   -ConditionalTextColor Gray

    # Summary sheet - one row per Group with folder breakdown columns
    $summaryRows | Sort-Object "Total Items" -Descending |
        Export-Excel -Path $ExportPath -WorksheetName "Summary" `
            -AutoSize -AutoFilter -BoldTopRow -FreezeTopRow `
            -ConditionalText $cfActive, $cfLow, $cfInactive, $cfNoAct

    # Totals sheet - aggregate by content type
    $totalsRows | Export-Excel -Path $ExportPath -WorksheetName "Content Totals" `
        -AutoSize -BoldTopRow -TableName "ContentTotals"

    # Folder Detail sheet - every folder from every Group
    $folderDetailRows | Sort-Object "Group Name", "Folder Path" |
        Export-Excel -Path $ExportPath -WorksheetName "Folder Detail" `
            -AutoSize -AutoFilter -BoldTopRow -FreezeTopRow

    # --- Step 5: Console summary ---
    $teamsCount = ($allGroups | Where-Object { $_.ResourceProvisioningOptions -contains "Team" }).Count
    $nonTeamsCount = $allGroups.Count - $teamsCount

    Write-Host ""
    Write-Host "Detailed report complete!" -ForegroundColor Green
    Write-Host "  Total M365 Groups:  $($allGroups.Count) ($teamsCount with Teams, $nonTeamsCount without)" -ForegroundColor White
    Write-Host "  Total Items:  $(($summaryRows | Measure-Object -Property 'Total Items' -Sum).Sum)" -ForegroundColor White
    Write-Host "  Total Folders: $(($summaryRows | Measure-Object -Property 'Total Folders' -Sum).Sum)" -ForegroundColor White
    Write-Host ""

    # Print content type breakdown
    Write-Host "  Content Type Breakdown:" -ForegroundColor Cyan
    foreach ($row in $totalsRows) {
        $ct = $row."Content Type"
        $items = $row."Total Items"
        $groups = $row."Groups With Content"
        if ($items -gt 0) {
            Write-Host "    $($ct.PadRight(25)) $($items.ToString().PadLeft(6)) items across $groups group(s)" -ForegroundColor White
        }
    }

    Write-Host ""
    Write-Host "Report saved to: $ExportPath" -ForegroundColor Green
}
catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host $_.ScriptStackTrace -ForegroundColor DarkRed
    exit 1
}
finally {
    Write-Host "Disconnecting from Exchange Online..." -ForegroundColor Cyan
    Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue
}
