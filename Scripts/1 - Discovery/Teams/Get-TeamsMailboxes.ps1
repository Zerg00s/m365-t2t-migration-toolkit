#Requires -Modules ExchangeOnlineManagement, ImportExcel

<#
.SYNOPSIS
    Pre-migration T2T assessment report for Teams-associated mailboxes.

.DESCRIPTION
    Connects to Exchange Online, retrieves all Teams-provisioned Unified Groups,
    pulls mailbox statistics (size, item count, last activity), and exports a
    formatted XLSX report to help determine which Teams mailboxes are active
    and need to be migrated.

.NOTES
    Requires ExchangeOnlineManagement and ImportExcel modules.
    Run as a user with Exchange Online admin permissions.
#>

param(
    [string]$ExportPath = (Join-Path $PSScriptRoot "TeamsMailboxAssessment_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsx")
)

try {
    Write-Host "Connecting to Exchange Online..." -ForegroundColor Cyan
    Connect-ExchangeOnline -ShowBanner:$false

    # --- Step 1: Get all Teams-provisioned Unified Groups ---
    Write-Host "Retrieving Teams-associated groups..." -ForegroundColor Cyan
    $teamsGroups = Get-UnifiedGroup -ResultSize Unlimited |
        Where-Object { $_.ResourceProvisioningOptions -contains "Team" }

    if (-not $teamsGroups) {
        Write-Host "No Teams-associated mailboxes found." -ForegroundColor Yellow
        return
    }

    Write-Host "Found $($teamsGroups.Count) Teams group(s). Collecting mailbox statistics..." -ForegroundColor Green

    # --- Step 2: Gather statistics for each group mailbox ---
    $report = [System.Collections.Generic.List[PSCustomObject]]::new()
    $i = 0

    foreach ($group in $teamsGroups) {
        $i++
        Write-Progress -Activity "Collecting mailbox stats" -Status "$i of $($teamsGroups.Count) - $($group.DisplayName)" -PercentComplete (($i / $teamsGroups.Count) * 100)

        # Get mailbox statistics
        $stats = $null
        try {
            $stats = Get-EXOMailboxStatistics -Identity $group.ExternalDirectoryObjectId -ErrorAction Stop
        }
        catch {
            # Some group mailboxes may not have stats available
        }

        # Get calendar folder statistics
        $calendarItemCount = 0
        try {
            $calFolders = Get-EXOMailboxFolderStatistics -Identity $group.ExternalDirectoryObjectId -FolderScope Calendar -ErrorAction Stop
            if ($calFolders) {
                $calendarItemCount = ($calFolders | Measure-Object -Property ItemsInFolder -Sum).Sum
            }
        }
        catch {
            # Calendar stats may not be available for some group mailboxes
        }

        # Parse sizes to GB for readability
        $totalSizeBytes = 0
        $deletedSizeBytes = 0
        if ($stats) {
            if ($stats.TotalItemSize -and $stats.TotalItemSize.Value) {
                $totalSizeBytes = $stats.TotalItemSize.Value.ToBytes()
            }
            if ($stats.TotalDeletedItemSize -and $stats.TotalDeletedItemSize.Value) {
                $deletedSizeBytes = $stats.TotalDeletedItemSize.Value.ToBytes()
            }
        }

        $totalSizeMB  = [math]::Round($totalSizeBytes / 1MB, 2)
        $totalSizeGB  = [math]::Round($totalSizeBytes / 1GB, 2)
        $deletedSizeMB = [math]::Round($deletedSizeBytes / 1MB, 2)

        # Determine days since last activity
        $lastLogon = $stats.LastLogonTime
        $daysSinceLastActivity = if ($lastLogon) { [math]::Round(((Get-Date) - $lastLogon).TotalDays, 0) } else { $null }

        # Activity status for migration recommendation
        $activityStatus = if (-not $lastLogon) {
            "No Activity Recorded"
        }
        elseif ($daysSinceLastActivity -le 30) {
            "Active (< 30 days)"
        }
        elseif ($daysSinceLastActivity -le 90) {
            "Low Activity (30-90 days)"
        }
        elseif ($daysSinceLastActivity -le 180) {
            "Inactive (90-180 days)"
        }
        else {
            "Stale (> 180 days)"
        }

        # Migration recommendation
        $itemCount = if ($stats) { $stats.ItemCount } else { 0 }
        $migrateRecommendation = if ($activityStatus -eq "Active (< 30 days)") {
            "Migrate"
        }
        elseif ($activityStatus -eq "Low Activity (30-90 days)") {
            "Migrate - Verify with Owner"
        }
        elseif (($activityStatus -in "Inactive (90-180 days)", "Stale (> 180 days)", "No Activity Recorded") -and $calendarItemCount -ge 10) {
            "Review - Has Calendar Events"
        }
        elseif ($itemCount -ge 100 -or $totalSizeMB -gt 0.5) {
            "Review - Has Content"
        }
        else {
            "Skip / Archive"
        }

        $report.Add([PSCustomObject]@{
            "External Dir Object ID" = $group.ExternalDirectoryObjectId
            "Team Name"              = $group.DisplayName
            "Primary SMTP"           = $group.PrimarySmtpAddress
            "Alias"                  = $group.Alias
            "Access Type"            = $group.AccessType
            "Member Count"           = $group.GroupMemberCount
            "Created Date"           = $group.WhenCreated
            "Total Items"            = if ($stats) { $stats.ItemCount } else { "N/A" }
            "Calendar Items"         = $calendarItemCount
            "Total Size (MB)"        = $totalSizeMB
            "Total Size (GB)"        = $totalSizeGB
            "Deleted Items"          = if ($stats) { $stats.DeletedItemCount } else { "N/A" }
            "Deleted Size (MB)"      = $deletedSizeMB
            "Last Activity"          = $lastLogon
            "Days Since Activity"    = $daysSinceLastActivity
            "Activity Status"        = $activityStatus
            "Migration Rec"          = $migrateRecommendation
            "Owners"                 = ($group.ManagedBy -join "; ")
        })
    }

    Write-Progress -Activity "Collecting mailbox stats" -Completed

    # --- Step 3: Export to XLSX with formatting ---
    Write-Host "Generating XLSX report..." -ForegroundColor Cyan

    # Remove existing file to avoid append issues
    if (Test-Path $ExportPath) { Remove-Item $ExportPath -Force }

    # Summary stats
    $totalTeams    = $report.Count
    $activeCount   = ($report | Where-Object { $_."Activity Status" -eq "Active (< 30 days)" }).Count
    $lowCount      = ($report | Where-Object { $_."Activity Status" -eq "Low Activity (30-90 days)" }).Count
    $inactiveCount = ($report | Where-Object { $_."Activity Status" -match "Inactive|Stale" }).Count
    $noActivity    = ($report | Where-Object { $_."Activity Status" -eq "No Activity Recorded" }).Count
    $totalSizeAllGB = [math]::Round(($report | Measure-Object -Property "Total Size (MB)" -Sum).Sum / 1024, 2)
    $calendarCount  = ($report | Where-Object { $_."Calendar Items" -ge 10 }).Count

    $summary = @(
        [PSCustomObject]@{ Metric = "Report Generated";                  Value = (Get-Date -Format "yyyy-MM-dd HH:mm") }
        [PSCustomObject]@{ Metric = "Total Teams Mailboxes";             Value = $totalTeams }
        [PSCustomObject]@{ Metric = "Active (< 30 days)";                Value = $activeCount }
        [PSCustomObject]@{ Metric = "Low Activity (30-90d)";             Value = $lowCount }
        [PSCustomObject]@{ Metric = "Inactive / Stale";                  Value = $inactiveCount }
        [PSCustomObject]@{ Metric = "No Activity Recorded";              Value = $noActivity }
        [PSCustomObject]@{ Metric = "Teams with Calendar Events (>=10)"; Value = $calendarCount }
        [PSCustomObject]@{ Metric = "Total Mailbox Size (GB)";           Value = $totalSizeAllGB }
    )

    # -- Summary sheet --
    $summary | Export-Excel -Path $ExportPath -WorksheetName "Summary" `
        -AutoSize -BoldTopRow -Title "Teams Mailbox Pre-Migration Assessment" `
        -TitleBold -TitleSize 14

    # -- Detail sheet with conditional formatting --
    $cfActive   = New-ConditionalText -Text "Active (< 30 days)"      -BackgroundColor LightGreen  -ConditionalTextColor Black
    $cfLow      = New-ConditionalText -Text "Low Activity (30-90 days)" -BackgroundColor Khaki     -ConditionalTextColor Black
    $cfInactive = New-ConditionalText -Text "Inactive (90-180 days)"  -BackgroundColor LightSalmon -ConditionalTextColor Black
    $cfStale    = New-ConditionalText -Text "Stale (> 180 days)"      -BackgroundColor Salmon      -ConditionalTextColor DarkRed
    $cfNoAct    = New-ConditionalText -Text "No Activity Recorded"    -BackgroundColor LightGray   -ConditionalTextColor Gray

    $cfMigrate  = New-ConditionalText -Text "Migrate"                     -BackgroundColor LightGreen  -ConditionalTextColor Black
    $cfVerify   = New-ConditionalText -Text "Verify with Owner"           -BackgroundColor Khaki       -ConditionalTextColor Black
    $cfCalendar = New-ConditionalText -Text "Review - Has Calendar Events" -BackgroundColor LightBlue  -ConditionalTextColor Black
    $cfReview   = New-ConditionalText -Text "Review - Has Content"        -BackgroundColor LightSalmon -ConditionalTextColor Black
    $cfSkip     = New-ConditionalText -Text "Skip / Archive"              -BackgroundColor LightGray   -ConditionalTextColor Gray

    $report | Sort-Object "Days Since Activity" |
        Export-Excel -Path $ExportPath -WorksheetName "Detail" `
            -AutoSize -AutoFilter -BoldTopRow -FreezeTopRow `
            -ConditionalText $cfActive, $cfLow, $cfInactive, $cfStale, $cfNoAct, $cfMigrate, $cfVerify, $cfCalendar, $cfReview, $cfSkip

    # -- Migrate list (filtered) --
    $migrateList = $report | Where-Object { $_."Migration Rec" -match "Migrate" } | Sort-Object "Team Name"
    if ($migrateList) {
        $migrateList | Export-Excel -Path $ExportPath -WorksheetName "Migrate" `
            -AutoSize -AutoFilter -BoldTopRow -FreezeTopRow
    }

    # -- Skip / Archive list --
    $skipList = $report | Where-Object { $_."Migration Rec" -match "Skip|Review" } | Sort-Object "Days Since Activity" -Descending
    if ($skipList) {
        $skipList | Export-Excel -Path $ExportPath -WorksheetName "Skip or Archive" `
            -AutoSize -AutoFilter -BoldTopRow -FreezeTopRow
    }

    Write-Host ""
    Write-Host "Assessment complete!" -ForegroundColor Green
    Write-Host "  Total Teams:      $totalTeams" -ForegroundColor White
    Write-Host "  Active:           $activeCount" -ForegroundColor Green
    Write-Host "  Low Activity:     $lowCount" -ForegroundColor Yellow
    Write-Host "  Inactive/Stale:   $inactiveCount" -ForegroundColor Red
    Write-Host "  No Activity:      $noActivity" -ForegroundColor Gray
    Write-Host "  Total Size:       $totalSizeAllGB GB" -ForegroundColor White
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
