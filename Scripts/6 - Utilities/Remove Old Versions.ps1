<#
.DESCRIPTION
    This script connects to a SharePoint site collection using PnP PowerShell and processes
    all lists and libraries from the root site and all subsites. It deletes versions based on
    two criteria that work together using an OR logic - if EITHER condition is met, the version
    is deleted. The script can run in reporting mode (default) to preview changes before actual deletion.
#>

# ============================================
# Configuration
# ============================================
$CSVFilePath = ".\Sites.csv"  # CSV file with column "SiteURL"
$OutputFile = ".\SharePoint_Version_Cleanup_Report_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsx"

# ============================================
# Suppress PnP PowerShell warnings
# ============================================
Set-Item -Path Env:PNPPOWERSHELL_UPDATECHECK -Value "off"
# ============================================
# Function to check and install required modules
# ============================================
function Install-RequiredModules {
    param(
        [string[]]$ModuleNames
    )

    foreach ($ModuleName in $ModuleNames) {
        Write-Host "Checking for module: $ModuleName" -ForegroundColor Cyan

        $module = Get-Module -Name $ModuleName -ListAvailable | Where-Object { $_.Version -ge [Version]"1.12.0" }

        if (-not $module) {
            Write-Host "Module $ModuleName (version 1.12.0 or higher) not found. Installing..." -ForegroundColor Yellow
            try {
                Install-Module -Name $ModuleName -MinimumVersion "1.12.0" -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
                Write-Host "Module $ModuleName installed successfully." -ForegroundColor Green
            }
            catch {
                Write-Error "Failed to install module $ModuleName. Error: $_"
                throw
            }
        }
        else {
            Write-Host "Module $ModuleName (version $($module.Version)) is already installed." -ForegroundColor Green
        }
    }
}

# ============================================
# Function to process versions for a single item
# ============================================
function Process-ItemVersions {
    param(
        [Parameter(Mandatory = $true)]
        $Item,

        [Parameter(Mandatory = $true)]
        [int]$MaxVersions,

        [Parameter(Mandatory = $true)]
        [int]$DaysToKeep,

        [Parameter(Mandatory = $true)]
        [bool]$ReportingMode
    )

    $deletedCount = 0
    $totalVersionCount = 0
    $oldestVersionDate = $null
    $newestVersionDate = $null

    try {
        # Skip if item is a folder (folders don't have file versions)
        if ($Item.FileSystemObjectType -eq "Folder") {
            return @{
                DeletedCount = 0
                TotalVersions = 0
                OldestVersionDate = $null
                NewestVersionDate = $null
            }
        }

        # Get all versions for the item
        $versions = Get-PnPProperty -ClientObject $Item -Property Versions

        # Check if versions property exists and has items
        if ($null -eq $versions -or $versions.Count -eq 0) {
            return @{
                DeletedCount = 0
                TotalVersions = 0
                OldestVersionDate = $null
                NewestVersionDate = $null
            }
        }

        $totalVersionCount = $versions.Count

        # Calculate cutoff date
        $cutoffDate = (Get-Date).AddDays(-$DaysToKeep)

        # Get version dates
        $versionDates = @()
        foreach ($version in $versions) {
            $versionDate = $version.Created
            $versionDates += $versionDate
        }

        if ($versionDates.Count -gt 0) {
            $oldestVersionDate = ($versionDates | Measure-Object -Minimum).Minimum
            $newestVersionDate = ($versionDates | Measure-Object -Maximum).Maximum
        }

        # Sort versions by version number (descending - newest first)
        $sortedVersions = $versions | Sort-Object -Property VersionId -Descending

        # Process each version for deletion
        # Note: We start from index 0 (newest) and SKIP the first one (current version cannot be deleted)
        for ($i = 1; $i -lt $sortedVersions.Count; $i++) {
            $version = $sortedVersions[$i]
            $shouldDelete = $false

            # Check if version exceeds maximum count (keep the newest N versions)
            # Since we're skipping index 0 (current version), we adjust the check
            # We want to keep MaxVersions total (including current), so we keep MaxVersions-1 old versions
            if ($i -ge $MaxVersions) {
                $shouldDelete = $true
            }

            # Check if version is older than the specified days
            if ($version.Created -lt $cutoffDate) {
                $shouldDelete = $true
            }

            # Delete the version if criteria met
            if ($shouldDelete) {
                if (-not $ReportingMode) {
                    try {
                        $version.DeleteObject()
                        $Item.Context.ExecuteQuery()
                        $deletedCount++
                    }
                    catch {
                        Write-Warning "Failed to delete version $($version.VersionLabel) for item: $($Item.FieldValues.FileLeafRef). Error: $_"
                    }
                }
                else {
                    # In reporting mode, just count what would be deleted
                    $deletedCount++
                }
            }
        }
    }
    catch {
        Write-Warning "Error processing versions for item: $($Item.FieldValues.FileLeafRef). Error: $_"
    }

    return @{
        DeletedCount = $deletedCount
        TotalVersions = $totalVersionCount
        OldestVersionDate = $oldestVersionDate
        NewestVersionDate = $newestVersionDate
    }
}

# ============================================
# Main Script Execution
# ============================================
try {
    Write-Host "============================================" -ForegroundColor Cyan
    Write-Host "SharePoint Version Cleanup Tool" -ForegroundColor Cyan
    Write-Host "============================================" -ForegroundColor Cyan
    Write-Host ""

    # ============================================
    # Prompt for Configuration Parameters
    # ============================================
    Write-Host "CONFIGURATION" -ForegroundColor Yellow
    Write-Host "============================================" -ForegroundColor Yellow
    Write-Host ""

    # Prompt for Maximum Number of Versions to Keep
    Write-Host "Parameter 1: Maximum Number of Versions to Keep" -ForegroundColor Cyan
    Write-Host "============================================" -ForegroundColor DarkGray
    Write-Host ""
    Write-Host "This parameter controls how many versions to retain per item/file." -ForegroundColor White
    Write-Host ""
    Write-Host "How it works:" -ForegroundColor Yellow
    Write-Host "  • Keeps only the N most recent versions" -ForegroundColor Gray
    Write-Host "  • Older versions beyond this count are deleted" -ForegroundColor Gray
    Write-Host "  • Age doesn't matter - if there are 100 versions and you set this to 50," -ForegroundColor Gray
    Write-Host "    the 50 oldest will be deleted even if they're recent" -ForegroundColor Gray
    Write-Host ""
    Write-Host "Examples:" -ForegroundColor Yellow
    Write-Host "  • 50 (recommended) - Good balance between history and storage" -ForegroundColor Gray
    Write-Host "  • 10 - More aggressive cleanup, less history" -ForegroundColor Gray
    Write-Host "  • 100 - Keep more history, less cleanup" -ForegroundColor Gray
    Write-Host ""
    $MaxVersionsInput = Read-Host "Enter maximum number of versions to keep (press Enter for default: 50)"
    if ([string]::IsNullOrWhiteSpace($MaxVersionsInput)) {
        $MaximumNumberOfVersionsToKeep = 50
    } else {
        $MaximumNumberOfVersionsToKeep = [int]$MaxVersionsInput
    }
    Write-Host "✓ Set to: $MaximumNumberOfVersionsToKeep versions" -ForegroundColor Green
    Write-Host ""
    Write-Host ""

    # Prompt for Delete Versions Older Than Days
    Write-Host "Parameter 2: Delete Versions Older Than (Days)" -ForegroundColor Cyan
    Write-Host "============================================" -ForegroundColor DarkGray
    Write-Host ""
    Write-Host "This parameter controls the age threshold for version deletion." -ForegroundColor White
    Write-Host ""
    Write-Host "How it works:" -ForegroundColor Yellow
    Write-Host "  • Deletes versions older than N days" -ForegroundColor Gray
    Write-Host "  • Version count doesn't matter - if a version is too old, it's deleted" -ForegroundColor Gray
    Write-Host "  • Example: Set to 180 days means any version older than 6 months is deleted" -ForegroundColor Gray
    Write-Host ""
    Write-Host "Examples:" -ForegroundColor Yellow
    Write-Host "  • 180 (recommended) - Keep 6 months of history" -ForegroundColor Gray
    Write-Host "  • 90 - Keep 3 months of history" -ForegroundColor Gray
    Write-Host "  • 365 - Keep 1 year of history" -ForegroundColor Gray
    Write-Host ""
    $OlderThanDaysInput = Read-Host "Enter number of days (press Enter for default: 180)"
    if ([string]::IsNullOrWhiteSpace($OlderThanDaysInput)) {
        $DeleteVersionsOlderThanDays = 180
    } else {
        $DeleteVersionsOlderThanDays = [int]$OlderThanDaysInput
    }
    Write-Host "✓ Set to: $DeleteVersionsOlderThanDays days" -ForegroundColor Green
    Write-Host ""
    Write-Host ""

    # Prompt for Running Mode
    Write-Host "Parameter 3: Running Mode" -ForegroundColor Cyan
    Write-Host "============================================" -ForegroundColor DarkGray
    Write-Host ""
    Write-Host "Choose the running mode:" -ForegroundColor White
    Write-Host ""
    Write-Host "  [1] REPORTING MODE (Recommended for first run)" -ForegroundColor Green
    Write-Host "      • Simulates deletion without making changes" -ForegroundColor Gray
    Write-Host "      • Shows what WOULD be deleted" -ForegroundColor Gray
    Write-Host "      • Generates Excel report" -ForegroundColor Gray
    Write-Host "      • Safe to run anytime" -ForegroundColor Gray
    Write-Host ""
    Write-Host "  [2] DELETION MODE (Use after reviewing report)" -ForegroundColor Red
    Write-Host "      • Actually deletes versions permanently" -ForegroundColor Gray
    Write-Host "      • ⚠️  Changes cannot be undone!" -ForegroundColor Red
    Write-Host "      • Generates Excel report with actual deletions" -ForegroundColor Gray
    Write-Host ""
    $RunningModeInput = Read-Host "Enter your choice (1 or 2, press Enter for default: 1)"
    if ([string]::IsNullOrWhiteSpace($RunningModeInput) -or $RunningModeInput -eq "1") {
        $RunInReportingMode = $true
        Write-Host "✓ Set to: REPORTING MODE (Safe preview)" -ForegroundColor Green
    } else {
        $RunInReportingMode = $false
        Write-Host "✓ Set to: DELETION MODE" -ForegroundColor Red
        Write-Host "  ⚠️  WARNING: Versions will be permanently deleted!" -ForegroundColor Red
    }
    Write-Host ""
    Write-Host ""

    # Display summary of choices
    Write-Host "============================================" -ForegroundColor Yellow
    Write-Host "CONFIGURATION SUMMARY" -ForegroundColor Yellow
    Write-Host "============================================" -ForegroundColor Yellow
    Write-Host "  Maximum Versions to Keep: $MaximumNumberOfVersionsToKeep" -ForegroundColor Cyan
    Write-Host "  Delete Versions Older Than: $DeleteVersionsOlderThanDays days" -ForegroundColor Cyan
    Write-Host "  Running Mode: $(if ($RunInReportingMode) { 'REPORTING (Preview)' } else { 'DELETION (Live)' })" -ForegroundColor $(if ($RunInReportingMode) { "Green" } else { "Red" })
    Write-Host ""
    Write-Host "How these work together (OR logic):" -ForegroundColor Yellow
    Write-Host "  A version is deleted if EITHER condition is true:" -ForegroundColor Gray
    Write-Host "    • It's beyond the $MaximumNumberOfVersionsToKeep newest versions, OR" -ForegroundColor Gray
    Write-Host "    • It's older than $DeleteVersionsOlderThanDays days" -ForegroundColor Gray
    Write-Host "============================================" -ForegroundColor Yellow
    Write-Host ""

    # Check and install required modules
    Write-Host "Step 1: Checking required PowerShell modules..." -ForegroundColor Yellow
    Install-RequiredModules -ModuleNames @("PnP.PowerShell", "ImportExcel")
    Write-Host ""

    # Load sites from CSV
    Write-Host "Step 2: Loading sites from CSV file..." -ForegroundColor Yellow
    if (-not (Test-Path $CSVFilePath)) {
        throw "CSV file not found: $CSVFilePath. Please create a CSV file with a 'SiteURL' column."
    }

    $sitesFromCSV = Import-Csv -Path $CSVFilePath
    if (-not $sitesFromCSV -or $sitesFromCSV.Count -eq 0) {
        throw "No sites found in CSV file: $CSVFilePath"
    }

    if (-not ($sitesFromCSV[0].PSObject.Properties.Name -contains "SiteURL")) {
        throw "CSV file must contain a 'SiteURL' column."
    }

    Write-Host "Loaded $($sitesFromCSV.Count) site(s) from CSV." -ForegroundColor Green
    Write-Host ""

    # Display summary and get confirmation
    Write-Host "============================================" -ForegroundColor Yellow
    Write-Host "SCRIPT EXECUTION PLAN" -ForegroundColor Yellow
    Write-Host "============================================" -ForegroundColor Yellow
    Write-Host ""
    Write-Host "This script will process the following:" -ForegroundColor White
    Write-Host "  • Site Collections to Process: $($sitesFromCSV.Count)" -ForegroundColor Cyan
    Write-Host "  • Max Versions to Keep: $MaximumNumberOfVersionsToKeep" -ForegroundColor Cyan
    Write-Host "  • Delete Versions Older Than: $DeleteVersionsOlderThanDays days" -ForegroundColor Cyan
    Write-Host "  • Running in Reporting Mode: $RunInReportingMode" -ForegroundColor $(if ($RunInReportingMode) { "Green" } else { "Red" })
    Write-Host ""
    Write-Host "Sites to be processed:" -ForegroundColor White
    for ($i = 0; $i -lt $sitesFromCSV.Count; $i++) {
        Write-Host "  $($i + 1). $($sitesFromCSV[$i].SiteURL)" -ForegroundColor Gray
    }
    Write-Host ""

    if (-not $RunInReportingMode) {
        Write-Host "⚠️  WARNING: Running in DELETION mode!" -ForegroundColor Red
        Write-Host "   Versions will be permanently deleted from all sites above!" -ForegroundColor Red
        Write-Host ""
    }

    # Ask for confirmation
    $confirmation = Read-Host "Do you want to proceed? (Y/N)"
    if ($confirmation -ne 'Y' -and $confirmation -ne 'y') {
        Write-Host "Script execution cancelled by user." -ForegroundColor Yellow
        return
    }

    Write-Host ""
    Write-Host "Starting processing..." -ForegroundColor Green
    Write-Host ""

    # Initialize results array
    $results = @()
    $totalVersionsDeleted = 0

    # Process each site collection from CSV
    Write-Host "Step 3: Processing site collections..." -ForegroundColor Yellow
    for ($siteIndex = 0; $siteIndex -lt $sitesFromCSV.Count; $siteIndex++) {
        $currentSite = $sitesFromCSV[$siteIndex]
        $siteURL = $currentSite.SiteURL

        Write-Host ""
        Write-Host "========================================" -ForegroundColor Cyan
        Write-Host "Processing Site $($siteIndex + 1) of $($sitesFromCSV.Count)" -ForegroundColor Cyan
        Write-Host "URL: $siteURL" -ForegroundColor Gray
        Write-Host "========================================" -ForegroundColor Cyan

        try {
            # Connect to the site collection (suppress connection warnings)
            Connect-PnPOnline -Url $siteURL -UseWebLogin -WarningAction SilentlyContinue
            Write-Host "Connected successfully!" -ForegroundColor Green

            # Get all subsites (including root site)
            $subsites = Get-PnPSubWeb -Recurse -IncludeRootWeb
            $totalSiteCount = $subsites.Count
            Write-Host "Found $totalSiteCount subsite(s) to process." -ForegroundColor Green

            # Process each subsite using for loop
            for ($subsiteCounter = 0; $subsiteCounter -lt $totalSiteCount; $subsiteCounter++) {
                $subsite = $subsites[$subsiteCounter]

                # Progress bar for subsites (ID 1)
                $subsiteProgress = (($subsiteCounter + 1) / $totalSiteCount) * 100
                Write-Progress -Id 1 -Activity "Processing Subsites in Site Collection $($siteIndex + 1)" -Status "Subsite $($subsiteCounter + 1) of $totalSiteCount : $($subsite.Title)" -PercentComplete $subsiteProgress

                Write-Host "  Processing subsite $($subsiteCounter + 1) of ${totalSiteCount}: $($subsite.Title)" -ForegroundColor Cyan
                Write-Host "    URL: $($subsite.Url)" -ForegroundColor Gray

                try {
                    # Connect to the subsite (suppress connection warnings)
                    Connect-PnPOnline -Url $subsite.Url -UseWebLogin -WarningAction SilentlyContinue

                    # Get all lists from the subsite
                    $lists = Get-PnPList -Includes ItemCount, RootFolder, BaseTemplate, Description, EnableVersioning, MajorVersionLimit, MajorWithMinorVersionsLimit
                    $totalListCount = $lists.Count

                    Write-Host "    Found $totalListCount list(s)" -ForegroundColor Gray

                    # Process each list using for loop
                    for ($listCounter = 0; $listCounter -lt $totalListCount; $listCounter++) {
                        $list = $lists[$listCounter]

                        # Skip system lists
                        if ($list.Hidden -eq $true) {
                            # Update progress even for skipped items
                            $listProgress = (($listCounter + 1) / $totalListCount) * 100
                            Write-Progress -Id 2 -ParentId 1 -Activity "Processing Lists" -Status "List $($listCounter + 1) of $totalListCount : Skipping $($list.Title)" -PercentComplete $listProgress
                            continue
                        }

                        # Skip specific lists (remove TODO comment if you want to keep these exclusions)
                        if ($list.Title -in @("Assets", "Form Templates", "Site Assets", "Style Library")) {
                            $listProgress = (($listCounter + 1) / $totalListCount) * 100
                            Write-Progress -Id 2 -ParentId 1 -Activity "Processing Lists" -Status "List $($listCounter + 1) of $totalListCount : Skipping $($list.Title)" -PercentComplete $listProgress
                            continue
                        }

                        # Progress bar for lists (ID 2)
                        $listProgress = (($listCounter + 1) / $totalListCount) * 100
                        Write-Progress -Id 2 -ParentId 1 -Activity "Processing Lists" -Status "List $($listCounter + 1) of $totalListCount : $($list.Title)" -PercentComplete $listProgress

                        Write-Host "      Processing list: $($list.Title)" -ForegroundColor White
                        $listUrl = $subsite.Url.TrimEnd('/') + '/' + $list.RootFolder.ServerRelativeUrl.TrimStart('/')

                        $versionsDeleted = 0
                        $itemsProcessed = 0
                        $itemsWithVersions = 0
                        $totalVersionsInList = 0
                        $listOldestVersion = $null
                        $listNewestVersion = $null

                        # Only process lists/libraries that have versioning enabled
                        if ($list.EnableVersioning) {
                            try {
                                # Get all items from the list
                                $items = Get-PnPListItem -List $list -PageSize 500

                                # Check if items were retrieved
                                if ($null -eq $items -or $items.Count -eq 0) {
                                    Write-Host "        No items found in this list" -ForegroundColor DarkGray
                                    continue
                                }

                                $totalItems = $items.Count

                                # Process each item using for loop
                                for ($itemCounter = 0; $itemCounter -lt $totalItems; $itemCounter++) {
                                    $item = $items[$itemCounter]

                                    # Skip null items
                                    if ($null -eq $item) {
                                        continue
                                    }

                                    $itemsProcessed++

                                    # Progress bar for items (ID 3)
                                    $itemName = if ($item.FieldValues.FileLeafRef) { $item.FieldValues.FileLeafRef } else { "Item $($itemCounter + 1)" }
                                    $itemProgress = (($itemCounter + 1) / $totalItems) * 100
                                    Write-Progress -Id 3 -ParentId 2 -Activity "Processing Items" -Status "Item $($itemCounter + 1) of $totalItems : $itemName" -PercentComplete $itemProgress

                                    # Process versions for this item
                                    $versionResult = Process-ItemVersions -Item $item -MaxVersions $MaximumNumberOfVersionsToKeep -DaysToKeep $DeleteVersionsOlderThanDays -ReportingMode $RunInReportingMode

                                    if ($versionResult.TotalVersions -gt 0) {
                                        $itemsWithVersions++
                                        $totalVersionsInList += $versionResult.TotalVersions
                                        $versionsDeleted += $versionResult.DeletedCount

                                        # Track oldest and newest versions across all items
                                        if ($versionResult.OldestVersionDate -and (-not $listOldestVersion -or $versionResult.OldestVersionDate -lt $listOldestVersion)) {
                                            $listOldestVersion = $versionResult.OldestVersionDate
                                        }
                                        if ($versionResult.NewestVersionDate -and (-not $listNewestVersion -or $versionResult.NewestVersionDate -gt $listNewestVersion)) {
                                            $listNewestVersion = $versionResult.NewestVersionDate
                                        }
                                    }
                                }

                                # Clear item progress bar when done with this list
                                Write-Progress -Id 3 -Activity "Processing Items" -Completed

                                Write-Host "        Completed: $itemsProcessed items processed, $versionsDeleted version(s) $(if ($RunInReportingMode) { 'would be' } else { '' }) deleted" -ForegroundColor Green
                            }
                            catch {
                                Write-Warning "Error processing list items: $($list.Title). Error: $_"
                            }
                        }
                        else {
                            Write-Host "        Skipped: Versioning not enabled" -ForegroundColor DarkGray
                        }

                        # Add to results
                        $listInfo = [PSCustomObject]@{
                            "Site Collection URL"          = $siteURL
                            "Web Title"                    = $subsite.Title
                            "Web URL"                      = $subsite.Url
                            "List Title"                   = $list.Title
                            "List URL (Full)"              = $listUrl
                            "List Template"                = $list.BaseTemplate
                            "Versioning Enabled"           = $list.EnableVersioning
                            "Major Version Limit"          = $list.MajorVersionLimit
                            "Major w/ Minor Version Limit" = $list.MajorWithMinorVersionsLimit
                            "Total Items"                  = $list.ItemCount
                            "Items Processed"              = $itemsProcessed
                            "Items With Versions"          = $itemsWithVersions
                            "Total Versions in List"       = $totalVersionsInList
                            "Versions Deleted/Would Delete" = $versionsDeleted
                            "Oldest Version Date"          = $listOldestVersion
                            "Newest Version Date"          = $listNewestVersion
                            "List Description"             = $list.Description
                        }

                        $results += $listInfo
                        $totalVersionsDeleted += $versionsDeleted
                    }

                    # Clear list progress bar when done with this subsite
                    Write-Progress -Id 2 -Activity "Processing Lists" -Completed
                }
                catch {
                    Write-Warning "Error processing subsite: $($subsite.Url). Error: $_"
                }
            }

            # Clear subsite progress bar when done with this site collection
            Write-Progress -Id 1 -Activity "Processing Subsites" -Completed
        }
        catch {
            Write-Warning "Error processing site collection: $siteURL. Error: $_"
        }
    }

    # Clear all progress bars
    Write-Progress -Id 1 -Activity "Processing Subsites" -Completed
    Write-Progress -Id 2 -Activity "Processing Lists" -Completed
    Write-Progress -Id 3 -Activity "Processing Items" -Completed

    Write-Host ""
    Write-Host "Step 4: Exporting results to Excel..." -ForegroundColor Yellow

    if ($results.Count -gt 0) {
        # Export to Excel with conditional formatting
        $excelParams = @{
            Path          = $OutputFile
            AutoSize      = $true
            TableName     = "VersionCleanup"
            TableStyle    = "Medium2"
            FreezeTopRow  = $true
            BoldTopRow    = $true
        }

        $results | Export-Excel @excelParams

        Write-Host "Export completed successfully!" -ForegroundColor Green
        Write-Host ""
        Write-Host "Summary:" -ForegroundColor Cyan
        Write-Host "  Total lists/libraries processed: $($results.Count)" -ForegroundColor Gray
        Write-Host "  Total versions $(if ($RunInReportingMode) { 'that would be' } else { '' }) deleted: $totalVersionsDeleted" -ForegroundColor $(if ($totalVersionsDeleted -gt 0) { "Yellow" } else { "Gray" })
        Write-Host "  Report saved to: $OutputFile" -ForegroundColor Gray
        Write-Host ""

        if ($RunInReportingMode) {
            Write-Host "NOTE: This was a REPORTING run. No versions were actually deleted." -ForegroundColor Green
            Write-Host "      To perform actual deletion, set `$RunInReportingMode = `$false" -ForegroundColor Green
        } else {
            Write-Host "COMPLETED: Versions have been permanently deleted." -ForegroundColor Red
        }
    }else {
        Write-Warning "No lists found to process."
    }

    Write-Host ""
    Write-Host "============================================" -ForegroundColor Cyan
    Write-Host "Script completed successfully!" -ForegroundColor Cyan
    Write-Host "============================================" -ForegroundColor Cyan
}catch {
    Write-Error "An error occurred: $_"
    Write-Error $_.ScriptStackTrace
}finally {
    # Disconnect from SharePoint
    if (Get-PnPConnection -ErrorAction SilentlyContinue) {
        Disconnect-PnPOnline
        Write-Host "Disconnected from SharePoint." -ForegroundColor Gray
    }
}
