<#
.SYNOPSIS
    Gets NTFS permissions and ownership for all files and folders recursively.

.DESCRIPTION
    This script reads paths from folders.txt and scans each path recursively,
    exporting a separate report for each folder containing:
    - Full path of each file/folder
    - Item type (File or Folder)
    - Owner
    - Access permissions (Identity, Rights, Access Type, Inherited)

.NOTES
    - Edit folders.txt to add UNC paths (one per line)
    - Can be run from ISE or via the .bat file
    - Compatible with PowerShell 5.1 and later
    - Creates a summary CSV with stats from all folders
#>

# ============================================
# CONFIGURATION
# ============================================

$FoldersFile = Join-Path $PSScriptRoot "folders.txt"
$OutputFolder = Join-Path $PSScriptRoot "Reports"
$IncludeInherited = $true

# ============================================
# DO NOT EDIT BELOW THIS LINE
# ============================================

# Create output folder if it doesn't exist
if (-not (Test-Path $OutputFolder)) {
    New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null
}

# Check if folders.txt exists
if (-not (Test-Path $FoldersFile)) {
    Write-Host "ERROR: folders.txt not found at: $FoldersFile" -ForegroundColor Red
    Write-Host "Please create folders.txt with UNC paths (one per line)" -ForegroundColor Yellow
    Read-Host "Press Enter to exit"
    exit 1
}

# Read folder paths from file
$folderPaths = Get-Content -Path $FoldersFile | Where-Object { $_.Trim() -ne "" -and -not $_.StartsWith("#") }

if ($folderPaths.Count -eq 0) {
    Write-Host "ERROR: No folder paths found in folders.txt" -ForegroundColor Red
    Read-Host "Press Enter to exit"
    exit 1
}

# ============================================
# PRE-FLIGHT CHECK: Validate all folders
# ============================================

Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  PRE-FLIGHT CHECK" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Validating $($folderPaths.Count) folder paths..." -ForegroundColor White
Write-Host ""

$validationErrors = @()
$folderNum = 0

foreach ($folderPath in $folderPaths) {
    $folderNum++
    $folderPath = $folderPath.Trim().TrimEnd('\')
    $folderName = Split-Path -Path $folderPath -Leaf

    Write-Host "  [$folderNum/$($folderPaths.Count)] " -NoNewline

    if (Test-Path -LiteralPath $folderPath) {
        # Check if it's a directory (not a file)
        $item = Get-Item -LiteralPath $folderPath -Force -ErrorAction SilentlyContinue
        if ($item.PSIsContainer) {
            # Try to access the folder
            try {
                $null = Get-ChildItem -LiteralPath $folderPath -Force -ErrorAction Stop | Select-Object -First 1
                Write-Host "[OK]    " -ForegroundColor Green -NoNewline
                Write-Host "$folderName" -ForegroundColor White
            }
            catch {
                Write-Host "[ERROR] " -ForegroundColor Red -NoNewline
                Write-Host "$folderName - Access Denied" -ForegroundColor Yellow
                $validationErrors += [PSCustomObject]@{
                    Path   = $folderPath
                    Reason = "Access Denied - Cannot read folder contents"
                }
            }
        }
        else {
            Write-Host "[ERROR] " -ForegroundColor Red -NoNewline
            Write-Host "$folderName - Not a folder (it's a file)" -ForegroundColor Yellow
            $validationErrors += [PSCustomObject]@{
                Path   = $folderPath
                Reason = "Path points to a file, not a folder"
            }
        }
    }
    else {
        Write-Host "[ERROR] " -ForegroundColor Red -NoNewline
        Write-Host "$folderName - Path not found" -ForegroundColor Yellow
        $validationErrors += [PSCustomObject]@{
            Path   = $folderPath
            Reason = "Path does not exist"
        }
    }
}

Write-Host ""

# If there are validation errors, show them and exit
if ($validationErrors.Count -gt 0) {
    Write-Host "========================================" -ForegroundColor Red
    Write-Host "  VALIDATION FAILED" -ForegroundColor Red
    Write-Host "========================================" -ForegroundColor Red
    Write-Host ""
    Write-Host "$($validationErrors.Count) folder(s) are not accessible:" -ForegroundColor Yellow
    Write-Host ""

    foreach ($validationError in $validationErrors) {
        Write-Host "  Path:   $($validationError.Path)" -ForegroundColor White
        Write-Host "  Reason: $($validationError.Reason)" -ForegroundColor Red
        Write-Host ""
    }

    Write-Host "Please correct the paths in folders.txt and try again." -ForegroundColor Yellow
    Write-Host "File location: $FoldersFile" -ForegroundColor Gray
    Write-Host ""
    Read-Host "Press Enter to exit"
    exit 1
}

Write-Host "========================================" -ForegroundColor Green
Write-Host "  ALL FOLDERS VALIDATED" -ForegroundColor Green
Write-Host "========================================" -ForegroundColor Green
Write-Host "All $($folderPaths.Count) folders are accessible. Starting scan..." -ForegroundColor White
Write-Host ""

# Function to format time span
function Format-TimeSpan {
    param([TimeSpan]$ts)
    if ($ts.TotalHours -ge 1) {
        return "{0:0}h {1:0}m {2:0}s" -f [Math]::Floor($ts.TotalHours), $ts.Minutes, $ts.Seconds
    } elseif ($ts.TotalMinutes -ge 1) {
        return "{0:0}m {1:0}s" -f [Math]::Floor($ts.TotalMinutes), $ts.Seconds
    } else {
        return "{0:0}s" -f $ts.Seconds
    }
}

# Function to format number with commas
function Format-Number {
    param([long]$num)
    return $num.ToString("N0")
}

# Function to recursively get all items (compatible with PS 5.1)
function Get-AllItemsRecursive {
    param([string]$Path)

    $items = [System.Collections.Generic.List[object]]::new()

    try {
        # Add root folder
        $rootDir = Get-Item -LiteralPath $Path -Force -ErrorAction Stop
        $items.Add($rootDir)

        # Get all child items recursively
        $childItems = Get-ChildItem -LiteralPath $Path -Recurse -Force -ErrorAction SilentlyContinue
        foreach ($item in $childItems) {
            $items.Add($item)
        }
    }
    catch {
        Write-Host "Warning: Error accessing some items: $_" -ForegroundColor Yellow
    }

    return $items
}

# Function to get folder path levels (up to 10 levels deep from the base path)
function Get-PathLevels {
    param(
        [string]$FullPath,
        [string]$BasePath,
        [bool]$IsFolder
    )

    # Initialize all levels as empty
    $levels = @{
        Level1  = ""
        Level2  = ""
        Level3  = ""
        Level4  = ""
        Level5  = ""
        Level6  = ""
        Level7  = ""
        Level8  = ""
        Level9  = ""
        Level10 = ""
    }

    # Get the parent folder path (for files, this is the containing folder; for folders, it's the folder itself)
    if (-not $IsFolder) {
        # It's a file, use parent directory
        $currentPath = Split-Path -Path $FullPath -Parent
    } else {
        # It's a folder
        $currentPath = $FullPath
    }

    # Level 1 is always the base path
    $levels.Level1 = $BasePath

    # If the current path is the base path, we're done
    if ($currentPath -eq $BasePath) {
        return $levels
    }

    # Get the relative path from base
    if ($currentPath.Length -le $BasePath.Length) {
        return $levels
    }

    $relativePath = $currentPath.Substring($BasePath.Length).TrimStart('\')

    if ([string]::IsNullOrEmpty($relativePath)) {
        return $levels
    }

    # Split into parts
    $parts = $relativePath -split '\\'

    # Build cumulative paths for each level
    $cumulativePath = $BasePath
    for ($i = 0; $i -lt $parts.Count -and $i -lt 9; $i++) {
        $cumulativePath = Join-Path $cumulativePath $parts[$i]
        $levelNum = $i + 2  # Start at Level2 since Level1 is base
        $levels["Level$levelNum"] = $cumulativePath
    }

    return $levels
}

Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  FILE SHARE PERMISSIONS SCANNER" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Folders to scan: $($folderPaths.Count)" -ForegroundColor White
Write-Host "Output folder:   $OutputFolder" -ForegroundColor White
Write-Host ""

$overallStopwatch = [System.Diagnostics.Stopwatch]::StartNew()
$folderIndex = 0

# Summary collection for all folders
$summaryResults = [System.Collections.Generic.List[PSObject]]::new()

foreach ($folderPath in $folderPaths) {
    $folderIndex++
    $folderPath = $folderPath.Trim().TrimEnd('\')

    # Get folder name for output file
    $folderName = Split-Path -Path $folderPath -Leaf
    $outputFile = Join-Path $OutputFolder "$folderName Permissions Report.csv"

    Write-Host "========================================" -ForegroundColor Yellow
    Write-Host "[$folderIndex/$($folderPaths.Count)] $folderName" -ForegroundColor Yellow
    Write-Host "Path: $folderPath" -ForegroundColor Gray
    Write-Host "========================================" -ForegroundColor Yellow

    # Check if path exists
    if (-not (Test-Path -LiteralPath $folderPath)) {
        Write-Host "ERROR: Path not found or not accessible" -ForegroundColor Red
        Write-Host ""

        # Add error entry to summary
        $summaryResults.Add([PSCustomObject]@{
            FolderName              = $folderName
            FullPath                = $folderPath
            Status                  = "ERROR - Path not found"
            TotalItems              = 0
            TotalFiles              = 0
            TotalFolders            = 0
            TotalPermissionEntries  = 0
            UniqueIdentities        = 0
            UniqueOwners            = 0
            ExplicitPermissions     = 0
            InheritedPermissions    = 0
            AllowEntries            = 0
            DenyEntries             = 0
            AccessErrors            = 0
            ProcessingTime          = "N/A"
            ItemsPerSecond          = 0
            ReportFile              = "N/A"
        })
        continue
    }

    # Phase 1: Count items first for accurate progress
    Write-Host "Counting items..." -ForegroundColor Gray
    $countStopwatch = [System.Diagnostics.Stopwatch]::StartNew()

    try {
        $allItems = Get-AllItemsRecursive -Path $folderPath
        $totalItems = $allItems.Count
    }
    catch {
        Write-Host "ERROR: Cannot enumerate path: $_" -ForegroundColor Red
        Write-Host ""

        # Add error entry to summary
        $summaryResults.Add([PSCustomObject]@{
            FolderName              = $folderName
            FullPath                = $folderPath
            Status                  = "ERROR - Cannot enumerate"
            TotalItems              = 0
            TotalFiles              = 0
            TotalFolders            = 0
            TotalPermissionEntries  = 0
            UniqueIdentities        = 0
            UniqueOwners            = 0
            ExplicitPermissions     = 0
            InheritedPermissions    = 0
            AllowEntries            = 0
            DenyEntries             = 0
            AccessErrors            = 0
            ProcessingTime          = "N/A"
            ItemsPerSecond          = 0
            ReportFile              = "N/A"
        })
        continue
    }

    $countStopwatch.Stop()
    Write-Host "Found $(Format-Number $totalItems) items in $(Format-TimeSpan $countStopwatch.Elapsed)" -ForegroundColor Green
    Write-Host ""

    if ($totalItems -eq 0) {
        Write-Host "No items to process, skipping..." -ForegroundColor Yellow

        # Add empty entry to summary
        $summaryResults.Add([PSCustomObject]@{
            FolderName              = $folderName
            FullPath                = $folderPath
            Status                  = "Empty folder"
            TotalItems              = 0
            TotalFiles              = 0
            TotalFolders            = 0
            TotalPermissionEntries  = 0
            UniqueIdentities        = 0
            UniqueOwners            = 0
            ExplicitPermissions     = 0
            InheritedPermissions    = 0
            AllowEntries            = 0
            DenyEntries             = 0
            AccessErrors            = 0
            ProcessingTime          = "0s"
            ItemsPerSecond          = 0
            ReportFile              = "N/A"
        })
        continue
    }

    # Phase 2: Process items with progress
    $results = [System.Collections.Generic.List[PSObject]]::new()
    $itemCount = 0
    $errorCount = 0
    $fileCount = 0
    $folderCount = 0
    $processStopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    $lastProgressUpdate = [DateTime]::MinValue
    $progressUpdateInterval = [TimeSpan]::FromMilliseconds(250)

    # Track unique identities and owners
    $uniqueIdentities = @{}
    $uniqueOwners = @{}
    $explicitCount = 0
    $inheritedCount = 0
    $allowCount = 0
    $denyCount = 0

    foreach ($item in $allItems) {
        $itemCount++

        # Determine if item is a folder
        $isFolder = $item.PSIsContainer

        # Count files vs folders
        if ($isFolder) {
            $folderCount++
        } else {
            $fileCount++
        }

        # Update progress bar (throttled for performance)
        $now = [DateTime]::Now
        if (($now - $lastProgressUpdate) -ge $progressUpdateInterval -or $itemCount -eq $totalItems) {
            $lastProgressUpdate = $now

            $percentComplete = [math]::Round(($itemCount / $totalItems) * 100, 1)
            $elapsed = $processStopwatch.Elapsed

            # Calculate ETA
            if ($itemCount -gt 0 -and $elapsed.TotalSeconds -gt 0) {
                $itemsPerSecond = $itemCount / $elapsed.TotalSeconds
                $remainingItems = $totalItems - $itemCount
                $etaSeconds = if ($itemsPerSecond -gt 0) { $remainingItems / $itemsPerSecond } else { 0 }
                $eta = [TimeSpan]::FromSeconds($etaSeconds)
                $etaString = Format-TimeSpan $eta
                $speedString = "{0:N0}" -f $itemsPerSecond
            } else {
                $etaString = "Calculating..."
                $speedString = "..."
            }

            $statusMessage = "$(Format-Number $itemCount)/$(Format-Number $totalItems) | Speed: $speedString/sec | ETA: $etaString | Errors: $errorCount"

            Write-Progress -Activity "Processing: $folderName" `
                           -Status $statusMessage `
                           -PercentComplete $percentComplete `
                           -Id 1
        }

        # Get path levels for this item
        $pathLevels = Get-PathLevels -FullPath $item.FullName -BasePath $folderPath -IsFolder $isFolder

        try {
            $acl = Get-Acl -LiteralPath $item.FullName -ErrorAction Stop
            $owner = $acl.Owner
            $accessRules = $acl.Access

            # Track unique owners
            if ($owner -and -not $uniqueOwners.ContainsKey($owner)) {
                $uniqueOwners[$owner] = $true
            }

            # Determine item type
            $itemType = if ($isFolder) { "Folder" } else { "File" }

            if ($accessRules.Count -gt 0) {
                foreach ($rule in $accessRules) {
                    # Skip inherited permissions if not included
                    if (-not $IncludeInherited -and $rule.IsInherited) {
                        continue
                    }

                    # Track stats
                    $identity = $rule.IdentityReference.ToString()
                    if (-not $uniqueIdentities.ContainsKey($identity)) {
                        $uniqueIdentities[$identity] = $true
                    }

                    if ($rule.IsInherited) {
                        $inheritedCount++
                    } else {
                        $explicitCount++
                    }

                    if ($rule.AccessControlType -eq "Allow") {
                        $allowCount++
                    } else {
                        $denyCount++
                    }

                    $results.Add([PSCustomObject]@{
                        FullPath           = $item.FullName
                        ItemType           = $itemType
                        Owner              = $owner
                        Identity           = $identity
                        FileSystemRights   = $rule.FileSystemRights.ToString()
                        AccessControlType  = $rule.AccessControlType.ToString()
                        IsInherited        = $rule.IsInherited
                        InheritanceFlags   = $rule.InheritanceFlags.ToString()
                        PropagationFlags   = $rule.PropagationFlags.ToString()
                        Level1             = $pathLevels.Level1
                        Level2             = $pathLevels.Level2
                        Level3             = $pathLevels.Level3
                        Level4             = $pathLevels.Level4
                        Level5             = $pathLevels.Level5
                        Level6             = $pathLevels.Level6
                        Level7             = $pathLevels.Level7
                        Level8             = $pathLevels.Level8
                        Level9             = $pathLevels.Level9
                        Level10            = $pathLevels.Level10
                    })
                }
            } else {
                # No access rules, still record the item with owner info
                $results.Add([PSCustomObject]@{
                    FullPath           = $item.FullName
                    ItemType           = $itemType
                    Owner              = $owner
                    Identity           = "N/A"
                    FileSystemRights   = "N/A"
                    AccessControlType  = "N/A"
                    IsInherited        = "N/A"
                    InheritanceFlags   = "N/A"
                    PropagationFlags   = "N/A"
                    Level1             = $pathLevels.Level1
                    Level2             = $pathLevels.Level2
                    Level3             = $pathLevels.Level3
                    Level4             = $pathLevels.Level4
                    Level5             = $pathLevels.Level5
                    Level6             = $pathLevels.Level6
                    Level7             = $pathLevels.Level7
                    Level8             = $pathLevels.Level8
                    Level9             = $pathLevels.Level9
                    Level10            = $pathLevels.Level10
                })
            }
        }
        catch {
            $errorCount++

            # Record access denied or other errors
            $itemType = if ($isFolder) { "Folder" } else { "File" }

            $results.Add([PSCustomObject]@{
                FullPath           = $item.FullName
                ItemType           = $itemType
                Owner              = "ACCESS DENIED"
                Identity           = "ERROR"
                FileSystemRights   = $_.Exception.Message
                AccessControlType  = "N/A"
                IsInherited        = "N/A"
                InheritanceFlags   = "N/A"
                PropagationFlags   = "N/A"
                Level1             = $pathLevels.Level1
                Level2             = $pathLevels.Level2
                Level3             = $pathLevels.Level3
                Level4             = $pathLevels.Level4
                Level5             = $pathLevels.Level5
                Level6             = $pathLevels.Level6
                Level7             = $pathLevels.Level7
                Level8             = $pathLevels.Level8
                Level9             = $pathLevels.Level9
                Level10            = $pathLevels.Level10
            })
        }
    }

    Write-Progress -Activity "Processing: $folderName" -Completed -Id 1
    $processStopwatch.Stop()

    # Phase 3: Export to CSV
    Write-Host "Exporting $(Format-Number $results.Count) permission entries..." -ForegroundColor Gray
    $exportStopwatch = [System.Diagnostics.Stopwatch]::StartNew()

    $results | Export-Csv -LiteralPath $outputFile -NoTypeInformation -Encoding UTF8

    $exportStopwatch.Stop()

    # Summary for this folder
    $totalTime = $countStopwatch.Elapsed + $processStopwatch.Elapsed + $exportStopwatch.Elapsed
    $avgSpeed = if ($processStopwatch.Elapsed.TotalSeconds -gt 0) { [math]::Round($itemCount / $processStopwatch.Elapsed.TotalSeconds) } else { 0 }

    # Add to summary collection
    $summaryResults.Add([PSCustomObject]@{
        FolderName              = $folderName
        FullPath                = $folderPath
        Status                  = "Completed"
        TotalItems              = $itemCount
        TotalFiles              = $fileCount
        TotalFolders            = $folderCount
        TotalPermissionEntries  = $results.Count
        UniqueIdentities        = $uniqueIdentities.Count
        UniqueOwners            = $uniqueOwners.Count
        ExplicitPermissions     = $explicitCount
        InheritedPermissions    = $inheritedCount
        AllowEntries            = $allowCount
        DenyEntries             = $denyCount
        AccessErrors            = $errorCount
        ProcessingTime          = Format-TimeSpan $totalTime
        ItemsPerSecond          = $avgSpeed
        ReportFile              = $outputFile
    })

    Write-Host ""
    Write-Host "COMPLETED: $folderName" -ForegroundColor Green
    Write-Host "  Items:       $(Format-Number $itemCount) ($fileCount files, $folderCount folders)" -ForegroundColor White
    Write-Host "  Permissions: $(Format-Number $results.Count) ($explicitCount explicit, $inheritedCount inherited)" -ForegroundColor White
    Write-Host "  Identities:  $(Format-Number $uniqueIdentities.Count) unique users/groups" -ForegroundColor White
    Write-Host "  Owners:      $(Format-Number $uniqueOwners.Count) unique owners" -ForegroundColor White
    Write-Host "  Errors:      $(Format-Number $errorCount)" -ForegroundColor $(if ($errorCount -gt 0) { "Yellow" } else { "White" })
    Write-Host "  Time:        $(Format-TimeSpan $totalTime) ($(Format-Number $avgSpeed) items/sec)" -ForegroundColor White
    Write-Host "  Output:      $outputFile" -ForegroundColor Cyan
    Write-Host ""
}

$overallStopwatch.Stop()

# Export summary CSV
$timestamp = Get-Date -Format "yyyy-MM-dd_HH-mm-ss"
$summaryFile = Join-Path $OutputFolder "_SUMMARY_$timestamp.csv"
$summaryResults | Export-Csv -LiteralPath $summaryFile -NoTypeInformation -Encoding UTF8

# Calculate totals for display
$totalItemsAll = ($summaryResults | Measure-Object -Property TotalItems -Sum).Sum
$totalFilesAll = ($summaryResults | Measure-Object -Property TotalFiles -Sum).Sum
$totalFoldersAll = ($summaryResults | Measure-Object -Property TotalFolders -Sum).Sum
$totalPermissionsAll = ($summaryResults | Measure-Object -Property TotalPermissionEntries -Sum).Sum
$totalErrorsAll = ($summaryResults | Measure-Object -Property AccessErrors -Sum).Sum
$completedCount = ($summaryResults | Where-Object { $_.Status -eq "Completed" }).Count

Write-Host ""
Write-Host "========================================" -ForegroundColor Green
Write-Host "  ALL SCANS COMPLETE" -ForegroundColor Green
Write-Host "========================================" -ForegroundColor Green
Write-Host ""
Write-Host "GRAND TOTALS:" -ForegroundColor Cyan
Write-Host "  Folders scanned:   $completedCount / $($folderPaths.Count)" -ForegroundColor White
Write-Host "  Total items:       $(Format-Number $totalItemsAll)" -ForegroundColor White
Write-Host "  Total files:       $(Format-Number $totalFilesAll)" -ForegroundColor White
Write-Host "  Total folders:     $(Format-Number $totalFoldersAll)" -ForegroundColor White
Write-Host "  Total permissions: $(Format-Number $totalPermissionsAll)" -ForegroundColor White
Write-Host "  Total errors:      $(Format-Number $totalErrorsAll)" -ForegroundColor $(if ($totalErrorsAll -gt 0) { "Yellow" } else { "White" })
Write-Host "  Total time:        $(Format-TimeSpan $overallStopwatch.Elapsed)" -ForegroundColor White
Write-Host ""
Write-Host "OUTPUT:" -ForegroundColor Cyan
Write-Host "  Reports folder: $OutputFolder" -ForegroundColor White
Write-Host "  Summary file:   $summaryFile" -ForegroundColor Yellow
Write-Host ""
Read-Host "Press Enter to exit"
