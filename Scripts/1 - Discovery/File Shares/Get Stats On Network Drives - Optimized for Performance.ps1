<#
.SYNOPSIS
    Optimized script to get statistics on network drives using queue-based enumeration

.DESCRIPTION
    This script uses a queue-based approach with EnumerateFiles/EnumerateDirectories
    for optimal performance when scanning large network drives. It avoids loading
    all items into memory at once and processes directories iteratively.

.NOTES
    Performance improvements:
    - Uses queue-based directory traversal instead of Get-ChildItem -Recurse
    - Uses EnumerateFiles/EnumerateDirectories for streaming results
    - Skips reparse points (junctions, symbolic links) to avoid loops
    - Processes items as they're discovered rather than collecting all first
#>

# Load the CSV file containing the paths
Set-Location "C:\Migration\PowerShell"
$paths = Import-Csv -Path "Wave2-C.csv"

# Initialize the results array
$results = [System.Collections.Generic.List[PSCustomObject]]::new()

# Total number of paths
$totalPaths = $paths.Count

# Function to get directory statistics using queue-based enumeration
function Get-DirectoryStats {
    param (
        [string]$RootPath
    )

    # Initialize counters
    $stats = @{
        TotalSize = 0L
        FileCount = 0
        FolderCount = 0
        ErrorPaths = [System.Collections.Generic.List[string]]::new()
    }

    # Check if the root path exists
    if (-not (Test-Path -LiteralPath $RootPath)) {
        Write-Warning "Path does not exist: $RootPath"
        return $stats
    }

    # Initialize the queue with the root directory
    $queue = [System.Collections.Generic.Queue[System.IO.DirectoryInfo]]::new()

    try {
        $rootDir = [System.IO.DirectoryInfo]::new($RootPath)
        $queue.Enqueue($rootDir)
    }
    catch {
        Write-Warning "Cannot access root path: $RootPath - $_"
        $stats.ErrorPaths.Add($RootPath)
        return $stats
    }

    # Process directories from the queue
    while ($queue.Count -gt 0) {
        $currentDir = $queue.Dequeue()

        try {
            # Skip if it's a reparse point (junction, symbolic link, etc.)
            if ($currentDir.Attributes.HasFlag([System.IO.FileAttributes]::ReparsePoint)) {
                Write-Verbose "Skipping reparse point: $($currentDir.FullName)"
                continue
            }

            # Count this folder (but not the root folder itself)
            if ($currentDir.FullName -ne $RootPath) {
                $stats.FolderCount++
            }

            # Enumerate and queue subdirectories
            foreach ($subDir in $currentDir.EnumerateDirectories()) {
                if (-not $subDir.Attributes.HasFlag([System.IO.FileAttributes]::ReparsePoint)) {
                    $queue.Enqueue($subDir)
                }
            }

            # Enumerate and process files
            foreach ($file in $currentDir.EnumerateFiles()) {
                try {
                    # Skip if it's a reparse point
                    if (-not $file.Attributes.HasFlag([System.IO.FileAttributes]::ReparsePoint)) {
                        $stats.TotalSize += $file.Length
                        $stats.FileCount++
                    }
                }
                catch {
                    # Handle individual file access errors
                    Write-Verbose "Cannot access file: $($file.FullName) - $_"
                }
            }
        }
        catch {
            # Handle directory access errors
            Write-Verbose "Cannot access directory: $($currentDir.FullName) - $_"
            $stats.ErrorPaths.Add($currentDir.FullName)
        }
    }

    return $stats
}

# Process each path
for ($i = 0; $i -lt $totalPaths; $i++) {
    $path = $paths[$i].Path

    # Display current path being processed
    Write-Host "Processing: $path" -ForegroundColor Cyan

    # Start timer for this path
    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()

    # Get statistics for the path
    $stats = Get-DirectoryStats -RootPath $path

    # Stop timer
    $stopwatch.Stop()

    # Convert size to GB
    $sizeInGB = [math]::Round($stats.TotalSize / 1GB, 2)

    # Create result object
    $result = [PSCustomObject]@{
        Path = $path
        SizeOnDiskGB = $sizeInGB
        Files = $stats.FileCount
        Folders = $stats.FolderCount
        ProcessingTimeSeconds = [math]::Round($stopwatch.Elapsed.TotalSeconds, 2)
        ErrorCount = $stats.ErrorPaths.Count
    }

    # Add to results
    $results.Add($result)

    # Display summary for this path
    Write-Host "  Size: $sizeInGB GB | Files: $($stats.FileCount) | Folders: $($stats.FolderCount) | Time: $([math]::Round($stopwatch.Elapsed.TotalSeconds, 2))s" -ForegroundColor Green

    if ($stats.ErrorPaths.Count -gt 0) {
        Write-Host "  Errors: $($stats.ErrorPaths.Count) paths could not be accessed" -ForegroundColor Yellow
    }

    # Display progress
    $percentComplete = (($i + 1) / $totalPaths) * 100
    Write-Progress -Activity "Processing Network Paths" -Status "Path $($i + 1) of $totalPaths / $path" -PercentComplete $percentComplete
}

# Clear progress bar
Write-Progress -Activity "Processing Network Paths" -Completed

# Export the results to a new CSV file
$outputPath = "OutputPaths_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
$results | Export-Csv -Path $outputPath -NoTypeInformation

# Display summary
Write-Host "`n========== SUMMARY ==========" -ForegroundColor Cyan
Write-Host "Total paths processed: $totalPaths" -ForegroundColor White
Write-Host "Total size: $([math]::Round(($results.SizeOnDiskGB | Measure-Object -Sum).Sum, 2)) GB" -ForegroundColor White
Write-Host "Total files: $(($results.Files | Measure-Object -Sum).Sum)" -ForegroundColor White
Write-Host "Total folders: $(($results.Folders | Measure-Object -Sum).Sum)" -ForegroundColor White
Write-Host "Total processing time: $([math]::Round(($results.ProcessingTimeSeconds | Measure-Object -Sum).Sum, 2)) seconds" -ForegroundColor White
Write-Host "Results exported to: $outputPath" -ForegroundColor Green
Write-Host "=============================" -ForegroundColor Cyan