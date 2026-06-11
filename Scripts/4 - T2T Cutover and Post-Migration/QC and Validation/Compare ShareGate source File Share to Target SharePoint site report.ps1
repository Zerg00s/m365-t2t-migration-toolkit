# SharePoint vs File Share Comparison Script
# This script ONLY identifies files and folders that exist in the file share but are MISSING in SharePoint
# Enhanced to exclude Thumbs.db, .DS_Store files, and temporary files that begin with "~$"

#===========================================================================================#
#    PREREQUISITES
# - Report #1: Source: Plan > Source Analysis - Scan file share
# - Report #2: Target: Use the All files.sggp report to scan the target SharePoint site
#===========================================================================================#
$TargetExcelPath = "C:\Migration\1 Solutioning Files\Target.csv"  # SharePoint data
    
$SourceExcelPath = "C:\Migration\1 Solutioning Files\Source.csv"  # File Share data
    
$OutputPath = ".\MissingInSharePoint_Report_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsx"
    
# Base paths for mapping between SharePoint and file share
$BaseFileSharePath = "X:\"
$BaseSharePointLibrary = "https://contoso.sharepoint.com/sites/Rigid-1-SOLUTIONING/Shared Documents/"

# Files to exclude from the comparison
$ExcludeFiles = @("Thumbs.db", ".DS_Store")
$ExcludePrefixes = @("~$")

# Ensure Import-Excel module is available
if (-not (Get-Module -Name ImportExcel -ListAvailable)) {
    Write-Host "ImportExcel module not found. Installing..."
    Install-Module -Name ImportExcel -Scope CurrentUser -Force
}

Import-Module ImportExcel

# Function to normalize paths for comparison
function Get-NormalizedPath {
    param (
        [string]$Path,
        [string]$BasePath,
        [switch]$IsSharePoint
    )
    
    if ([string]::IsNullOrEmpty($Path)) {
        return ""
    }
    
    $normalizedPath = $Path
    
    if ($IsSharePoint) {
        # For SharePoint paths, remove the base SharePoint library path
        if ($normalizedPath -like "$BaseSharePointLibrary*") {
            $normalizedPath = $normalizedPath.Substring($BaseSharePointLibrary.Length)
            # Replace URL encoded characters with their normal counterparts for comparison
            $normalizedPath = $normalizedPath.Replace("%23", "#")
            # Replace forward slashes with backslashes
            $normalizedPath = $normalizedPath.Replace("/", "\")
            # Trim trailing slash if present
            $normalizedPath = $normalizedPath.TrimEnd("\")
            # Convert to lowercase for case-insensitive comparison
            $normalizedPath = $normalizedPath.ToLower()
        }
    } else {
        # For file share paths, remove the base file share path
        if ($normalizedPath -like "$BaseFileSharePath*") {
            $normalizedPath = $normalizedPath.Substring($BaseFileSharePath.Length)
            # Trim trailing slash if present
            $normalizedPath = $normalizedPath.TrimEnd("\")
            # Convert to lowercase for case-insensitive comparison
            $normalizedPath = $normalizedPath.ToLower()
        }
    }
    
    return $normalizedPath
}

# Function to map file share path to expected SharePoint path
function Get-MappedSharePointPath {
    param (
        [string]$FileSharePath
    )
    
    if ([string]::IsNullOrEmpty($FileSharePath)) {
        return ""
    }
    
    # Handle the case where the path might not start with the base file share path
    if ($FileSharePath -like "$BaseFileSharePath*") {
        $relativePath = $FileSharePath.Substring($BaseFileSharePath.Length).Replace("\", "/")
        
        # URL encode special characters for SharePoint URLs
        # First replace # with %23, as this is the most common issue
        $relativePath = $relativePath.Replace("#", "%23")
        
        # Add additional character replacements if needed
        # $relativePath = $relativePath.Replace("%", "%25")
        # $relativePath = $relativePath.Replace("&", "%26")
        # etc.
        
        $result = $BaseSharePointLibrary + $relativePath
        return $result
    } else {
        # Even if it doesn't have the base path, we should still encode special characters
        $encodedPath = $FileSharePath.Replace("#", "%23")
        return $encodedPath
    }
}

# Function to check if a file should be excluded
function Should-ExcludeFile {
    param (
        [string]$FileName
    )
    
    # Check if the file name exactly matches any of the excluded file names
    foreach ($excludedFile in $ExcludeFiles) {
        if ($FileName -eq $excludedFile) {
            return $true
        }
    }
    
    # Check if the file name starts with any of the excluded prefixes
    foreach ($prefix in $ExcludePrefixes) {
        if ($FileName -like "$prefix*") {
            return $true
        }
    }
    
    return $false
}

try {
    # Start tracking execution time
    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    
    Write-Host "[$(Get-Date -Format 'HH:mm:ss')] Starting comparison process..."
    
    # Add progress bar for overall process
    $totalSteps = 6  # Total major steps in the process
    $currentStep = 0

    # Step 1: Reading SharePoint data (target)
    $currentStep++
    Write-Progress -Id 1 -Activity "SharePoint vs File Share Comparison" -Status "Step $currentStep of $totalSteps Reading SharePoint data" -PercentComplete (($currentStep / $totalSteps) * 100)
    Write-Host "[$(Get-Date -Format 'HH:mm:ss')] Reading SharePoint Excel file: $TargetExcelPath"
    $sharePointData = Import-CSV -Path $TargetExcelPath
    Write-Host "[$(Get-Date -Format 'HH:mm:ss')] Found $($sharePointData.Count) items in SharePoint file"

    # Step 2: Reading File Share data (source)
    $currentStep++
    Write-Progress -Id 1 -Activity "SharePoint vs File Share Comparison" -Status "Step $currentStep of $totalSteps Reading File Share data" -PercentComplete (($currentStep / $totalSteps) * 100)
    Write-Host "[$(Get-Date -Format 'HH:mm:ss')] Reading File Share Excel file: $SourceExcelPath"
    $fileShareData = Import-CSV -Path $SourceExcelPath
    Write-Host "[$(Get-Date -Format 'HH:mm:ss')] Found $($fileShareData.Count) items in File Share file"

    # Create collections to store normalized paths - use hashtables for faster lookups
    $currentStep++
    Write-Progress -Id 1 -Activity "SharePoint vs File Share Comparison" -Status "Step $currentStep of $totalSteps Normalizing SharePoint paths" -PercentComplete (($currentStep / $totalSteps) * 100)
    Write-Host "[$(Get-Date -Format 'HH:mm:ss')] Processing and normalizing paths..."
    $normalizedSharePointPaths = @{}
    $normalizedFileSharePaths = @{}
    
    # Process SharePoint data - with progress bar
    $processedCount = 0
    $totalItems = $sharePointData.Count
    foreach ($item in $sharePointData) {
        $processedCount++
        if ($processedCount % 100 -eq 0) {
            $percentComplete = [math]::Min(100, [math]::Floor(($processedCount / $totalItems) * 100))
            Write-Progress -Id 2 -Activity "Processing SharePoint Data" -Status "$percentComplete% Complete" -PercentComplete $percentComplete
        }
        
        if ([string]::IsNullOrEmpty($item.Location)) {
            continue
        }
        
        $normalizedPath = Get-NormalizedPath -Path $item.Location -BasePath $BaseSharePointLibrary -IsSharePoint
        $normalizedSharePointPaths[$normalizedPath] = $item
    }
    Write-Progress -Id 2 -Activity "Processing SharePoint Data" -Completed

    # Step 4: Process File Share data
    $currentStep++
    Write-Progress -Id 1 -Activity "SharePoint vs File Share Comparison" -Status "Step $currentStep of $totalSteps Normalizing File Share paths" -PercentComplete (($currentStep / $totalSteps) * 100)
    
    # Process File Share data - with progress bar
    $processedCount = 0
    $totalItems = $fileShareData.Count
    foreach ($item in $fileShareData) {
        $processedCount++
        if ($processedCount % 100 -eq 0) {
            $percentComplete = [math]::Min(100, [math]::Floor(($processedCount / $totalItems) * 100))
            Write-Progress -Id 2 -Activity "Processing File Share Data" -Status "$percentComplete% Complete" -PercentComplete $percentComplete
        }
        
        if ([string]::IsNullOrEmpty($item.Path)) {
            continue
        }
        
        $fileName = [System.IO.Path]::GetFileName($item.Path)
        
        # Skip excluded files
        if (Should-ExcludeFile -FileName $fileName) {
            continue
        }
        
        $normalizedPath = Get-NormalizedPath -Path $item.Path -BasePath $BaseFileSharePath
        $normalizedFileSharePaths[$normalizedPath] = $item
    }
    Write-Progress -Id 2 -Activity "Processing File Share Data" -Completed

    # Step 5: ONLY identify files/folders in File Share that are missing in SharePoint
    $currentStep++
    Write-Progress -Id 1 -Activity "SharePoint vs File Share Comparison" -Status "Step $currentStep of $totalSteps Finding items missing in SharePoint" -PercentComplete (($currentStep / $totalSteps) * 100)
    Write-Host "[$(Get-Date -Format 'HH:mm:ss')] Identifying ONLY items that exist in File Share but are MISSING in SharePoint..."
    
    # Initialize array with capacity to reduce reallocations
    $estimatedMissingItems = [math]::Max(100, $normalizedFileSharePaths.Count / 10)
    $missingInSharePoint = [System.Collections.ArrayList]::new([int]$estimatedMissingItems)
    
    # Counter for real-time feedback
    $missingItemsCount = 0
    $processedCount = 0
    $totalKeys = $normalizedFileSharePaths.Keys.Count
    
    # Identify items missing in SharePoint - with progress bar
    foreach ($fileShareKey in $normalizedFileSharePaths.Keys) {
        $processedCount++
        if ($processedCount % 100 -eq 0) {
            $percentComplete = [math]::Min(100, [math]::Floor(($processedCount / $totalKeys) * 100))
            Write-Progress -Id 2 -Activity "Checking for Files/Folders Missing in SharePoint" -Status "$percentComplete% Complete ($missingItemsCount found)" -PercentComplete $percentComplete
        }
        
        if (-not $normalizedSharePointPaths.ContainsKey($fileShareKey)) {
            $fileShareItem = $normalizedFileSharePaths[$fileShareKey]
            
            # Skip excluded files (double-check here as well)
            $fileName = [System.IO.Path]::GetFileName($fileShareItem.Path)
            if (Should-ExcludeFile -FileName $fileName) {
                continue
            }
            
            # Map file share path to expected SharePoint path
            $expectedSharePointPath = Get-MappedSharePointPath -FileSharePath $fileShareItem.Path
            
            # Create a custom object with the expected properties
            $customObj = [PSCustomObject]@{
                'Name' = $fileName
                'FileShare_Path' = $fileShareItem.Path
                'Expected_SharePoint_Location' = $expectedSharePointPath
                'Type' = $fileShareItem.Type
                'Size_MB' = $fileShareItem.'Size (MB)'
                'File_Extension' = $fileShareItem.'File extension'
            }
            
            # Add logging to check if # is properly transformed to %23
            if ($fileShareItem.Path -like "*#*") {
                Write-Host "Found path with #: $($fileShareItem.Path)"
                Write-Host "Converted to: $expectedSharePointPath"
            }
            
            [void]$missingInSharePoint.Add($customObj)
            
            $missingItemsCount++
            if ($missingItemsCount % 50 -eq 0) {
                Write-Host "[$(Get-Date -Format 'HH:mm:ss')] Found $missingItemsCount items missing in SharePoint so far..."
            }
        }
    }
    Write-Progress -Id 2 -Activity "Checking for Files/Folders Missing in SharePoint" -Completed

    # Step 6: Generate report
    $currentStep++
    Write-Progress -Id 1 -Activity "SharePoint vs File Share Comparison" -Status "Step $currentStep of $totalSteps Generating report" -PercentComplete (($currentStep / $totalSteps) * 100)

    # Add debugging info to the report
    $debugInfo = [PSCustomObject]@{
        'Script_Version' = "2.1" # Updated version number
        'Execution_Time' = "$($stopwatch.Elapsed.Minutes) minutes and $($stopwatch.Elapsed.Seconds) seconds"
        'SharePoint_Count' = $sharePointData.Count
        'FileShare_Count' = $fileShareData.Count
        'Normalized_SharePoint_Count' = $normalizedSharePointPaths.Count
        'Normalized_FileShare_Count' = $normalizedFileSharePaths.Count
        'Excluded_Files' = $ExcludeFiles -join ", "
        'Excluded_Prefixes' = $ExcludePrefixes -join ", "
        'SharePoint_File' = $TargetExcelPath
        'FileShare_File' = $SourceExcelPath
        'Base_FileShare_Path' = $BaseFileSharePath
        'Base_SharePoint_Library' = $BaseSharePointLibrary
        'Run_Date' = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    }

    # Export results to Excel with multiple worksheets
    Write-Host "[$(Get-Date -Format 'HH:mm:ss')] Exporting results to Excel: $OutputPath"
    $missingInSharePoint | Export-Excel -Path $OutputPath -AutoSize -WorksheetName "Missing In SharePoint" -TableName "MissingInSharePoint"
    $debugInfo | Export-Excel -Path $OutputPath -WorksheetName "Debug Info" -AutoSize -TableName "DebugInfo" -Show
    
    # Complete the overall progress bar
    Write-Progress -Id 1 -Activity "SharePoint vs File Share Comparison" -Completed
    
    # Stop the stopwatch and display execution time
    $stopwatch.Stop()
    $executionTime = $stopwatch.Elapsed
    
    Write-Host "[$(Get-Date -Format 'HH:mm:ss')] Report generated: $OutputPath"
    Write-Host "[$(Get-Date -Format 'HH:mm:ss')] Found $($missingInSharePoint.Count) files/folders in File Share that are MISSING in SharePoint"
    Write-Host "[$(Get-Date -Format 'HH:mm:ss')] Files excluded from report: $($ExcludeFiles -join ', ') and files starting with $($ExcludePrefixes -join ', ')"
    Write-Host "[$(Get-Date -Format 'HH:mm:ss')] Script execution completed in $($executionTime.Minutes) minutes and $($executionTime.Seconds) seconds"
} 
catch {
    # If an error occurs, complete any active progress bars
    Write-Progress -Id 1 -Activity "SharePoint vs File Share Comparison" -Completed
    Write-Progress -Id 2 -Activity "Processing Data" -Completed
    
    Write-Host "[$(Get-Date -Format 'HH:mm:ss')] ERROR: An error occurred during execution:" -ForegroundColor Red
    Write-Host $_ -ForegroundColor Red
    Write-Host $_.ScriptStackTrace -ForegroundColor Red
}