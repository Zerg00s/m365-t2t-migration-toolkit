# SimpleMigrationLogger.ps1 - Fast migration logging without Excel parsing

function Write-MigrationLogFast {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory=$true)]
        $Result,
        
        [Parameter(Mandatory=$true)]
        [string]$TaskName,
        
        [Parameter(Mandatory=$true)]
        [string]$TaskType,
        
        [Parameter(Mandatory=$true)]
        [string]$Source,
        
        [Parameter(Mandatory=$true)]
        [string]$Target,
        
        [Parameter(Mandatory=$true)]
        [string]$LogPath,
        
        [Parameter(Mandatory=$false)]
        [string]$SizeGB = "N/A",
        
        [Parameter(Mandatory=$false)]
        [string]$Files = "N/A",
        
        [Parameter(Mandatory=$false)]
        [string]$CentralizedCSVPath = "C:\Migration\Scripts\Migration Logs\MigrationResults.csv"
    )

    try {
        Write-Host "`n========== Migration Log Processing (Fast Mode) ==========" -ForegroundColor Cyan
        Write-Host "Task: $TaskName" -ForegroundColor White
        Write-Host "Processing results directly from migration object..." -ForegroundColor Yellow
        
        # Ensure directories exist
        $CentralizedCSVPathDirectory = Split-Path -Path $CentralizedCSVPath -Parent
        if (-not (Test-Path $CentralizedCSVPathDirectory)) {
            New-Item -ItemType Directory -Path $CentralizedCSVPathDirectory -Force | Out-Null
        }
        if (-not (Test-Path $LogPath)) {
            New-Item -ItemType Directory -Path $LogPath -Force | Out-Null
        }
        
        # Check if Excel file already exists before exporting
        $ExistingExcelFile = Get-ChildItem -Path $LogPath -Filter "*.xlsx" | 
            Sort-Object LastWriteTime -Descending | 
            Select-Object -First 1
        
        if ($ExistingExcelFile) {
            Write-Host "Excel file already exists: $($ExistingExcelFile.Name)" -ForegroundColor Yellow
            Write-Host "Skipping Excel export to avoid overwriting existing data" -ForegroundColor Yellow
        } else {
            # Export the report to Excel (but don't open it)
            Write-Host "Exporting detailed report to Excel..." -ForegroundColor Cyan
            try {
                Export-Report $Result -Path $LogPath -overwrite -DefaultColumn
                Write-Host "Excel report saved successfully" -ForegroundColor Green
            } catch {
                Write-Warning "Failed to export Excel report: $_"
                # Continue anyway - we can still get stats from $Result
            }
        }
        
        # Get the Excel file name for reference (without opening it)
        $ExcelLogFile = Get-ChildItem -Path $LogPath -Filter "*.xlsx" | 
            Sort-Object LastWriteTime -Descending | 
            Select-Object -First 1
        
        $RelativeExcelPath = if ($ExcelLogFile) {
            if ($LogPath -match "Migration Logs\\(.+)$") {
                "$($matches[1])\$($ExcelLogFile.name)".Replace('\', '/')
            } else {
                $ExcelLogFile.name
            }
        } else {
            "No Excel file generated"
        }
        
        # Extract statistics directly from the Result object
        Write-Host "Extracting statistics from migration result..." -ForegroundColor Cyan
        
        # Initialize counters
        $SuccessCount = 0
        $WarningCount = 0
        $ErrorCount = 0
        $TotalErrors = 0
        $FilteredErrors = 0
        
        # Check if this is SharePoint migration (has different properties)
        $IsSharePoint = $Result.PSObject.Properties['SiteObjectsCopied'] -ne $null
        
        if ($IsSharePoint) {
            Write-Host "Detected SharePoint migration" -ForegroundColor Gray
            
            # SharePoint specific stats - using YOUR exact property names
            if ($Result.PSObject.Properties['Successes']) {
                $SuccessCount = [int]$Result.Successes
                Write-Host "  Found Successes property: $SuccessCount" -ForegroundColor Gray
            } elseif ($Result.PSObject.Properties['ItemsCopied']) {
                # Fallback to ItemsCopied if Successes not available
                $SuccessCount = [int]$Result.ItemsCopied
            }
            
            if ($Result.PSObject.Properties['Warnings']) {
                $WarningCount = [int]$Result.Warnings
                Write-Host "  Found Warnings property: $WarningCount" -ForegroundColor Gray
            }
            
            if ($Result.PSObject.Properties['Errors']) {
                $ErrorCount = [int]$Result.Errors
                $TotalErrors = $ErrorCount
                $FilteredErrors = $ErrorCount
                Write-Host "  Found Errors property: $ErrorCount" -ForegroundColor Gray
            }
            
            # Get additional stats if available
            if ($Result.PSObject.Properties['SiteObjectsCopied']) {
                $sitesProcessed = $Result.SiteObjectsCopied
                Write-Host "  Sites processed: $sitesProcessed" -ForegroundColor Gray
            }
            
            if ($Result.PSObject.Properties['ItemsCopied']) {
                $totalItems = $Result.ItemsCopied
                Write-Host "  Total items copied: $totalItems" -ForegroundColor Gray
                # Update Files count if not provided
                if ($Files -eq "N/A") {
                    $Files = $totalItems.ToString()
                }
            }
            
            # Calculate actual processed count (for verification)
            $totalProcessed = $SuccessCount + $WarningCount + $ErrorCount
            Write-Host "  Total processed: $totalProcessed" -ForegroundColor Gray
            
        } else {
            Write-Host "Detected File Share migration" -ForegroundColor Gray
            
            # File Share specific stats - check common property names
            # First check for the same properties as SharePoint (in case they use same format)
            if ($Result.PSObject.Properties['Successes']) {
                $SuccessCount = [int]$Result.Successes
            } elseif ($Result.PSObject.Properties['FilesTransferred']) {
                $SuccessCount = [int]$Result.FilesTransferred
            } elseif ($Result.PSObject.Properties['FilesCopied']) {
                $SuccessCount = [int]$Result.FilesCopied
            } elseif ($Result.PSObject.Properties['ItemsCopied']) {
                $SuccessCount = [int]$Result.ItemsCopied
            }
            
            if ($Result.PSObject.Properties['Warnings']) {
                $WarningCount = [int]$Result.Warnings
            } elseif ($Result.PSObject.Properties['FilesSkipped']) {
                $WarningCount = [int]$Result.FilesSkipped
            } elseif ($Result.PSObject.Properties['ItemsSkipped']) {
                $WarningCount = [int]$Result.ItemsSkipped
            }
            
            if ($Result.PSObject.Properties['Errors']) {
                $ErrorCount = [int]$Result.Errors
                $TotalErrors = $ErrorCount
                $FilteredErrors = $ErrorCount
            } elseif ($Result.PSObject.Properties['FilesFailed']) {
                $ErrorCount = [int]$Result.FilesFailed
                $TotalErrors = $ErrorCount
                $FilteredErrors = $ErrorCount
            } elseif ($Result.PSObject.Properties['ItemsFailed']) {
                $ErrorCount = [int]$Result.ItemsFailed
                $TotalErrors = $ErrorCount
                $FilteredErrors = $ErrorCount
            }
            
            # Get size if available
            if ($Result.PSObject.Properties['TotalBytesTransferred']) {
                $bytesTransferred = $Result.TotalBytesTransferred
                if ($SizeGB -eq "N/A" -and $bytesTransferred -gt 0) {
                    $SizeGB = [math]::Round($bytesTransferred / 1GB, 2).ToString()
                }
            }
        }
        
        # Try to get session ID
        $SessionID = if ($Result.PSObject.Properties['SessionId']) {
            $Result.SessionId
        } elseif ($Result.PSObject.Properties['SessionID']) {
            $Result.SessionID
        } elseif ($Result.PSObject.Properties['Id']) {
            $Result.Id
        } else {
            (New-Guid).ToString()
        }
        
        # Get any error details if available
        $ErrorDetailsString = ""
        if ($Result.PSObject.Properties['LastError']) {
            $ErrorDetailsString = $Result.LastError.ToString()
        }
        
        # Display summary
        Write-Host "`nMigration Statistics:" -ForegroundColor Cyan
        Write-Host "  Success: $SuccessCount" -ForegroundColor Green
        Write-Host "  Warning: $WarningCount" -ForegroundColor Yellow
        Write-Host "  Errors:  $ErrorCount" -ForegroundColor $(if($ErrorCount -eq 0){"Green"}else{"Red"})
        Write-Host "  Size GB: $SizeGB" -ForegroundColor White
        Write-Host "  Files:   $Files" -ForegroundColor White
        
        # Create result object
        $MigrationResult = [PSCustomObject]@{
            SessionID = $SessionID
            TaskType = $TaskType
            TaskName = $TaskName
            Date = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
            Source = $Source
            Target = $Target
            SuccessCount = $SuccessCount
            WarningCount = $WarningCount
            ErrorCount = $ErrorCount
            TotalErrors = $TotalErrors
            FilteredErrors = $FilteredErrors
            ErrorDetails = $ErrorDetailsString
            SizeGB = $SizeGB
            Files = $Files
            ExcelPath = $RelativeExcelPath
        }
        
        # Load existing centralized results or create new array
        Write-Host "`nUpdating centralized CSV..." -ForegroundColor Cyan
        if (Test-Path $CentralizedCSVPath) {
            $CentralizedResults = @(Import-CSV $CentralizedCSVPath)
            Write-Host "Loaded $($CentralizedResults.Count) existing records" -ForegroundColor Gray
        } else {
            $CentralizedResults = @()
            Write-Host "Creating new centralized CSV" -ForegroundColor Gray
        }
        
        # Add new result and save
        $CentralizedResults += $MigrationResult
        $CentralizedResults | Export-CSV -Path $CentralizedCSVPath -NoTypeInformation
        Write-Host "Centralized CSV updated successfully" -ForegroundColor Green
        
        Write-Host "========== Migration Log Processing Complete ==========" -ForegroundColor Green
        Write-Host ""
        
        # Return the result object
        return $MigrationResult
        
    } catch {
        Write-Error "Error in Write-MigrationLogFast: $_"
        
        # Still try to return something
        $errorResult = [PSCustomObject]@{
            SessionID = "Error"
            TaskType = $TaskType
            TaskName = $TaskName
            Date = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
            Source = $Source
            Target = $Target
            SuccessCount = 0
            WarningCount = 0
            ErrorCount = 0
            TotalErrors = 0
            FilteredErrors = 0
            ErrorDetails = "Processing error: $_"
            SizeGB = $SizeGB
            Files = $Files
            ExcelPath = "Error"
        }
        
        return $errorResult
    }
}

# Helper function to display migration summary
function Show-MigrationSummary {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory=$true)]
        $MigrationResult
    )
    
    Write-Host "`n=============== Migration Summary ===============" -ForegroundColor Cyan
    Write-Host "Task: $($MigrationResult.TaskName)" -ForegroundColor White
    Write-Host "Type: $($MigrationResult.TaskType)" -ForegroundColor White
    Write-Host "Success: $($MigrationResult.SuccessCount) | Warnings: $($MigrationResult.WarningCount) | Errors: $($MigrationResult.FilteredErrors)" -ForegroundColor $(if($MigrationResult.FilteredErrors -eq 0){"Green"}else{"Yellow"})
    Write-Host "================================================`n" -ForegroundColor Cyan
}


# Example usage:
<#
# After your migration completes:
$migrationResult = Start-MigrationJob -Source $source -Target $target

# Quick logging without opening Excel:
$logResult = Write-MigrationLogFast `
    -Result $migrationResult `
    -TaskName "SharePoint Migration" `
    -TaskType "SPO" `
    -Source "\\fileserver\share" `
    -Target "https://tenant.sharepoint.com/sites/site" `
    -LogPath "C:\Migration\Scripts\Migration Logs\Project1" `
    -SizeGB "45.2" `
    -Files "12543"

# Show summary
Show-MigrationSummary $logResult

# Debug: See what properties are available in your Result object
Show-ResultProperties $migrationResult
#>