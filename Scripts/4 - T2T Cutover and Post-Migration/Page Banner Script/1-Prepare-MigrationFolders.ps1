<#
.SYNOPSIS
    Prepares site-specific migration CSV files from the master mapping file.

.DESCRIPTION
    This script reads the master ListsMigrationMapping.csv file and splits it into
    site-specific CSV files, one per unique SourceSite. Each site gets its own folder
    in the Output directory.

.NOTES
    Run this script FIRST before any other scripts.
    Output folder structure:
        /Output/
            /sites_Agile/
                migration-data.csv
            /sites_baqa/
                migration-data.csv
            ...
        manifest.csv (list of all sites for other scripts to use)
#>

# =============================================================================
# CONFIGURATION - Update these paths as needed
# =============================================================================

$MasterCSVPath = "C:\Migration\Scripts\Page Banner Script\ListsMigrationMapping.csv"
$OutputBasePath = "C:\Migration\Scripts\Page Banner Script\v2\Output"

# =============================================================================
# FUNCTIONS
# =============================================================================

function Sanitize-FolderName {
    param([string]$Url)

    # Extract the path part after the domain
    $uri = [System.Uri]$Url
    $path = $uri.AbsolutePath

    # Replace slashes and other invalid characters with underscores
    $sanitized = $path -replace '[\\/:*?"<>|]', '_'
    $sanitized = $sanitized.Trim('_')

    # Remove leading underscore if present
    if ($sanitized.StartsWith('_')) {
        $sanitized = $sanitized.Substring(1)
    }

    return $sanitized
}

function Get-SiteDisplayName {
    param([string]$Url)

    # Extract the last segment of the URL as a friendly name
    $uri = [System.Uri]$Url
    $segments = $uri.AbsolutePath.Split('/') | Where-Object { $_ -ne '' }

    if ($segments.Count -gt 0) {
        return $segments | Select-Object -Last 1
    }
    return "Unknown"
}

# =============================================================================
# MAIN SCRIPT
# =============================================================================

Write-Host "=" * 70 -ForegroundColor Cyan
Write-Host "Migration Banner - CSV Preparation Script" -ForegroundColor Cyan
Write-Host "=" * 70 -ForegroundColor Cyan
Write-Host ""

# Check if master CSV exists
if (-not (Test-Path $MasterCSVPath)) {
    Write-Host "ERROR: Master CSV file not found at:" -ForegroundColor Red
    Write-Host "  $MasterCSVPath" -ForegroundColor Yellow
    exit 1
}

# Create or clean output directory
if (Test-Path $OutputBasePath) {
    Write-Host "Cleaning existing output folder..." -ForegroundColor Yellow
    Remove-Item -Path "$OutputBasePath\*" -Recurse -Force
} else {
    New-Item -ItemType Directory -Path $OutputBasePath -Force | Out-Null
}

# Read master CSV
Write-Host "Reading master CSV file..." -ForegroundColor Green
$masterData = Import-Csv -Path $MasterCSVPath -Encoding UTF8

Write-Host "  Found $($masterData.Count) total mapping rows" -ForegroundColor Gray

# Group by SourceSite
$groupedData = $masterData | Group-Object -Property SourceSite

Write-Host "  Found $($groupedData.Count) unique source sites" -ForegroundColor Gray
Write-Host ""

# Create manifest for tracking
$manifest = @()

# Process each site
foreach ($siteGroup in $groupedData) {
    $sourceSite = $siteGroup.Name
    $rows = $siteGroup.Group

    # Create folder name
    $folderName = Sanitize-FolderName -Url $sourceSite
    $siteFolderPath = Join-Path $OutputBasePath $folderName

    # Create site folder
    New-Item -ItemType Directory -Path $siteFolderPath -Force | Out-Null

    # Export site-specific CSV
    $csvPath = Join-Path $siteFolderPath "migration-data.csv"
    $rows | Export-Csv -Path $csvPath -NoTypeInformation -Encoding UTF8

    # Add to manifest
    $manifest += [PSCustomObject]@{
        SourceSite = $sourceSite
        FolderName = $folderName
        FolderPath = $siteFolderPath
        CSVPath = $csvPath
        ListCount = $rows.Count
        DisplayName = Get-SiteDisplayName -Url $sourceSite
    }

    Write-Host "  Created: $folderName ($($rows.Count) lists)" -ForegroundColor White
}

# Export manifest
$manifestPath = Join-Path $OutputBasePath "manifest.csv"
$manifest | Export-Csv -Path $manifestPath -NoTypeInformation -Encoding UTF8

Write-Host ""
Write-Host "=" * 70 -ForegroundColor Green
Write-Host "PREPARATION COMPLETE" -ForegroundColor Green
Write-Host "=" * 70 -ForegroundColor Green
Write-Host ""
Write-Host "Summary:" -ForegroundColor Cyan
Write-Host "  Total sites prepared: $($manifest.Count)" -ForegroundColor White
Write-Host "  Total list mappings:  $($masterData.Count)" -ForegroundColor White
Write-Host "  Output folder:        $OutputBasePath" -ForegroundColor White
Write-Host "  Manifest file:        $manifestPath" -ForegroundColor White
Write-Host ""
Write-Host "Next step: Run '2-Upload-MigrationCSVs.ps1' to upload CSV files to SharePoint" -ForegroundColor Yellow
Write-Host ""
