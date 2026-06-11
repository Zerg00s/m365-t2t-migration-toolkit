<#
.SYNOPSIS
    Uploads site-specific migration CSV files to each SharePoint site's SiteAssets library.

.DESCRIPTION
    Reads the manifest from 1-Prepare-MigrationFolders.ps1 and uploads migration-data.csv
    to each site's SiteAssets library.

.NOTES
    Run 1-Prepare-MigrationFolders.ps1 FIRST to generate the CSV files and manifest.
#>

$ErrorActionPreference = "Stop"

# =============================================================================
# CONFIGURATION
# =============================================================================

$OutputBasePath = "C:\Migration\Scripts\Page Banner Script\v2\Output"
$ManifestPath = Join-Path $OutputBasePath "manifest.csv"
$TargetLibrary = "SiteAssets"
$TargetFileName = "migration-data.csv"

# =============================================================================
# MAIN SCRIPT
# =============================================================================

Write-Host "Migration Banner - CSV Upload Script" -ForegroundColor Cyan
Write-Host ""

# Read manifest
$manifest = Import-Csv -Path $ManifestPath -Encoding UTF8
Write-Host "Found $($manifest.Count) sites in manifest" -ForegroundColor Green

# Get credentials
$Credential = Get-Credential
Write-Host ""

# Process each site
foreach ($site in $manifest) {
    Write-Host "Uploading to: $($site.SourceSite)" -ForegroundColor White

    Connect-PnPOnline -Url $site.SourceSite -Credentials $Credential

    # Ensure SiteAssets exists
    $library = Get-PnPList -Identity $TargetLibrary -ErrorAction SilentlyContinue
    if (-not $library) {
        Write-Host "  Creating SiteAssets library..." -ForegroundColor Yellow
        New-PnPList -Title $TargetLibrary -Template DocumentLibrary | Out-Null
    }

    # Upload CSV
    Add-PnPFile -Path $site.CSVPath -Folder $TargetLibrary -NewFileName $TargetFileName | Out-Null
    Write-Host "  Done" -ForegroundColor Green

    Disconnect-PnPOnline
}

Write-Host ""
Write-Host "All CSVs uploaded. Next: Run 3-Add-MigrationBanner.ps1" -ForegroundColor Green
