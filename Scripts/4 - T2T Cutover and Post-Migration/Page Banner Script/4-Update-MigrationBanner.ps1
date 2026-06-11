<#
.SYNOPSIS
    Updates the migration banner by re-uploading CSVs and updating the JS link with cache busting.

.DESCRIPTION
    This script:
    1. Re-uploads all CSV files to each site
    2. Removes the old ScriptLink
    3. Adds a new ScriptLink with an incremented version parameter

.NOTES
    Use this script when you've made changes to the master CSV or the JavaScript file.
    INCREMENT THE VERSION NUMBER below before running!
#>

$ErrorActionPreference = "Stop"

# =============================================================================
# CONFIGURATION
# =============================================================================

$OutputBasePath = "C:\Migration\Scripts\Page Banner Script\v2\Output"
$ManifestPath = Join-Path $OutputBasePath "manifest.csv"

# Central JavaScript file URL - UPDATE THIS TO YOUR ACTUAL LOCATION
$CentralJsUrl = "https://collaborate.contoso.contoso.com/SiteAssets/Banner-script.js"

# VERSION NUMBER - INCREMENT THIS EACH TIME YOU UPDATE!
$Version = 2

# ScriptLink name
$ScriptLinkName = "Migration-Banner-v2"

# Target library for CSVs
$TargetLibrary = "SiteAssets"
$TargetFileName = "migration-data.csv"

# =============================================================================
# MAIN SCRIPT
# =============================================================================

Write-Host "Migration Banner - Update Script" -ForegroundColor Cyan
Write-Host ""
Write-Host "JS URL: $CentralJsUrl`?v=$Version" -ForegroundColor Gray
Write-Host ""

# Read manifest
$manifest = Import-Csv -Path $ManifestPath -Encoding UTF8
Write-Host "Found $($manifest.Count) sites to update" -ForegroundColor Green

# Get credentials
$Credential = Get-Credential
Write-Host ""

# Build versioned URL
$JsUrlWithVersion = "$CentralJsUrl`?v=$Version"

# Process each site
foreach ($site in $manifest) {
    Write-Host "Updating: $($site.SourceSite)" -ForegroundColor White

    Connect-PnPOnline -Url $site.SourceSite -Credentials $Credential

    # Re-upload CSV
    Add-PnPFile -Path $site.CSVPath -Folder $TargetLibrary -NewFileName $TargetFileName | Out-Null
    Write-Host "  CSV uploaded" -ForegroundColor Gray

    # Remove old ScriptLink
    Remove-PnPJavaScriptLink -Name $ScriptLinkName -Scope Web -Force -ErrorAction SilentlyContinue

    # Add new ScriptLink with version
    Add-PnPJavaScriptLink -Name $ScriptLinkName -Url $JsUrlWithVersion -Scope Web | Out-Null
    Write-Host "  JS updated to v$Version" -ForegroundColor Gray

    Write-Host "  Done" -ForegroundColor Green

    Disconnect-PnPOnline
}

Write-Host ""
Write-Host "All sites updated to version $Version" -ForegroundColor Green
