<#
.SYNOPSIS
    Adds the migration banner JavaScript extension to SharePoint sites.

.DESCRIPTION
    Reads the manifest and adds a ScriptLink to each site pointing to the central
    Banner-script.js file.

.NOTES
    Run 2-Upload-MigrationCSVs.ps1 FIRST to ensure CSV files are in place.
    The JS file must be uploaded to the central location manually or via separate process.
#>

$ErrorActionPreference = "Stop"

# =============================================================================
# CONFIGURATION
# =============================================================================

$OutputBasePath = "C:\Migration\Scripts\Page Banner Script\v2\Output"
$ManifestPath = Join-Path $OutputBasePath "manifest.csv"

# Central JavaScript file URL - UPDATE THIS TO YOUR ACTUAL LOCATION
$CentralJsUrl = "https://collaborate.contoso.contoso.com/SiteAssets/Banner-script.js"

# Version number for cache busting (increment this when updating the JS)
$Version = 1

# ScriptLink name (used to identify and manage the link)
$ScriptLinkName = "Migration-Banner-v2"

# =============================================================================
# MAIN SCRIPT
# =============================================================================

Write-Host "Migration Banner - Add Extension Script" -ForegroundColor Cyan
Write-Host ""
Write-Host "JS URL: $CentralJsUrl`?v=$Version" -ForegroundColor Gray
Write-Host ""

# Read manifest
$manifest = Import-Csv -Path $ManifestPath -Encoding UTF8
Write-Host "Found $($manifest.Count) sites in manifest" -ForegroundColor Green

# Get credentials
$Credential = Get-Credential
Write-Host ""

# Build versioned URL
$JsUrlWithVersion = "$CentralJsUrl`?v=$Version"

# Process each site
foreach ($site in $manifest) {
    Write-Host "Adding banner to: $($site.SourceSite)" -ForegroundColor White

    Connect-PnPOnline -Url $site.SourceSite -Credentials $Credential

    # Remove existing link if present (clean slate)
    Remove-PnPJavaScriptLink -Name $ScriptLinkName -Scope Web -Force -ErrorAction SilentlyContinue

    # Add new link
    Add-PnPJavaScriptLink -Name $ScriptLinkName -Url $JsUrlWithVersion -Scope Web | Out-Null
    Write-Host "  Done" -ForegroundColor Green

    Disconnect-PnPOnline
}

Write-Host ""
Write-Host "Banner extension added to all sites." -ForegroundColor Green
Write-Host "Version: $Version" -ForegroundColor Gray
