<#
.SYNOPSIS
    Removes the migration banner extension from all sites (rollback).

.DESCRIPTION
    Removes the ScriptLink from each site. Optionally also removes the CSV files.

.NOTES
    Use this script to disable/rollback the banner from all sites.
#>

$ErrorActionPreference = "Stop"

# =============================================================================
# CONFIGURATION
# =============================================================================

$OutputBasePath = "C:\Migration\Scripts\Page Banner Script\v2\Output"
$ManifestPath = Join-Path $OutputBasePath "manifest.csv"

# ScriptLink name
$ScriptLinkName = "Migration-Banner-v2"

# Set to $true to also delete the CSV files from SiteAssets
$AlsoDeleteCSVFiles = $false

# Target library and filename (only used if AlsoDeleteCSVFiles is $true)
$TargetLibrary = "SiteAssets"
$TargetFileName = "migration-data.csv"

# =============================================================================
# MAIN SCRIPT
# =============================================================================

Write-Host "Migration Banner - Remove/Rollback Script" -ForegroundColor Cyan
Write-Host ""

if ($AlsoDeleteCSVFiles) {
    Write-Host "WARNING: This will also DELETE CSV files from each site!" -ForegroundColor Yellow
    $confirm = Read-Host "Type 'YES' to confirm"
    if ($confirm -ne 'YES') {
        Write-Host "Aborted." -ForegroundColor Red
        exit
    }
}

# Read manifest
$manifest = Import-Csv -Path $ManifestPath -Encoding UTF8
Write-Host "Found $($manifest.Count) sites in manifest" -ForegroundColor Green

# Get credentials
$Credential = Get-Credential
Write-Host ""

# Process each site
foreach ($site in $manifest) {
    Write-Host "Removing from: $($site.SourceSite)" -ForegroundColor White

    Connect-PnPOnline -Url $site.SourceSite -Credentials $Credential

    # Remove ScriptLink
    Remove-PnPJavaScriptLink -Name $ScriptLinkName -Scope Web -Force -ErrorAction SilentlyContinue
    Write-Host "  ScriptLink removed" -ForegroundColor Gray

    # Optionally remove CSV
    if ($AlsoDeleteCSVFiles) {
        $filePath = "$TargetLibrary/$TargetFileName"
        Remove-PnPFile -ServerRelativeUrl "/$($site.FolderName)/$filePath" -Force -ErrorAction SilentlyContinue
        Write-Host "  CSV deleted" -ForegroundColor Gray
    }

    Write-Host "  Done" -ForegroundColor Green

    Disconnect-PnPOnline
}

Write-Host ""
Write-Host "Banner removed from all sites." -ForegroundColor Green
