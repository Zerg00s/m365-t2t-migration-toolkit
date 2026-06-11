# =================================================#
# This script renames SharePoint Online site titles by adding a prefix to 
# their display names.
# It reads site URLs from the "SharePoint Site URLs.txt" file, checks if 
# they already have the prefix,
# and renames their titles if they do not. The script connects to SharePoint Online 
# using the Microsoft.Online.SharePoint.PowerShell module.
# Ensure the Microsoft.Online.SharePoint.PowerShell module is installed
# and the user has the necessary permissions to rename site titles.
# By Denis Molodtsov
# =================================================#

# Requires PowerShell Version 5.1

# ============================================================
# Variables
# ============================================================
$Prefix = "HI-"
$AdminAccountUPN = "admin@contoso.com"
$SharePointAdminUrl = "https://contoso-admin.sharepoint.com"
$SiteUrlsFilePath = "SharePoint Site URLs.txt"
# ============================================================

# Check if SharePoint Online Management Shell module is installed, install if not
if (-not (Get-Module -ListAvailable -Name Microsoft.Online.SharePoint.PowerShell)) {
    Install-Module -Name Microsoft.Online.SharePoint.PowerShell -Force -Scope CurrentUser -AllowClobber
    Write-Host "Microsoft.Online.SharePoint.PowerShell module installed successfully." -ForegroundColor Green
}

# Read all rows from SharePoint Site URLs.txt
$SiteUrls = Get-Content -Path $SiteUrlsFilePath 
# Skip empty lines and clean up URLs
$SiteUrls = $SiteUrls | Where-Object { $_ -and $_.Trim() } | ForEach-Object { $_.Trim() }

Write-Host "Found $($SiteUrls.Count) SharePoint sites to process."

# Import the SharePoint Online Management Shell module
Import-Module Microsoft.Online.SharePoint.PowerShell -DisableNameChecking

Connect-SPOService -Url $SharePointAdminUrl

for($i = 0; $i -lt $SiteUrls.Count; $i++) {
    $SiteUrl = $SiteUrls[$i]
    Write-Host "$($i+1) / $($SiteUrls.Count) Processing site: $SiteUrl"

    try {
        # Get the site information
        $Site = Get-SPOSite -Identity $SiteUrl -ErrorAction SilentlyContinue

        if ($null -ne $Site) {
            $CurrentTitle = $Site.Title
            
            # Skip sites that already have the prefix in their title
            if ($CurrentTitle -like "$Prefix*") {
                Write-Host "Site '$SiteUrl' title '$CurrentTitle' already starts with the prefix '$Prefix'. Skipping."
                continue
            }

            # Create new title with prefix
            $NewTitle = "$Prefix$CurrentTitle"
            
            Write-Host "Attempting to rename site title from '$CurrentTitle' to '$NewTitle'"
            
            # Rename the site title
            Set-SPOSite -Identity $SiteUrl -Title $NewTitle
            
            Write-Host "Successfully renamed site '$SiteUrl' title from '$CurrentTitle' to '$NewTitle'" -ForegroundColor Green
        } else {
            Write-Host "Site '$SiteUrl' not found or access denied." -ForegroundColor Yellow
        }
    }
    catch {
        Write-Host "Failed to process site '$SiteUrl': $($_.Exception.Message)" -ForegroundColor Red
        
        # Check for common error scenarios
        if ($_.Exception.Message -match "access") {
            Write-Host "Insufficient permissions to modify this site." -ForegroundColor Yellow
        }
        elseif ($_.Exception.Message -match "locked") {
            Write-Host "Site may be locked or in use. Try again later." -ForegroundColor Yellow
        }
    }
    
}

# Disconnect from SharePoint Online
Disconnect-SPOService

Write-Host "Script completed." -ForegroundColor Cyan