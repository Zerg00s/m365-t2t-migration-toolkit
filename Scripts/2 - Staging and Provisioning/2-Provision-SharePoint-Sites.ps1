# Install necessary modules
Install-Module -Name SharePointPnPPowerShellOnline -Scope CurrentUser
Install-Module -Name ImportExcel -Scope CurrentUser

$ErrorActionPreference = "Stop"

# Import data from Excel file
$rows = Import-Excel -Path "C:\Migration\Migration Mapping.xlsx"
$totalRows = $rows.Count

# Connect to SharePoint Online
$adminSiteUrl = "https://contoso-admin.sharepoint.com"
Connect-PnPOnline -Url $adminSiteUrl -UseWebLogin

# Create a HashSet to track processed sites
$processedSites = New-Object System.Collections.Generic.HashSet[string]

# Loop through each row in the Excel file using a for loop
$results = @()
for ($i = 1; $i -lt $totalRows; $i++) {
    $row = $rows[$i]
    $SiteTitle = $row.'Target Site Name'
    $SiteURL = $row.'Target SharePoint  Site'

    # Check if the site has already been processed
    if ($processedSites.Contains($SiteURL)) {
        Write-Output "Skipping duplicate site: $SiteTitle ($SiteURL)"
        continue
    }

    $Alias = $SiteURL.Split('/')[4] # Assuming the alias is the last segment of the URL

    Write-Output "Processing $($i + 1)/${totalRows}: $SiteTitle"

    try {
        # Provision a new Modern Team Site
        New-PnPTenantSite -Title $SiteTitle -Url $SiteURL -Owner "admin@contoso.com" -TimeZone 10 -StorageQuota  1536000 -Template STS#3 -wait

        # Mark the site as processed
        $processedSites.Add($SiteURL) | Out-Null

        # Log success
        $results += [PSCustomObject]@{
            SiteTitle = $SiteTitle
            SiteURL = $SiteURL
            Status = "Success"
            Message = "Site provisioned successfully"
        }
    }
    catch {
        # Log error
        $results += [PSCustomObject]@{
            SiteTitle = $SiteTitle
            SiteURL = $SiteURL
            Status = "Failed"
            Message = $_.Exception.Message
        }
    }
}

# Export the results to an Excel file
$results | Export-Excel -Path "C:\Migration\ProvisioningResults.xlsx" -AutoSize -BoldTopRow

# Disconnect from SharePoint Online
# Disconnect-PnPOnline
