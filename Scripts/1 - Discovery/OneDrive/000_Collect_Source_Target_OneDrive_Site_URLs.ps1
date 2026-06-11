# ===========================================================#
#   Update Source and Target UPNS based on Object IDs
# ===========================================================#

# Install the ImportExcel module if not installed
# Install-Module ImportExcel
# "C:\Migration\Scripts\PowerShell Scripts\SharePoint-OneDrive-Teams-Migration Mapping.xlsx"

# Import the ImportExcel module
Import-Module ImportExcel

# Connect-AzureAD -AccountId svc-migration@fabrikam.com
Connect-AzureAD -AccountId svc-migration@contoso.onmicrosoft.com
                            
$SourceUsers = Get-AzureADUser -All $true

Connect-AzureAD -AccountId svc-migration@contoso.com
$TargetUsers = Get-AzureADUser -All $true

$rows = Import-Excel -WorksheetName "Source OneDrive Sites" -Path "C:\Migration\Scripts\PowerShell Scripts\SharePoint-OneDrive-Teams-Migration Mapping.xlsx"

Connect-SPOService -url https://contoso-admin.sharepoint.com

$SourceOneDriveSites = Get-SPOSite -Template "SPSPERS" -Limit ALL -IncludePersonalSite $True

# Collect results and create a lookup for quick access
$SourceResults = @()
$SourceResultsLookup = @{}
foreach ($Site in $SourceOneDriveSites) {
    Write-Output $Site
    $SizeGB = [math]::Round($Site.StorageUsageCurrent / 1024, 2)
    $StorageQuota_inGB = [math]::Round($Site.StorageQuota / 1024, 2)
    $Result = [PSCustomObject]@{
        URL = $Site.URL
        Owner = $Site.Owner
        SizeGB = $SizeGB
        StorageQuota_inGB = $StorageQuota_inGB
    }
    $SourceResults += $Result
    $SourceResultsLookup[$Site.Owner] = $Result
}


Connect-SPOService -url https://fabrikam-admin.sharepoint.com

$TargetOneDriveSites = Get-SPOSite -Template "SPSPERS" -Limit ALL -IncludePersonalSite $True

# Collect results and create a lookup for quick access
$TargetResults = @()
$TargetResultsLookup = @{}
foreach ($Site in $TargetOneDriveSites) {
    Write-Output $Site
    $SizeGB = [math]::Round($Site.StorageUsageCurrent / 1024, 2)
    $StorageQuota_inGB = [math]::Round($Site.StorageQuota / 1024, 2)
    $Result = [PSCustomObject]@{
        URL = $Site.URL
        Owner = $Site.Owner
        SizeGB = $SizeGB
        StorageQuota_inGB = $StorageQuota_inGB
    }
    $TargetResults += $Result
    $TargetResultsLookup[$Site.Owner] = $Result
}


# Update existing rows and handle any new sites that are not already in the Excel file
foreach ($row in $rows) {
    if ($row.'Source UPN' -ne $null -and $SourceResultsLookup.ContainsKey($row.'Source UPN')) {
        Write-host $SourceResultsLookup[$row.'Source UPN'] -ForegroundColor Cyan
        $row.'Size' = $SourceResultsLookup[$row.'Source UPN'].SizeGB
        $row.'Site' = $SourceResultsLookup[$row.'Source UPN'].URL
    }
    if ($row.'Target UPN' -ne $null -and $TargetResultsLookup.ContainsKey($row.'Target UPN')) {
        Write-host $TargetResultsLookup[$row.'Target UPN'] -ForegroundColor Green
        $row.'Target Size' = $TargetResultsLookup[$row.'Target UPN'].SizeGB
        $row.'Target Site' = $TargetResultsLookup[$row.'Target UPN'].URL
    }
}


# Save the updated rows back to the Excel file
# $rows | Export-Excel -Path $ExcelFileName -WorksheetName $ExcelSheetName -AutoSize -ClearSheet

$rows |  Export-Excel -WorksheetName "Source OneDrive Sites" -Path "C:\Migration\Scripts\PowerShell Scripts\SharePoint-OneDrive-Teams-Migration Mapping.xlsx"


Write-Host "Migration data updated successfully."
