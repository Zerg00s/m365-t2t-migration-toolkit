# Install-Module ImportExcel
# Import the ImportExcel module
Import-Module ImportExcel

Set-Location "C:\Migration\Scripts\PowerShell Scripts"

Connect-SPOService -url https://contoso-admin.sharepoint.com

$ExcelFileName = "Migration Mapping.xlsx"
$ExcelSheetName = "Source OneDrive Sites"

# Read the Migration Mapping.xlsx Excel file
# Get all Excel sheets
$ExcelSheets = Get-ExcelSheetInfo -Path $ExcelFileName

# Check if Excel sheet $ExcelSheetName exists and import if it does, else create a new one
$ExcelSheet = $ExcelSheets | Where-Object { $_.Name -eq $ExcelSheetName }
if (-not $ExcelSheet) {
    Write-Host "Excel sheet $ExcelSheetName not found in $ExcelFileName"
    # Create a sheet with the name $ExcelSheetName
    # Columns: Source Mail, Source URL, Decision, "Size, GB"    
    $rows = @()
}else{
    $rows = Import-Excel -Path $ExcelFileName -WorksheetName $ExcelSheetName 
}

# Schema: Source Mail, Source URL, Decision, "Size, GB"    

# Get all Personal Site collections and export to a Text file
$OneDriveSites = Get-SPOSite -Template "SPSPERS" -Limit ALL -IncludePersonalSite $True

# Collect results and create a lookup for quick access
$Results = @()
$ResultsLookup = @{}
foreach ($Site in $OneDriveSites) {
    Write-Output $Site
    $SizeGB = [math]::Round($Site.StorageUsageCurrent / 1024, 2)
    $StorageQuota_inGB = [math]::Round($Site.StorageQuota / 1024, 2)
    $Result = [PSCustomObject]@{
        URL = $Site.URL
        Owner = $Site.Owner
        SizeGB = $SizeGB
        StorageQuota_inGB = $StorageQuota_inGB
    }
    $Results += $Result
    $ResultsLookup[$Site.Owner] = $Result
}

# Update existing rows and handle any new sites that are not already in the Excel file
foreach ($row in $rows) {
    if ($ResultsLookup.ContainsKey($row.'Source Mail')) {
        $row.'Size, GB' = $ResultsLookup[$row.'Source Mail'].SizeGB
        $row.'Target URL' = $ResultsLookup[$row.'Source Mail'].URL
    }
}

# Add new rows for sites not in the Excel file
for ($i = 0; $i -lt $Results.Count; $i++) {
    $result = $Results[$i]
    Write-Output "$($i+1) / $($Results.Count) | $($result.Owner)"
    if (-not ($rows | Where-Object { $_.'Source Mail' -eq $result.Owner })) {
        $rows += New-Object PSObject -Property @{ 
            'Source Mail' = $result.Owner
            'Decision' = ""
            'Size, GB' = $result.SizeGB
            'Target URL' = $result.URL
        }
    }
}

# Save the updated and new rows back to the Excel file
$rows | Export-Excel -Path $ExcelFileName -WorksheetName $ExcelSheetName -AutoSize -ClearSheet
