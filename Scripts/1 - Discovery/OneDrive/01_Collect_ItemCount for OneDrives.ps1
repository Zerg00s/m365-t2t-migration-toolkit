# ===========================================================#
#   Collect number of documents per OneDrive
# ===========================================================#

# Install the ImportExcel module if not installed
# Install-Module ImportExcel
$ErrorActionPreference = "Stop"

Import-Module ImportExcel

$rows = Import-Excel -WorksheetName "Source OneDrive Sites" -Path  "C:\Migration\Scripts\PowerShell Scripts\SharePoint-OneDrive-Teams-Migration Mapping.xlsx"

# Loop through each row
for ($i = 0; $i -lt $rows.Count; $i++) {
    $row = $rows[$i]

    # Skip rows that don't have a "Migrate" decision
    if ($row.Decision -ne "Migrate") { continue }
    
    Connect-PnPOnline -Url $row.'Site' 
    $list = Get-PnpList -Identity "Documents"
    $row.Items = $list.ItemCount
    Write-Host "$($i+1) / $($rows.Count) | $($row.'Site') | Status: $($row.Status) " -NoNewline
    Write-Host " $($list.ItemCount) Items " -ForegroundColor Green
    
}

# Save the updated rows back to the Excel file
# $rows | Export-Excel -Path $ExcelFileName -WorksheetName $ExcelSheetName -AutoSize -ClearSheet

$rows |  Export-Excel -Path "C:\Migration\Scripts\PowerShell Scripts\Mapping_Post-Cutover_new.xlsx"


Write-Host "Migration data updated successfully."
