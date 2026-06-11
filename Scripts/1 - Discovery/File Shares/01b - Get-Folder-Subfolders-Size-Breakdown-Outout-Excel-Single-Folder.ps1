# Ensure ImportExcel module is installed
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Install-Module -Name ImportExcel -Scope CurrentUser -Force
}

# Import the ImportExcel module
Import-Module ImportExcel

# UNC path to the folder
$folderPath = "\\fileserver.contoso.com\Admin"

# Path to the output Excel file
$outputExcelPath = "C:\Migration\1 - Path Breakdown Admin.xlsx"

# Function to get the folder details
function Get-FolderDetails {
    param (
        [string]$folderPath
    )

    $folderDetails = @()
    Write-Host $folderPath -ForegroundColor Cyan
    try {
        # Get all items at the first level of the path
        $folderInfo = Get-ChildItem -Path $folderPath -Directory
        foreach ($folder in $folderInfo) {
            # Get all items recursively in each folder
            $items = Get-ChildItem -Path $folder.FullName -Recurse -ErrorAction SilentlyContinue

            # Calculate total size
            $totalFileSize = ($items | Where-Object { -not $_.PSIsContainer } | Measure-Object -Property Length -Sum).Sum / 1GB
            $fileSizeGB = [math]::Round($totalFileSize, 2)
            # Count files and folders
            $totalFiles = ($items | Where-Object { -not $_.PSIsContainer }).Count
            $totalFolders = ($items | Where-Object { $_.PSIsContainer }).Count

            $filderDetail = [PSCustomObject]@{
                'Folder'   = $folder.Name
                'Size (GB)' = $fileSizeGB
                'Files'    = $totalFiles
                'Folders'  = $totalFolders
            }
            Write-Host $filderDetail -ForegroundColor Green
            $folderDetails += $filderDetail
           
        }
    } catch {
        Write-Warning "Failed to access $folderPath. Error: $_"
    }

    return $folderDetails
}

# Get folder details for the specified path
$folderDetails = Get-FolderDetails -folderPath $folderPath

# Export folder details to an Excel file
$folderDetails | Export-Excel -Path $outputExcelPath -WorksheetName "Folder Details" -AutoSize

Write-Output "Excel file created at $outputExcelPath"
