# Ensure ImportExcel module is installed
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Install-Module -Name ImportExcel -Scope CurrentUser -Force
}

# Import the ImportExcel module
Import-Module ImportExcel

# Path to the input CSV file
$csvPath = "C:\Migration\Paths.csv"

# Path to the output Excel file
$outputExcelPath = "C:\Migration\Paths Breakdown.xlsx"

# Read the CSV file
$paths = Import-Csv -Path $csvPath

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

# Create a new Excel file and add a worksheet for each path
$firstSheet = $true
foreach ($path in $paths) {
    $name = $path.Name
    $folderPath = $path.Path

    # Get folder details
    $folderDetails = Get-FolderDetails -folderPath $folderPath

    # Export folder details to a new sheet in the Excel file
    if ($firstSheet) {
        $folderDetails | Export-Excel -Path $outputExcelPath -WorksheetName $name -AutoSize
        $firstSheet = $false
    } else {
        $folderDetails | Export-Excel -Path $outputExcelPath -WorksheetName $name -AutoSize -Append
    }
}

Write-Output "Excel file created at $outputExcelPath"
