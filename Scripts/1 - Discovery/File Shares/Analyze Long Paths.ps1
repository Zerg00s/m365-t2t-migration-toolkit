# Script to analyze path lengths and identify folders to rename
# Ad hoc script with hardcoded values

# Hardcoded variables - update these to match your environment
$ExcelFilePath = "C:\Migration\Scripts\Analyze Path Lenght\Jobs\Jobs - Report on 2 libraries - All Documents.csv"
$ColumnName = "Location"    
$LengthThreshold = 350
$OutputFolder = "C:\Migration\Scripts\Analyze Path Lenght\Jobs"
$TopFoldersToShow = 20

Set-Location $OutputFolder

Write-Host "Opening Excel file: $ExcelFilePath"
$excelData = Import-Csv -Path $ExcelFilePath
# $excelData = Import-Excel "AE Team - All Documents Report.xlsx"

$paths = $excelData.Location #$excelData | Select-Object -ExpandProperty $ColumnName | Where-Object { $_ -ne $null -and $_ -ne "" }

# Paths longer than threshold
$longPaths = $paths | Where-Object { $_.Length -gt $LengthThreshold } | Sort-Object -Property Length -Descending
$longPathCount = $longPaths.Count
Write-Host "Found $longPathCount paths longer than $LengthThreshold characters."

# Output long paths to CSV with additional columns for longest folder name and its length
$longPathsOutput = $longPaths | ForEach-Object {
    $path = $_
    
    # Find the longest folder name in the path
    $longestFolder = ""
    $longestFolderLength = 0
    
    # Split the path into segments
    $segments = $path -split '/'
    
    foreach ($segment in $segments) {
        if ($segment.Length -gt $longestFolderLength) {
            $longestFolder = $segment
            $longestFolderLength = $segment.Length
        }
    }
    
    [PSCustomObject]@{
        Path = $path
        Length = $path.Length
        LongestFolderOrFileName = $longestFolder
        LongestFolderOrFileLength = $longestFolderLength        
    }
}
$longPathsOutputPath = Join-Path $OutputFolder "LongPaths.csv"
$longPathsOutput | Export-Csv -Path $longPathsOutputPath -NoTypeInformation
Write-Host "Long paths saved to: $longPathsOutputPath"
