
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Install-Module -Name ImportExcel -Scope CurrentUser -Force
}

# Source and Target URLs
$FullSourceSiteUrl = "http://intranet/TeamSite/"
$FullTargetSiteUrl = "https://contoso.sharepoint.com/sites/TeamSite/"

$SourceRows = Import-Excel ".\1. A Source - Lists and Libraries - Items Count.xlsx"
$TargetRows = Import-Excel ".\2. B Source - Lists and Libraries - Items Count.xlsx"

Write-Host "Source Rows: $($SourceRows.Count)" -ForegroundColor Green
Write-Host "Target Rows: $($TargetRows.Count)" -ForegroundColor Cyan


$SourceUri = [System.Uri]$FullSourceSiteUrl
$TargetUri = [System.Uri]$FullTargetSiteUrl
# Get relative URLs
$RelativeSourceSiteUrl = $SourceUri.AbsolutePath
$RelativeTargetSiteUrl = $TargetUri.AbsolutePath

# Create a hashtable for faster lookups
$TargetHash = @{}
foreach ($row in $TargetRows) {
    $key = "$($row.'List address')".Replace($RelativeTargetSiteUrl,"")
    $TargetHash[$key] = $row
}

# Create comparison results array
$ComparisonResults = @()

# Process all source items
foreach ($sourceRow in $SourceRows) {
    $key = "$($sourceRow.'List address')".Replace($RelativeSourceSiteUrl,"")
    $targetRow = $TargetHash[$key]
    
    $comparison = [PSCustomObject]@{
        'Title' = $sourceRow.Title
        'Source List Address' = $sourceRow.'List address'
        'Target List Address' = if ($targetRow) { $targetRow.'List address' } else { $null }
        'Relative Path' = $key
        'Full Source List URL' = $FullSourceSiteUrl + $key
        'Full Target List URL' = if ($targetRow) { $FullTargetSiteUrl + $key } else { $null }
        'Source Items' = $sourceRow.'Number of items'
        'Target Items' = if ($targetRow) { $targetRow.'Number of items' } else { $null }
        'Difference' = if ($targetRow) { 
            $sourceRow.'Number of items' - $targetRow.'Number of items' 
        } else { 
            $sourceRow.'Number of items' 
        }
        'Percentage Difference' = if ($targetRow -and $sourceRow.'Number of items' -ne 0) { 
            [math]::Round((($targetRow.'Number of items' - $sourceRow.'Number of items') / $sourceRow.'Number of items' * 100), 2)
        } else { 
            $null 
        }
        'Status' = if ($targetRow) { 'In Both' } else { 'Source Only' }
        'Base type' = $sourceRow.'Base type'
        'Created date' = $sourceRow.'Created date'
        'Last modified date' = $sourceRow.'Last modified date'
        'Description' = $sourceRow.Description
    }
    $ComparisonResults += $comparison
}

# Add target-only items
foreach ($targetRow in $TargetRows) {
    $targetKey = "$($targetRow.'List address')".Replace($RelativeTargetSiteUrl,"")
    if (-not ($SourceRows | Where-Object { "$($_.'List address')".Replace($RelativeSourceSiteUrl,"") -eq $targetKey })) {
        $comparison = [PSCustomObject]@{
            'Title' = $targetRow.Title
            'Source List Address' = $null
            'Target List Address' = $targetRow.'List address'
            'Relative Path' = $targetKey
            'Full Source List URL' = $null
            'Full Target List URL' = $FullTargetSiteUrl + $targetKey
            'Source Items' = $null
            'Target Items' = $targetRow.'Number of items'
            'Difference' = -($targetRow.'Number of items')
            'Percentage Difference' = $null
            'Status' = 'Target Only'
            'Base type' = $targetRow.'Base type'
            'Created date' = $null
            'Last modified date' = $null
            'Description' = $targetRow.Description
        }
        $ComparisonResults += $comparison
    }
}

# Export to Excel
$outputPath = "C:\Migration\Compare Logs\1_List Counts Scans\2. Global Beverage Packaging Sales Support Dashboard\Comparison_Report.xlsx"
$ComparisonResults | Export-Excel -Path $outputPath -AutoSize -TableName "ComparisonResults" -WorksheetName "Comparison" -Show

# Display summary
$totalDifference = ($ComparisonResults | Measure-Object -Property Difference -Sum).Sum
$sourceLists = ($ComparisonResults | Where-Object { $_.'Source Items' -ne $null } | Measure-Object).Count
$targetLists = ($ComparisonResults | Where-Object { $_.'Target Items' -ne $null } | Measure-Object).Count
$bothLists = ($ComparisonResults | Where-Object { $_.'Status' -eq 'In Both' } | Measure-Object).Count

Write-Host "`nSummary:" -ForegroundColor Yellow
Write-Host "Lists in Source: $sourceLists" -ForegroundColor Green
Write-Host "Lists in Target: $targetLists" -ForegroundColor Cyan
Write-Host "Lists in Both: $bothLists" -ForegroundColor White
Write-Host "Total Difference in Items: $totalDifference" -ForegroundColor Magenta