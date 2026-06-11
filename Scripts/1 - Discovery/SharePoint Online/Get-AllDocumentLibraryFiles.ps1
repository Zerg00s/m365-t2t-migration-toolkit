# ============================================================================
# Get-AllDocumentLibraryFiles.ps1
# Exports all files and folders from ALL document libraries in a SharePoint site
# ============================================================================

$outputFolder = "C:\Temp"
$ReportName   = "RCCCSite-FileReport.csv"
$SiteURL      = "https://contoso.sharepoint.com/sites/RCCCFileShares"
$TenantURL    = "https://contoso.sharepoint.com"
$ClientID     = ""  # Add your Azure AD App Registration Client ID

# Ensure output folder exists
if (!(Test-Path $outputFolder)) {
    New-Item -ItemType Directory -Path $outputFolder -Force | Out-Null
}

# Connect to the site
Connect-PnPOnline -Url $SiteURL -ClientId $ClientID -Interactive

# Use a List for better performance than += with arrays
$results = [System.Collections.Generic.List[PSObject]]::new()

# Get all non-hidden document libraries (BaseTemplate 101 = Document Library)
$libraries = Get-PnPList | Where-Object { $_.BaseTemplate -eq 101 -and $_.Hidden -eq $false }
$libraryCount = $libraries.Count
Write-Host "Found $libraryCount document libraries" -ForegroundColor Green
Write-Host ""

# Track overall progress
$overallStopwatch = [System.Diagnostics.Stopwatch]::StartNew()
$libraryIndex = 0
$totalItemsProcessed = 0

foreach ($library in $libraries) {
    $libraryIndex++
    $libraryTitle = $library.Title
    $libraryPct = [math]::Round(($libraryIndex - 1) / $libraryCount * 100)

    # ETA for libraries
    $libraryEta = ""
    if ($libraryIndex -gt 1) {
        $elapsedSec = $overallStopwatch.Elapsed.TotalSeconds
        $avgPerLibrary = $elapsedSec / ($libraryIndex - 1)
        $remainingLibraries = $libraryCount - ($libraryIndex - 1)
        $etaSeconds = $avgPerLibrary * $remainingLibraries
        $etaSpan = [TimeSpan]::FromSeconds([math]::Round($etaSeconds))
        $libraryEta = " | ETA: $($etaSpan.ToString('hh\:mm\:ss'))"
    }

    Write-Progress -Id 1 -Activity "Processing Document Libraries" `
        -Status "Library $libraryIndex of $libraryCount : $libraryTitle$libraryEta" `
        -PercentComplete $libraryPct

    # Get the root folder to build the full library URL
    $rootFolder = Get-PnPProperty -ClientObject $library -Property RootFolder
    $libraryServerRelativeUrl = $rootFolder.ServerRelativeUrl
    $libraryFullUrl = $TenantURL + $libraryServerRelativeUrl

    try {
        # Fetch items - show indeterminate status while loading
        Write-Progress -Id 2 -ParentId 1 -Activity "Library: $libraryTitle" `
            -Status "Fetching items from SharePoint..." -PercentComplete 0

        $items = Get-PnPListItem -List $libraryTitle -Fields "FileRef", "FileLeafRef", "Modified", "Editor", "FSObjType", "File_x0020_Size" -PageSize 5000

        $itemCount = $items.Count
        if ($itemCount -eq 0) {
            Write-Progress -Id 2 -ParentId 1 -Activity "Library: $libraryTitle" `
                -Status "Empty library - skipping" -PercentComplete 100
            continue
        }

        $itemIndex = 0
        $itemStopwatch = [System.Diagnostics.Stopwatch]::StartNew()

        foreach ($item in $items) {
            $itemIndex++
            $fileRef = $item["FileRef"]
            $fullUrl = $TenantURL + $fileRef

            # Item-level progress with ETA (update every 50 items to avoid UI overhead)
            if ($itemIndex % 50 -eq 0 -or $itemIndex -eq $itemCount) {
                $itemPct = [math]::Round($itemIndex / $itemCount * 100)
                $itemEta = ""
                if ($itemIndex -gt 50) {
                    $itemElapsed = $itemStopwatch.Elapsed.TotalSeconds
                    $avgPerItem = $itemElapsed / $itemIndex
                    $remainingItems = $itemCount - $itemIndex
                    $itemEtaSec = $avgPerItem * $remainingItems
                    $itemEtaSpan = [TimeSpan]::FromSeconds([math]::Round($itemEtaSec))
                    $itemEta = " | ETA: $($itemEtaSpan.ToString('hh\:mm\:ss'))"
                }
                Write-Progress -Id 2 -ParentId 1 -Activity "Library: $libraryTitle" `
                    -Status "Item $itemIndex of $itemCount$itemEta" `
                    -PercentComplete $itemPct
            }

            $editorEmail = ""
            if ($item["Editor"]) {
                $editorEmail = $item["Editor"].Email
            }

            $sizeMB = ""
            if ($item["FSObjType"] -ne 1 -and $item["File_x0020_Size"]) {
                $sizeMB = [math]::Round([long]$item["File_x0020_Size"] / 1MB, 2)
            }

            $result = [PSCustomObject]@{
                LibraryName       = $libraryTitle
                LibraryUrl        = $libraryFullUrl
                ItemType          = if ($item["FSObjType"] -eq 1) { "Folder" } else { "File" }
                FileName          = $item["FileLeafRef"]
                ServerRelativeUrl = $fileRef
                FullUrl           = $fullUrl
                SizeMB            = $sizeMB
                ModifiedDate      = $item["Modified"]
                ModifiedBy        = $editorEmail
            }
            $results.Add($result)
        }

        $itemStopwatch.Stop()
        $totalItemsProcessed += $itemCount
        Write-Host "  $libraryTitle - $itemCount items ($($itemStopwatch.Elapsed.ToString('mm\:ss')))" -ForegroundColor Gray
    }
    catch {
        Write-Host "  Error processing '$libraryTitle': $_" -ForegroundColor Red
    }

    Write-Progress -Id 2 -ParentId 1 -Activity "Library: $libraryTitle" -Completed
}

Write-Progress -Id 1 -Activity "Processing Document Libraries" -Completed
$overallStopwatch.Stop()

# Export to CSV
$outputFile = Join-Path -Path $outputFolder -ChildPath $ReportName
$results | Export-Csv -Path $outputFile -NoTypeInformation -Encoding UTF8

# Final summary
$elapsed = $overallStopwatch.Elapsed.ToString('hh\:mm\:ss')
Write-Host ""
Write-Host "============================================" -ForegroundColor Green
Write-Host "  COMPLETE" -ForegroundColor Green
Write-Host "  Libraries processed : $libraryCount" -ForegroundColor Green
Write-Host "  Total items exported: $($results.Count)" -ForegroundColor Green
Write-Host "  Elapsed time        : $elapsed" -ForegroundColor Green
Write-Host "  Report saved to     : $outputFile" -ForegroundColor Green
Write-Host "============================================" -ForegroundColor Green
