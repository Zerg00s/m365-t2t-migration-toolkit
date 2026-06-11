# ShareGate Copy Teams CSV Log Processor - HIGHLY Optimized for Large Files
# Processes all CSV files in the current folder and generates structured XLSX output

param(
    [string]$OutputFileName = "ShareGate_ProcessedLog_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsx"
)

$ErrorActionPreference = "Stop"
$scriptStartTime = Get-Date

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "ShareGate CSV Log Processor v3.0" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Start Time: $scriptStartTime" -ForegroundColor Yellow

# Get all CSV files in current directory (non-recursive), excluding temp folder
$csvFiles = Get-ChildItem -Path "." -Filter "*.csv" -File | Where-Object { $_.DirectoryName -notmatch '\\temp$' }
if ($csvFiles.Count -eq 0) {
    Write-Host "ERROR: No CSV files found in the current directory." -ForegroundColor Red
    Read-Host "Press Enter to exit"
    exit 1
}

Write-Host "`nFound $($csvFiles.Count) CSV file(s) to process:" -ForegroundColor Green
$totalFileSize = 0
$csvFiles | ForEach-Object {
    Write-Host "  - $($_.Name) ($([math]::Round($_.Length / 1MB, 2)) MB)" -ForegroundColor White
    $totalFileSize += $_.Length
}
Write-Host "`nTotal size: $([math]::Round($totalFileSize / 1MB, 2)) MB" -ForegroundColor Yellow

# Initialize hashtables for deduplication (much faster than arrays with Select-Object -Unique)
$siteCollectionsHash = @{}
$sitesHash = @{}
$librariesHash = @{}
$listsHash = @{}

# Report tracking
$reportData = [System.Collections.ArrayList]::new()
$totalRowsProcessed = 0
$totalLibraries = 0
$totalLists = 0
$totalSkippedRows = 0

# Teams/Channels/Tabs report data (collected for separate report)
$teamsData = [System.Collections.ArrayList]::new()
$teamChannelsData = [System.Collections.ArrayList]::new()
$teamTabsData = [System.Collections.ArrayList]::new()
$teamAppsData = [System.Collections.ArrayList]::new()

# Function to extract site collection URL from full site URL (inlined for performance in hot path)
function Get-SiteCollectionUrl {
    param([string]$siteUrl)
    if ([string]::IsNullOrWhiteSpace($siteUrl)) { return "" }
    $siteUrl = $siteUrl.TrimEnd('/', '\')
    if ($siteUrl -match '^(https?://[^/]+/(?:sites|teams)/[^/]+)') { return $matches[1] }
    if ($siteUrl -match '^(https?://[^/]+)/?$') { return $matches[1] }
    return $siteUrl
}

# FAST CSV field extractor - extracts specific field by index using IndexOf (much faster than char-by-char)
function Get-CsvFieldFast {
    param([string]$line, [int]$fieldIndex)

    $pos = 0
    $fieldNum = 0
    $len = $line.Length

    while ($fieldNum -lt $fieldIndex -and $pos -lt $len) {
        $char = $line[$pos]
        if ($char -eq '"') {
            # Skip quoted field
            $pos++
            while ($pos -lt $len) {
                if ($line[$pos] -eq '"') {
                    $pos++
                    if ($pos -ge $len -or $line[$pos] -ne '"') { break }
                }
                $pos++
            }
        } elseif ($char -eq ',') {
            $fieldNum++
        }
        $pos++
    }

    if ($pos -ge $len) { return "" }

    # Extract the field
    $startPos = $pos
    $inQuotes = $false
    if ($pos -lt $len -and $line[$pos] -eq '"') {
        $inQuotes = $true
        $startPos = $pos + 1
        $pos++
    }

    while ($pos -lt $len) {
        $char = $line[$pos]
        if ($inQuotes) {
            if ($char -eq '"') {
                if ($pos + 1 -lt $len -and $line[$pos + 1] -eq '"') {
                    $pos += 2
                    continue
                }
                return $line.Substring($startPos, $pos - $startPos)
            }
        } else {
            if ($char -eq ',') {
                return $line.Substring($startPos, $pos - $startPos)
            }
        }
        $pos++
    }

    return $line.Substring($startPos, $pos - $startPos).TrimEnd('"')
}

# Full CSV line parser (only called for Library/List rows)
function Parse-CsvLine {
    param([string]$line)

    $fields = [System.Collections.ArrayList]::new()
    $pos = 0
    $len = $line.Length
    $sb = [System.Text.StringBuilder]::new()

    while ($pos -le $len) {
        if ($pos -eq $len) {
            [void]$fields.Add($sb.ToString())
            break
        }

        $char = $line[$pos]

        if ($char -eq '"') {
            # Quoted field
            $pos++
            while ($pos -lt $len) {
                $c = $line[$pos]
                if ($c -eq '"') {
                    if ($pos + 1 -lt $len -and $line[$pos + 1] -eq '"') {
                        [void]$sb.Append('"')
                        $pos += 2
                        continue
                    }
                    $pos++
                    break
                }
                [void]$sb.Append($c)
                $pos++
            }
            # Skip to comma or end
            while ($pos -lt $len -and $line[$pos] -ne ',') { $pos++ }
            [void]$fields.Add($sb.ToString())
            [void]$sb.Clear()
            $pos++
        } elseif ($char -eq ',') {
            [void]$fields.Add($sb.ToString())
            [void]$sb.Clear()
            $pos++
        } else {
            [void]$sb.Append($char)
            $pos++
        }
    }

    return $fields
}

# Process each CSV file
$fileNum = 0
foreach ($csvFile in $csvFiles) {
    $fileNum++
    Write-Host "`n[$fileNum/$($csvFiles.Count)] Processing: $($csvFile.Name) ($([math]::Round($csvFile.Length / 1MB, 2)) MB)" -ForegroundColor Cyan
    $fileStartTime = Get-Date
    $fileRowCount = 0
    $fileLibraryCount = 0
    $fileListCount = 0
    $fileSkippedCount = 0
    $fileErrorCount = 0

    try {
        # Estimate total lines from file size (average ~2KB per line for ShareGate logs)
        $estimatedLines = [math]::Max(1, [int]($csvFile.Length / 2000))

        # Use .NET StreamReader with larger buffer for performance
        $reader = [System.IO.StreamReader]::new($csvFile.FullName, [System.Text.Encoding]::UTF8, $true, 65536)

        # Read and parse header line
        $headerLine = $reader.ReadLine()
        if ($null -eq $headerLine) {
            Write-Host "  WARNING: Empty file, skipping..." -ForegroundColor Yellow
            $reader.Close()
            continue
        }

        # Remove BOM if present
        $headerLine = $headerLine.TrimStart([char]0xFEFF)

        # Parse header to get column indices
        $headers = Parse-CsvLine $headerLine
        $headerIndex = @{}
        for ($i = 0; $i -lt $headers.Count; $i++) {
            $headerIndex[$headers[$i]] = $i
        }

        # Cache column indices for hot path (avoid hashtable lookups)
        $typeIdx = if ($headerIndex.ContainsKey('Type')) { $headerIndex['Type'] } else { -1 }
        $srcSiteUrlIdx = if ($headerIndex.ContainsKey('Source site address')) { $headerIndex['Source site address'] } else { -1 }
        $dstSiteUrlIdx = if ($headerIndex.ContainsKey('Destination site address')) { $headerIndex['Destination site address'] } else { -1 }
        $srcSiteNameIdx = if ($headerIndex.ContainsKey('Source site name')) { $headerIndex['Source site name'] } else { -1 }
        $dstSiteNameIdx = if ($headerIndex.ContainsKey('Destination site name')) { $headerIndex['Destination site name'] } else { -1 }
        $srcListTitleIdx = if ($headerIndex.ContainsKey('Source list title')) { $headerIndex['Source list title'] } else { -1 }
        $dstListTitleIdx = if ($headerIndex.ContainsKey('Destination list title')) { $headerIndex['Destination list title'] } else { -1 }
        $srcTeamNameIdx = if ($headerIndex.ContainsKey('Source team name')) { $headerIndex['Source team name'] } else { -1 }
        $srcChannelIdx = if ($headerIndex.ContainsKey('Source team channel name')) { $headerIndex['Source team channel name'] } else { -1 }
        $dstTeamNameIdx = if ($headerIndex.ContainsKey('Destination team name')) { $headerIndex['Destination team name'] } else { -1 }
        $dstChannelIdx = if ($headerIndex.ContainsKey('Destination team channel name')) { $headerIndex['Destination team channel name'] } else { -1 }
        $statusIdx = if ($headerIndex.ContainsKey('Status')) { $headerIndex['Status'] } else { -1 }
        $titleIdx = if ($headerIndex.ContainsKey('Title')) { $headerIndex['Title'] } else { -1 }
        $actionIdx = if ($headerIndex.ContainsKey('Action')) { $headerIndex['Action'] } else { -1 }
        $errorsIdx = if ($headerIndex.ContainsKey('Errors')) { $headerIndex['Errors'] } else { -1 }
        $warningsIdx = if ($headerIndex.ContainsKey('Warnings')) { $headerIndex['Warnings'] } else { -1 }
        $detailsIdx = if ($headerIndex.ContainsKey('Details')) { $headerIndex['Details'] } else { -1 }

        if ($typeIdx -eq -1) {
            Write-Host "  ERROR: 'Type' column not found!" -ForegroundColor Red
            $reader.Close()
            continue
        }

        # Progress tracking
        $lineCount = 0
        $progressInterval = 5000
        $lastProgressTime = Get-Date
        $rowsPerSec = 0

        Write-Host "  [0%] Starting... (Estimated ~$($estimatedLines.ToString('N0')) rows)" -ForegroundColor Gray

        # Read data rows
        while ($null -ne ($line = $reader.ReadLine())) {
            $lineCount++

            # === FAST PRE-FILTER: Check Type column BEFORE full parsing ===
            # This is the key optimization - skip expensive parsing for ~95% of rows
            $type = Get-CsvFieldFast $line $typeIdx

            if ($type -ne 'Library' -and $type -ne 'List' -and $type -ne 'Team' -and $type -ne 'Team channel' -and $type -ne 'Team tab' -and $type -ne 'Team app') {
                $fileSkippedCount++

                # Show progress every N lines (even for skipped rows)
                if ($lineCount % $progressInterval -eq 0) {
                    $elapsed = (Get-Date) - $fileStartTime
                    $rowsPerSec = [math]::Round($lineCount / [math]::Max(1, $elapsed.TotalSeconds))
                    $pctComplete = [math]::Min(100, [math]::Round(($lineCount / $estimatedLines) * 100))
                    $remainingRows = [math]::Max(0, $estimatedLines - $lineCount)
                    $etaSec = if ($rowsPerSec -gt 0) { [math]::Round($remainingRows / $rowsPerSec) } else { 0 }
                    $eta = [TimeSpan]::FromSeconds($etaSec)

                    Write-Host "`r  [$pctComplete%] $($lineCount.ToString('N0')) rows | $($rowsPerSec.ToString('N0')) rows/sec | Found: $fileLibraryCount libs, $fileListCount lists | ETA: $($eta.ToString('mm\:ss'))     " -ForegroundColor Gray -NoNewline
                }
                continue
            }

            # === FULL PARSE: Only for Library/List/Team rows ===
            try {
                if ($type -eq 'Library' -or $type -eq 'List') { $fileRowCount++ }
                $fields = Parse-CsvLine $line

                # Extract field values safely
                $getField = { param($idx) if ($idx -ge 0 -and $idx -lt $fields.Count) { return $fields[$idx] } return "" }

                $sourceSiteUrl = (& $getField $srcSiteUrlIdx).TrimEnd('/', '\')
                $destSiteUrl = (& $getField $dstSiteUrlIdx).TrimEnd('/', '\')
                $sourceSiteName = & $getField $srcSiteNameIdx
                $destSiteName = & $getField $dstSiteNameIdx
                $sourceListTitle = & $getField $srcListTitleIdx
                $destListTitle = & $getField $dstListTitleIdx
                $sourceTeamName = & $getField $srcTeamNameIdx
                $sourceChannelName = & $getField $srcChannelIdx
                $destTeamName = & $getField $dstTeamNameIdx
                $destChannelName = & $getField $dstChannelIdx

                # Calculate site collection URLs
                $sourceSiteCollUrl = Get-SiteCollectionUrl $sourceSiteUrl
                $destSiteCollUrl = Get-SiteCollectionUrl $destSiteUrl

                # Calculate full list/library URLs
                $encodedTitle = [System.Uri]::EscapeDataString($sourceListTitle)
                $destEncodedTitle = [System.Uri]::EscapeDataString($destListTitle)
                if ($type -eq 'Library') {
                    $sourceListFullUrl = if ($sourceSiteUrl -and $sourceListTitle) { "$sourceSiteUrl/$encodedTitle" } else { "" }
                    $destListFullUrl = if ($destSiteUrl -and $destListTitle) { "$destSiteUrl/$destEncodedTitle" } else { "" }
                } else {
                    $sourceListFullUrl = if ($sourceSiteUrl -and $sourceListTitle) { "$sourceSiteUrl/Lists/$encodedTitle" } else { "" }
                    $destListFullUrl = if ($destSiteUrl -and $destListTitle) { "$destSiteUrl/Lists/$destEncodedTitle" } else { "" }
                }

                # --- Site Collections (deduplicated) ---
                if ($sourceSiteCollUrl -or $destSiteCollUrl) {
                    $siteCollKey = "$sourceSiteCollUrl|$destSiteCollUrl"
                    if (-not $siteCollectionsHash.ContainsKey($siteCollKey)) {
                        $siteCollectionsHash[$siteCollKey] = [PSCustomObject]@{
                            'Source Site Collection URL' = $sourceSiteCollUrl
                            'Destination Site Collection URL' = $destSiteCollUrl
                            'Source Team Name' = $sourceTeamName
                            'Destination Team Name' = $destTeamName
                        }
                    }
                }

                # --- Sites (deduplicated) ---
                if ($sourceSiteUrl -or $destSiteUrl) {
                    $siteKey = "$sourceSiteUrl|$destSiteUrl"
                    if (-not $sitesHash.ContainsKey($siteKey)) {
                        $sitesHash[$siteKey] = [PSCustomObject]@{
                            'Source Site URL' = $sourceSiteUrl
                            'Destination Site URL' = $destSiteUrl
                            'Source Site Collection URL' = $sourceSiteCollUrl
                            'Destination Site Collection URL' = $destSiteCollUrl
                            'Source Site Name' = $sourceSiteName
                            'Destination Site Name' = $destSiteName
                            'Source Team Name' = $sourceTeamName
                            'Source Channel Name' = $sourceChannelName
                            'Destination Team Name' = $destTeamName
                            'Destination Channel Name' = $destChannelName
                        }
                    }
                }

                # --- Libraries ---
                if ($type -eq 'Library') {
                    $fileLibraryCount++
                    $libKey = "$sourceSiteUrl|$sourceListTitle|$destSiteUrl|$destListTitle"
                    if (-not $librariesHash.ContainsKey($libKey)) {
                        $librariesHash[$libKey] = [PSCustomObject]@{
                            'Source Library Title' = $sourceListTitle
                            'Destination Library Title' = $destListTitle
                            'Source Library Full URL' = $sourceListFullUrl
                            'Destination Library Full URL' = $destListFullUrl
                            'Source Site URL' = $sourceSiteUrl
                            'Destination Site URL' = $destSiteUrl
                            'Source Site Collection URL' = $sourceSiteCollUrl
                            'Destination Site Collection URL' = $destSiteCollUrl
                            'Source Site Name' = $sourceSiteName
                            'Destination Site Name' = $destSiteName
                            'Source Team Name' = $sourceTeamName
                            'Source Channel Name' = $sourceChannelName
                            'Destination Team Name' = $destTeamName
                            'Destination Channel Name' = $destChannelName
                        }
                    }
                }

                # --- Lists ---
                if ($type -eq 'List') {
                    $fileListCount++
                    $listKey = "$sourceSiteUrl|$sourceListTitle|$destSiteUrl|$destListTitle"
                    if (-not $listsHash.ContainsKey($listKey)) {
                        $listsHash[$listKey] = [PSCustomObject]@{
                            'Source List Title' = $sourceListTitle
                            'Destination List Title' = $destListTitle
                            'Source List Full URL' = $sourceListFullUrl
                            'Destination List Full URL' = $destListFullUrl
                            'Source Site URL' = $sourceSiteUrl
                            'Destination Site URL' = $destSiteUrl
                            'Source Site Collection URL' = $sourceSiteCollUrl
                            'Destination Site Collection URL' = $destSiteCollUrl
                            'Source Site Name' = $sourceSiteName
                            'Destination Site Name' = $destSiteName
                            'Source Team Name' = $sourceTeamName
                            'Source Channel Name' = $sourceChannelName
                            'Destination Team Name' = $destTeamName
                            'Destination Channel Name' = $destChannelName
                        }
                    }
                }

                # --- Teams / Channels / Tabs / Apps ---
                if ($type -eq 'Team' -or $type -eq 'Team channel' -or $type -eq 'Team tab' -or $type -eq 'Team app') {
                    $rowStatus = & $getField $statusIdx
                    $rowTitle = & $getField $titleIdx
                    $rowAction = & $getField $actionIdx
                    $rowErrors = & $getField $errorsIdx
                    $rowWarnings = & $getField $warningsIdx
                    $rowDetails = & $getField $detailsIdx

                    $teamRow = [PSCustomObject]@{
                        'Source File'              = $csvFile.Name
                        'Type'                     = $type
                        'Title'                    = $rowTitle
                        'Status'                   = $rowStatus
                        'Action'                   = $rowAction
                        'Source Team Name'         = $sourceTeamName
                        'Source Channel Name'      = $sourceChannelName
                        'Destination Team Name'    = $destTeamName
                        'Destination Channel Name' = $destChannelName
                        'Errors'                   = $rowErrors
                        'Warnings'                 = $rowWarnings
                        'Details'                  = $rowDetails
                    }

                    switch ($type) {
                        'Team'         { [void]$teamsData.Add($teamRow) }
                        'Team channel' { [void]$teamChannelsData.Add($teamRow) }
                        'Team tab'     { [void]$teamTabsData.Add($teamRow) }
                        'Team app'     { [void]$teamAppsData.Add($teamRow) }
                    }
                }

                # Show progress after processing rows
                if ($lineCount % $progressInterval -eq 0) {
                    $elapsed = (Get-Date) - $fileStartTime
                    $rowsPerSec = [math]::Round($lineCount / [math]::Max(1, $elapsed.TotalSeconds))
                    $pctComplete = [math]::Min(100, [math]::Round(($lineCount / $estimatedLines) * 100))
                    $remainingRows = [math]::Max(0, $estimatedLines - $lineCount)
                    $etaSec = if ($rowsPerSec -gt 0) { [math]::Round($remainingRows / $rowsPerSec) } else { 0 }
                    $eta = [TimeSpan]::FromSeconds($etaSec)

                    Write-Host "`r  [$pctComplete%] $($lineCount.ToString('N0')) rows | $($rowsPerSec.ToString('N0')) rows/sec | Found: $fileLibraryCount libs, $fileListCount lists | ETA: $($eta.ToString('mm\:ss'))     " -ForegroundColor Gray -NoNewline
                }

            } catch {
                $fileErrorCount++
                if ($fileErrorCount -le 3) {
                    Write-Host "`n  WARNING: Error parsing row $lineCount : $_" -ForegroundColor Yellow
                }
            }
        }

        $reader.Close()

        $fileEndTime = Get-Date
        $fileDuration = $fileEndTime - $fileStartTime
        $finalRowsPerSec = [math]::Round($lineCount / [math]::Max(1, $fileDuration.TotalSeconds))

        # Update totals
        $totalRowsProcessed += $fileRowCount
        $totalLibraries += $fileLibraryCount
        $totalLists += $fileListCount
        $totalSkippedRows += $fileSkippedCount

        # Add to report
        [void]$reportData.Add([PSCustomObject]@{
            'File Name' = $csvFile.Name
            'File Size (MB)' = [math]::Round($csvFile.Length / 1MB, 2)
            'Total Rows Read' = $lineCount
            'Rows Skipped (Not Lib/List)' = $fileSkippedCount
            'Library/List Rows' = $fileRowCount
            'Libraries Found' = $fileLibraryCount
            'Lists Found' = $fileListCount
            'Parse Errors' = $fileErrorCount
            'Rows/Second' = $finalRowsPerSec
            'Processing Time' = $fileDuration.ToString("hh\:mm\:ss")
            'Status' = if ($fileErrorCount -eq 0) { "Success" } else { "Completed with warnings" }
        })

        Write-Host "`r  [100%] Completed: $($lineCount.ToString('N0')) rows ($fileLibraryCount libraries, $fileListCount lists) @ $finalRowsPerSec rows/sec in $($fileDuration.ToString('mm\:ss'))     " -ForegroundColor Green

    } catch {
        Write-Host "`n  ERROR processing file: $_" -ForegroundColor Red
        [void]$reportData.Add([PSCustomObject]@{
            'File Name' = $csvFile.Name
            'File Size (MB)' = [math]::Round($csvFile.Length / 1MB, 2)
            'Total Rows Read' = 0
            'Rows Skipped (Not Lib/List)' = 0
            'Library/List Rows' = 0
            'Libraries Found' = 0
            'Lists Found' = 0
            'Parse Errors' = 1
            'Rows/Second' = 0
            'Processing Time' = "N/A"
            'Status' = "FAILED: $_"
        })
    }
}

# Convert hashtables to arrays for export
Write-Host "`n`nPreparing data for export..." -ForegroundColor Cyan

$siteCollections = $siteCollectionsHash.Values | Sort-Object 'Source Site Collection URL'
$sites = $sitesHash.Values | Sort-Object 'Source Site URL'
$libraries = $librariesHash.Values | Sort-Object 'Source Site URL', 'Source Library Title'
$lists = $listsHash.Values | Sort-Object 'Source Site URL', 'Source List Title'

# Create summary report
$scriptEndTime = Get-Date
$totalDuration = $scriptEndTime - $scriptStartTime

$summaryData = @(
    [PSCustomObject]@{ 'Metric' = 'Total CSV Files Processed'; 'Value' = $csvFiles.Count.ToString() }
    [PSCustomObject]@{ 'Metric' = 'Total File Size (MB)'; 'Value' = [math]::Round($totalFileSize / 1MB, 2).ToString() }
    [PSCustomObject]@{ 'Metric' = 'Total Rows Scanned'; 'Value' = ($totalRowsProcessed + $totalSkippedRows).ToString('N0') }
    [PSCustomObject]@{ 'Metric' = 'Rows Skipped (Not Library/List)'; 'Value' = $totalSkippedRows.ToString('N0') }
    [PSCustomObject]@{ 'Metric' = 'Library/List Rows Processed'; 'Value' = $totalRowsProcessed.ToString('N0') }
    [PSCustomObject]@{ 'Metric' = 'Unique Site Collections'; 'Value' = $siteCollections.Count.ToString() }
    [PSCustomObject]@{ 'Metric' = 'Unique Sites'; 'Value' = $sites.Count.ToString() }
    [PSCustomObject]@{ 'Metric' = 'Unique Document Libraries'; 'Value' = $libraries.Count.ToString() }
    [PSCustomObject]@{ 'Metric' = 'Unique Lists'; 'Value' = $lists.Count.ToString() }
    [PSCustomObject]@{ 'Metric' = 'Teams'; 'Value' = $teamsData.Count.ToString() }
    [PSCustomObject]@{ 'Metric' = 'Team Channels'; 'Value' = $teamChannelsData.Count.ToString() }
    [PSCustomObject]@{ 'Metric' = 'Team Tabs'; 'Value' = $teamTabsData.Count.ToString() }
    [PSCustomObject]@{ 'Metric' = 'Team Apps'; 'Value' = $teamAppsData.Count.ToString() }
    [PSCustomObject]@{ 'Metric' = 'Total Processing Time'; 'Value' = $totalDuration.ToString("hh\:mm\:ss") }
    [PSCustomObject]@{ 'Metric' = 'Script Start Time'; 'Value' = $scriptStartTime.ToString("yyyy-MM-dd HH:mm:ss") }
    [PSCustomObject]@{ 'Metric' = 'Script End Time'; 'Value' = $scriptEndTime.ToString("yyyy-MM-dd HH:mm:ss") }
)

# Export to Excel
Write-Host "`nExporting to Excel: $OutputFileName" -ForegroundColor Cyan

# Check if ImportExcel module is available
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Write-Host "Installing ImportExcel module..." -ForegroundColor Yellow
    Install-Module -Name ImportExcel -Force -Scope CurrentUser
}
Import-Module ImportExcel

# Remove existing output file if it exists
if (Test-Path $OutputFileName) {
    Remove-Item $OutputFileName -Force
}

# Export each sheet
Write-Host "  Exporting Summary sheet..." -ForegroundColor Gray
$summaryData | Export-Excel -Path $OutputFileName -WorksheetName "Summary" -AutoSize -BoldTopRow

Write-Host "  Exporting File Report sheet ($($reportData.Count) entries)..." -ForegroundColor Gray
$reportData | Export-Excel -Path $OutputFileName -WorksheetName "File Report" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow

Write-Host "  Exporting Site Collections sheet ($($siteCollections.Count) entries)..." -ForegroundColor Gray
if ($siteCollections.Count -gt 0) {
    $siteCollections | Export-Excel -Path $OutputFileName -WorksheetName "Site Collections" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow
} else {
    @([PSCustomObject]@{'Message' = 'No site collections found'}) | Export-Excel -Path $OutputFileName -WorksheetName "Site Collections" -AutoSize
}

Write-Host "  Exporting Sites sheet ($($sites.Count) entries)..." -ForegroundColor Gray
if ($sites.Count -gt 0) {
    $sites | Export-Excel -Path $OutputFileName -WorksheetName "Sites" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow
} else {
    @([PSCustomObject]@{'Message' = 'No sites found'}) | Export-Excel -Path $OutputFileName -WorksheetName "Sites" -AutoSize
}

Write-Host "  Exporting Document Libraries sheet ($($libraries.Count) entries)..." -ForegroundColor Gray
if ($libraries.Count -gt 0) {
    $libraries | Export-Excel -Path $OutputFileName -WorksheetName "Document Libraries" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow
} else {
    @([PSCustomObject]@{'Message' = 'No document libraries found'}) | Export-Excel -Path $OutputFileName -WorksheetName "Document Libraries" -AutoSize
}

Write-Host "  Exporting Lists sheet ($($lists.Count) entries)..." -ForegroundColor Gray
if ($lists.Count -gt 0) {
    $lists | Export-Excel -Path $OutputFileName -WorksheetName "Lists" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow
} else {
    @([PSCustomObject]@{'Message' = 'No lists found'}) | Export-Excel -Path $OutputFileName -WorksheetName "Lists" -AutoSize
}

# === Teams Channel & Tab Report (separate Excel in subfolder) ===
$teamsReportFolder = Join-Path (Get-Location) "Teams_Channel_Tab_Report"
if (-not (Test-Path $teamsReportFolder)) {
    New-Item -Path $teamsReportFolder -ItemType Directory -Force | Out-Null
    Write-Host "`nCreated folder: Teams_Channel_Tab_Report\" -ForegroundColor Yellow
}
$teamsOutputFile = Join-Path $teamsReportFolder "Teams_Channel_Tab_Report_$(Get-Date -Format 'yyyyMMdd_HHmmss').xlsx"

Write-Host "`nExporting Teams Channel & Tab Report: $teamsOutputFile" -ForegroundColor Cyan

# Teams report summary
$teamsErrorCount = ($teamTabsData | Where-Object { $_.Status -eq 'Error' }).Count
$teamsWarningCount = ($teamTabsData | Where-Object { $_.Status -eq 'Warning' }).Count
$teamsSuccessCount = ($teamTabsData | Where-Object { $_.Status -eq 'Success' }).Count
$channelErrorCount = ($teamChannelsData | Where-Object { $_.Status -eq 'Error' }).Count
$channelWarningCount = ($teamChannelsData | Where-Object { $_.Status -eq 'Warning' }).Count
$channelSuccessCount = ($teamChannelsData | Where-Object { $_.Status -eq 'Success' }).Count

$teamsSummary = @(
    [PSCustomObject]@{ 'Metric' = 'Total Teams'; 'Value' = $teamsData.Count.ToString() }
    [PSCustomObject]@{ 'Metric' = 'Total Team Channels'; 'Value' = $teamChannelsData.Count.ToString() }
    [PSCustomObject]@{ 'Metric' = 'Total Team Tabs'; 'Value' = $teamTabsData.Count.ToString() }
    [PSCustomObject]@{ 'Metric' = 'Total Team Apps'; 'Value' = $teamAppsData.Count.ToString() }
    [PSCustomObject]@{ 'Metric' = '---'; 'Value' = '---' }
    [PSCustomObject]@{ 'Metric' = 'Team Channels - Success'; 'Value' = $channelSuccessCount.ToString() }
    [PSCustomObject]@{ 'Metric' = 'Team Channels - Warning'; 'Value' = $channelWarningCount.ToString() }
    [PSCustomObject]@{ 'Metric' = 'Team Channels - Error'; 'Value' = $channelErrorCount.ToString() }
    [PSCustomObject]@{ 'Metric' = 'Team Tabs - Success'; 'Value' = $teamsSuccessCount.ToString() }
    [PSCustomObject]@{ 'Metric' = 'Team Tabs - Warning'; 'Value' = $teamsWarningCount.ToString() }
    [PSCustomObject]@{ 'Metric' = 'Team Tabs - Error'; 'Value' = $teamsErrorCount.ToString() }
    [PSCustomObject]@{ 'Metric' = '---'; 'Value' = '---' }
    [PSCustomObject]@{ 'Metric' = 'Report Generated'; 'Value' = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss") }
)

if (Test-Path $teamsOutputFile) { Remove-Item $teamsOutputFile -Force }

Write-Host "  Exporting Teams Summary sheet..." -ForegroundColor Gray
$teamsSummary | Export-Excel -Path $teamsOutputFile -WorksheetName "Summary" -AutoSize -BoldTopRow

Write-Host "  Exporting Teams sheet ($($teamsData.Count) entries)..." -ForegroundColor Gray
if ($teamsData.Count -gt 0) {
    $teamsData | Export-Excel -Path $teamsOutputFile -WorksheetName "Teams" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow
} else {
    @([PSCustomObject]@{'Message' = 'No Team rows found'}) | Export-Excel -Path $teamsOutputFile -WorksheetName "Teams" -AutoSize
}

Write-Host "  Exporting Team Channels sheet ($($teamChannelsData.Count) entries)..." -ForegroundColor Gray
if ($teamChannelsData.Count -gt 0) {
    $teamChannelsData | Export-Excel -Path $teamsOutputFile -WorksheetName "Team Channels" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow
} else {
    @([PSCustomObject]@{'Message' = 'No Team Channel rows found'}) | Export-Excel -Path $teamsOutputFile -WorksheetName "Team Channels" -AutoSize
}

Write-Host "  Exporting Team Tabs sheet ($($teamTabsData.Count) entries)..." -ForegroundColor Gray
if ($teamTabsData.Count -gt 0) {
    $teamTabsData | Export-Excel -Path $teamsOutputFile -WorksheetName "Team Tabs" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow
} else {
    @([PSCustomObject]@{'Message' = 'No Team Tab rows found'}) | Export-Excel -Path $teamsOutputFile -WorksheetName "Team Tabs" -AutoSize
}

Write-Host "  Exporting Team Apps sheet ($($teamAppsData.Count) entries)..." -ForegroundColor Gray
if ($teamAppsData.Count -gt 0) {
    $teamAppsData | Export-Excel -Path $teamsOutputFile -WorksheetName "Team Apps" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow
} else {
    @([PSCustomObject]@{'Message' = 'No Team App rows found'}) | Export-Excel -Path $teamsOutputFile -WorksheetName "Team Apps" -AutoSize
}

# Final summary
Write-Host "`n========================================" -ForegroundColor Cyan
Write-Host "Processing Complete!" -ForegroundColor Green
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "`nOutput File: $OutputFileName" -ForegroundColor Yellow
Write-Host "`nSummary:" -ForegroundColor Cyan
Write-Host "  - CSV Files Processed:       $($csvFiles.Count)" -ForegroundColor White
Write-Host "  - Total Rows Scanned:        $(($totalRowsProcessed + $totalSkippedRows).ToString('N0'))" -ForegroundColor White
Write-Host "  - Rows Skipped (filtered):   $($totalSkippedRows.ToString('N0'))" -ForegroundColor DarkGray
Write-Host "  - Library/List Rows:         $($totalRowsProcessed.ToString('N0'))" -ForegroundColor White
Write-Host "  - Unique Site Collections:   $($siteCollections.Count)" -ForegroundColor White
Write-Host "  - Unique Sites:              $($sites.Count)" -ForegroundColor White
Write-Host "  - Unique Document Libraries: $($libraries.Count)" -ForegroundColor White
Write-Host "  - Unique Lists:              $($lists.Count)" -ForegroundColor White
Write-Host "  - Teams:                     $($teamsData.Count)" -ForegroundColor White
Write-Host "  - Team Channels:             $($teamChannelsData.Count)" -ForegroundColor White
Write-Host "  - Team Tabs:                 $($teamTabsData.Count)" -ForegroundColor White
Write-Host "  - Team Apps:                 $($teamAppsData.Count)" -ForegroundColor White
Write-Host "  - Total Processing Time:     $($totalDuration.ToString('hh\:mm\:ss'))" -ForegroundColor White
Write-Host "`nExcel sheets created (main report):" -ForegroundColor Cyan
Write-Host "  1. Summary - Overall metrics and counts" -ForegroundColor White
Write-Host "  2. File Report - Per-file processing details" -ForegroundColor White
Write-Host "  3. Site Collections - Unique site collection mappings" -ForegroundColor White
Write-Host "  4. Sites - Unique site mappings with full details" -ForegroundColor White
Write-Host "  5. Document Libraries - Library mappings with full URLs" -ForegroundColor White
Write-Host "  6. Lists - List mappings with full URLs" -ForegroundColor White
Write-Host "`nTeams Channel & Tab Report (in Teams_Channel_Tab_Report\ folder):" -ForegroundColor Cyan
Write-Host "  1. Summary - Teams data metrics and status breakdown" -ForegroundColor White
Write-Host "  2. Teams - All Team entries with status and details" -ForegroundColor White
Write-Host "  3. Team Channels - All channels with team name, errors, warnings" -ForegroundColor White
Write-Host "  4. Team Tabs - All tabs with type, team, channel, errors" -ForegroundColor White
Write-Host "  5. Team Apps - All app entries" -ForegroundColor White

Write-Host "`nPress any key to exit..." -ForegroundColor Gray
$null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
