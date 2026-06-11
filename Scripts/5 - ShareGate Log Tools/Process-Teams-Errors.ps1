# ShareGate Teams Migration Error Processor - Optimized for Large Files
# Extracts Teams-related entries (Tabs, Channels, Teams) and all errors/warnings

param(
    [int]$MaxRowsForExcel = 5000
)

# Create output folder with date stamp
$dateStamp = Get-Date -Format 'yyyyMMdd_HHmmss'
$outputFolder = "TeamsErrors_$dateStamp"
$outputFolderPath = Join-Path -Path (Get-Location) -ChildPath $outputFolder
New-Item -ItemType Directory -Path $outputFolderPath -Force | Out-Null

$OutputFileName = Join-Path -Path $outputFolderPath -ChildPath "ShareGate_TeamsErrors_$dateStamp.xlsx"

$ErrorActionPreference = "Stop"
$scriptStartTime = Get-Date

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "ShareGate Teams Migration Error Processor v1.0" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Start Time: $scriptStartTime" -ForegroundColor Yellow
Write-Host "Output Folder: $outputFolder" -ForegroundColor Yellow
Write-Host "Max rows per Excel sheet: $MaxRowsForExcel" -ForegroundColor Gray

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

# Types to capture (Teams-related)
$teamsTypes = @('Team', 'Team channel', 'Team tab')

# Statuses to capture (errors/warnings)
$errorStatuses = @('Error', 'Failed', 'Warning')

# Initialize hashtables for deduplication (key = unique error signature, value = object with count)
$teamTabsHash = @{}
$teamChannelsHash = @{}
$teamsHash = @{}
$allErrorsHash = @{}
$allWarningsHash = @{}

# Report tracking
$reportData = [System.Collections.ArrayList]::new()
$totalRowsScanned = 0
$totalTeamTabs = 0
$totalTeamChannels = 0
$totalTeams = 0
$totalErrors = 0
$totalWarnings = 0

# Full CSV line parser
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

# FAST CSV field extractor - extracts specific field by index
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

# Process each CSV file
$fileNum = 0
foreach ($csvFile in $csvFiles) {
    $fileNum++
    Write-Host "`n[$fileNum/$($csvFiles.Count)] Processing: $($csvFile.Name) ($([math]::Round($csvFile.Length / 1MB, 2)) MB)" -ForegroundColor Cyan
    $fileStartTime = Get-Date
    $fileRowCount = 0
    $fileTeamTabs = 0
    $fileTeamChannels = 0
    $fileTeams = 0
    $fileErrors = 0
    $fileWarnings = 0
    $fileErrorCount = 0

    try {
        # Estimate total lines from file size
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

        # Cache column indices
        $dateIdx = if ($headerIndex.ContainsKey('Date')) { $headerIndex['Date'] } else { -1 }
        $statusIdx = if ($headerIndex.ContainsKey('Status')) { $headerIndex['Status'] } else { -1 }
        $typeIdx = if ($headerIndex.ContainsKey('Type')) { $headerIndex['Type'] } else { -1 }
        $titleIdx = if ($headerIndex.ContainsKey('Title')) { $headerIndex['Title'] } else { -1 }
        $actionIdx = if ($headerIndex.ContainsKey('Action')) { $headerIndex['Action'] } else { -1 }
        $sessionIdIdx = if ($headerIndex.ContainsKey('Session ID')) { $headerIndex['Session ID'] } else { -1 }
        $srcTeamNameIdx = if ($headerIndex.ContainsKey('Source team name')) { $headerIndex['Source team name'] } else { -1 }
        $srcChannelIdx = if ($headerIndex.ContainsKey('Source team channel name')) { $headerIndex['Source team channel name'] } else { -1 }
        $srcSiteUrlIdx = if ($headerIndex.ContainsKey('Source site address')) { $headerIndex['Source site address'] } else { -1 }
        $srcSiteNameIdx = if ($headerIndex.ContainsKey('Source site name')) { $headerIndex['Source site name'] } else { -1 }
        $dstTeamNameIdx = if ($headerIndex.ContainsKey('Destination team name')) { $headerIndex['Destination team name'] } else { -1 }
        $dstChannelIdx = if ($headerIndex.ContainsKey('Destination team channel name')) { $headerIndex['Destination team channel name'] } else { -1 }
        $dstSiteUrlIdx = if ($headerIndex.ContainsKey('Destination site address')) { $headerIndex['Destination site address'] } else { -1 }
        $dstSiteNameIdx = if ($headerIndex.ContainsKey('Destination site name')) { $headerIndex['Destination site name'] } else { -1 }
        $messagesIdx = if ($headerIndex.ContainsKey('Messages')) { $headerIndex['Messages'] } else { -1 }
        $warningsIdx = if ($headerIndex.ContainsKey('Warnings')) { $headerIndex['Warnings'] } else { -1 }
        $errorsIdx = if ($headerIndex.ContainsKey('Errors')) { $headerIndex['Errors'] } else { -1 }
        $detailsIdx = if ($headerIndex.ContainsKey('Details')) { $headerIndex['Details'] } else { -1 }
        $helpLinksIdx = if ($headerIndex.ContainsKey('Help links')) { $headerIndex['Help links'] } else { -1 }

        if ($typeIdx -eq -1 -or $statusIdx -eq -1) {
            Write-Host "  ERROR: Required columns (Type, Status) not found!" -ForegroundColor Red
            $reader.Close()
            continue
        }

        # Progress tracking
        $lineCount = 0
        $progressInterval = 5000
        $rowsPerSec = 0

        Write-Host "  [0%] Starting... (Estimated ~$($estimatedLines.ToString('N0')) rows)" -ForegroundColor Gray

        # Read data rows
        while ($null -ne ($line = $reader.ReadLine())) {
            $lineCount++
            $fileRowCount++

            # Fast pre-filter: Check Type and Status BEFORE full parsing
            $type = Get-CsvFieldFast $line $typeIdx
            $status = Get-CsvFieldFast $line $statusIdx

            # Check if this row is relevant (Teams type OR error/warning status)
            $isTeamsType = $teamsTypes -contains $type
            $isErrorStatus = $errorStatuses -contains $status

            # Also check if Errors column has content (for rows with Success status but errors logged)
            $hasErrorContent = $false
            if (-not $isTeamsType -and -not $isErrorStatus) {
                $errorsField = Get-CsvFieldFast $line $errorsIdx
                if (-not [string]::IsNullOrWhiteSpace($errorsField)) {
                    $hasErrorContent = $true
                }
            }

            if (-not $isTeamsType -and -not $isErrorStatus -and -not $hasErrorContent) {
                # Show progress
                if ($lineCount % $progressInterval -eq 0) {
                    $elapsed = (Get-Date) - $fileStartTime
                    $rowsPerSec = [math]::Round($lineCount / [math]::Max(1, $elapsed.TotalSeconds))
                    $pctComplete = [math]::Min(100, [math]::Round(($lineCount / $estimatedLines) * 100))
                    Write-Host "`r  [$pctComplete%] $($lineCount.ToString('N0')) rows | $($rowsPerSec.ToString('N0')) rows/sec | Tabs: $fileTeamTabs, Channels: $fileTeamChannels, Teams: $fileTeams, Errors: $fileErrors     " -ForegroundColor Gray -NoNewline
                }
                continue
            }

            # Full parse for relevant rows
            try {
                $fields = Parse-CsvLine $line

                # Extract field values safely
                $getField = { param($idx) if ($idx -ge 0 -and $idx -lt $fields.Count) { return $fields[$idx] } return "" }

                $date = & $getField $dateIdx
                $title = & $getField $titleIdx
                $action = & $getField $actionIdx
                $sessionId = & $getField $sessionIdIdx
                $sourceTeamName = & $getField $srcTeamNameIdx
                $sourceChannelName = & $getField $srcChannelIdx
                $sourceSiteUrl = (& $getField $srcSiteUrlIdx).TrimEnd('/', '\')
                $sourceSiteName = & $getField $srcSiteNameIdx
                $destTeamName = & $getField $dstTeamNameIdx
                $destChannelName = & $getField $dstChannelIdx
                $destSiteUrl = (& $getField $dstSiteUrlIdx).TrimEnd('/', '\')
                $destSiteName = & $getField $dstSiteNameIdx
                $messages = & $getField $messagesIdx
                $warnings = & $getField $warningsIdx
                $errors = & $getField $errorsIdx
                $details = & $getField $detailsIdx
                $helpLinks = & $getField $helpLinksIdx

                # Truncate details for storage
                $detailsTrunc = if ($details.Length -gt 500) { $details.Substring(0, 500) + "..." } else { $details }

                # Create deduplication key (excludes Date and Session ID - things that vary per occurrence)
                $dedupeKey = "$status|$type|$title|$action|$sourceTeamName|$sourceChannelName|$sourceSiteUrl|$destTeamName|$destChannelName|$destSiteUrl|$messages|$warnings|$errors"

                # Helper function to add/update deduplicated entry
                $addOrUpdateEntry = {
                    param($hash, $key, $date, $csvFileName)
                    if ($hash.ContainsKey($key)) {
                        $hash[$key].Occurrences++
                        # Track date range
                        if ($date -lt $hash[$key].FirstSeen) { $hash[$key].FirstSeen = $date }
                        if ($date -gt $hash[$key].LastSeen) { $hash[$key].LastSeen = $date }
                        # Add source file if not already listed
                        if ($hash[$key].SourceFiles -notcontains $csvFileName) {
                            $hash[$key].SourceFiles += $csvFileName
                        }
                    } else {
                        $hash[$key] = [PSCustomObject]@{
                            'Occurrences' = 1
                            'FirstSeen' = $date
                            'LastSeen' = $date
                            'Status' = $status
                            'Type' = $type
                            'Title' = $title
                            'Action' = $action
                            'SourceFiles' = @($csvFileName)
                            'Source Team Name' = $sourceTeamName
                            'Source Channel Name' = $sourceChannelName
                            'Source Site URL' = $sourceSiteUrl
                            'Source Site Name' = $sourceSiteName
                            'Destination Team Name' = $destTeamName
                            'Destination Channel Name' = $destChannelName
                            'Destination Site URL' = $destSiteUrl
                            'Destination Site Name' = $destSiteName
                            'Messages' = $messages
                            'Warnings' = $warnings
                            'Errors' = $errors
                            'Details' = $detailsTrunc
                            'Help Links' = $helpLinks
                        }
                    }
                }

                # Categorize the row (deduplicated)
                if ($type -eq 'Team tab') {
                    $fileTeamTabs++
                    & $addOrUpdateEntry $teamTabsHash $dedupeKey $date $csvFile.Name
                }
                elseif ($type -eq 'Team channel') {
                    $fileTeamChannels++
                    & $addOrUpdateEntry $teamChannelsHash $dedupeKey $date $csvFile.Name
                }
                elseif ($type -eq 'Team') {
                    $fileTeams++
                    & $addOrUpdateEntry $teamsHash $dedupeKey $date $csvFile.Name
                }

                # Also add to error/warning lists based on status (deduplicated)
                if ($status -eq 'Error' -or $status -eq 'Failed' -or $hasErrorContent) {
                    $fileErrors++
                    & $addOrUpdateEntry $allErrorsHash $dedupeKey $date $csvFile.Name
                }
                elseif ($status -eq 'Warning') {
                    $fileWarnings++
                    & $addOrUpdateEntry $allWarningsHash $dedupeKey $date $csvFile.Name
                }

                # Progress update
                if ($lineCount % $progressInterval -eq 0) {
                    $elapsed = (Get-Date) - $fileStartTime
                    $rowsPerSec = [math]::Round($lineCount / [math]::Max(1, $elapsed.TotalSeconds))
                    $pctComplete = [math]::Min(100, [math]::Round(($lineCount / $estimatedLines) * 100))
                    Write-Host "`r  [$pctComplete%] $($lineCount.ToString('N0')) rows | $($rowsPerSec.ToString('N0')) rows/sec | Tabs: $fileTeamTabs, Channels: $fileTeamChannels, Teams: $fileTeams, Errors: $fileErrors     " -ForegroundColor Gray -NoNewline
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
        $totalRowsScanned += $fileRowCount
        $totalTeamTabs += $fileTeamTabs
        $totalTeamChannels += $fileTeamChannels
        $totalTeams += $fileTeams
        $totalErrors += $fileErrors
        $totalWarnings += $fileWarnings

        # Add to report
        [void]$reportData.Add([PSCustomObject]@{
            'File Name' = $csvFile.Name
            'File Size (MB)' = [math]::Round($csvFile.Length / 1MB, 2)
            'Total Rows Scanned' = $lineCount
            'Team Tabs Found' = $fileTeamTabs
            'Team Channels Found' = $fileTeamChannels
            'Teams Found' = $fileTeams
            'Errors Found' = $fileErrors
            'Warnings Found' = $fileWarnings
            'Parse Errors' = $fileErrorCount
            'Rows/Second' = $finalRowsPerSec
            'Processing Time' = $fileDuration.ToString("hh\:mm\:ss")
            'Status' = if ($fileErrorCount -eq 0) { "Success" } else { "Completed with warnings" }
        })

        Write-Host "`r  [100%] Completed: $($lineCount.ToString('N0')) rows | Tabs: $fileTeamTabs, Channels: $fileTeamChannels, Teams: $fileTeams, Errors: $fileErrors @ $finalRowsPerSec rows/sec     " -ForegroundColor Green

    } catch {
        Write-Host "`n  ERROR processing file: $_" -ForegroundColor Red
        [void]$reportData.Add([PSCustomObject]@{
            'File Name' = $csvFile.Name
            'File Size (MB)' = [math]::Round($csvFile.Length / 1MB, 2)
            'Total Rows Scanned' = 0
            'Team Tabs Found' = 0
            'Team Channels Found' = 0
            'Teams Found' = 0
            'Errors Found' = 0
            'Warnings Found' = 0
            'Parse Errors' = 1
            'Rows/Second' = 0
            'Processing Time' = "N/A"
            'Status' = "FAILED: $_"
        })
    }
}

# Prepare data for export
Write-Host "`n`nPreparing data for export..." -ForegroundColor Cyan

# Convert hashtables to arrays and format SourceFiles as comma-separated string
$formatForExport = {
    param($hash)
    $hash.Values | ForEach-Object {
        $_.SourceFiles = ($_.SourceFiles -join ", ")
        $_
    }
}

# Sort collections by occurrences (most frequent first), then by team/channel
$teamTabErrorsSorted = (& $formatForExport $teamTabsHash) | Sort-Object -Property @{Expression='Occurrences';Descending=$true}, 'Source Team Name', 'Source Channel Name', 'Title'
$teamChannelIssuesSorted = (& $formatForExport $teamChannelsHash) | Sort-Object -Property @{Expression='Occurrences';Descending=$true}, 'Source Team Name', 'Title'
$teamIssuesSorted = (& $formatForExport $teamsHash) | Sort-Object -Property @{Expression='Occurrences';Descending=$true}, 'Source Team Name'
$allErrorsSorted = (& $formatForExport $allErrorsHash) | Sort-Object -Property @{Expression='Occurrences';Descending=$true}, 'Type', 'Title'
$allWarningsSorted = (& $formatForExport $allWarningsHash) | Sort-Object -Property @{Expression='Occurrences';Descending=$true}, 'Type', 'Title'

# Create summary report
$scriptEndTime = Get-Date
$totalDuration = $scriptEndTime - $scriptStartTime

$summaryData = @(
    [PSCustomObject]@{ 'Metric' = 'Total CSV Files Processed'; 'Value' = $csvFiles.Count.ToString() }
    [PSCustomObject]@{ 'Metric' = 'Total File Size (MB)'; 'Value' = [math]::Round($totalFileSize / 1MB, 2).ToString() }
    [PSCustomObject]@{ 'Metric' = 'Total Rows Scanned'; 'Value' = $totalRowsScanned.ToString('N0') }
    [PSCustomObject]@{ 'Metric' = ''; 'Value' = '' }
    [PSCustomObject]@{ 'Metric' = '--- Teams Migration Items (Deduplicated) ---'; 'Value' = '' }
    [PSCustomObject]@{ 'Metric' = 'Total Team Tab Occurrences'; 'Value' = $totalTeamTabs.ToString('N0') }
    [PSCustomObject]@{ 'Metric' = 'Unique Team Tab Entries'; 'Value' = $teamTabsHash.Count.ToString() }
    [PSCustomObject]@{ 'Metric' = 'Total Team Channel Occurrences'; 'Value' = $totalTeamChannels.ToString('N0') }
    [PSCustomObject]@{ 'Metric' = 'Unique Team Channel Entries'; 'Value' = $teamChannelsHash.Count.ToString() }
    [PSCustomObject]@{ 'Metric' = 'Total Team Occurrences'; 'Value' = $totalTeams.ToString('N0') }
    [PSCustomObject]@{ 'Metric' = 'Unique Team Entries'; 'Value' = $teamsHash.Count.ToString() }
    [PSCustomObject]@{ 'Metric' = ''; 'Value' = '' }
    [PSCustomObject]@{ 'Metric' = '--- Error Summary (Deduplicated) ---'; 'Value' = '' }
    [PSCustomObject]@{ 'Metric' = 'Total Error Occurrences'; 'Value' = $totalErrors.ToString('N0') }
    [PSCustomObject]@{ 'Metric' = 'Unique Errors'; 'Value' = $allErrorsHash.Count.ToString() }
    [PSCustomObject]@{ 'Metric' = 'Total Warning Occurrences'; 'Value' = $totalWarnings.ToString('N0') }
    [PSCustomObject]@{ 'Metric' = 'Unique Warnings'; 'Value' = $allWarningsHash.Count.ToString() }
    [PSCustomObject]@{ 'Metric' = ''; 'Value' = '' }
    [PSCustomObject]@{ 'Metric' = '--- Timing ---'; 'Value' = '' }
    [PSCustomObject]@{ 'Metric' = 'Total Processing Time'; 'Value' = $totalDuration.ToString("hh\:mm\:ss") }
    [PSCustomObject]@{ 'Metric' = 'Script Start Time'; 'Value' = $scriptStartTime.ToString("yyyy-MM-dd HH:mm:ss") }
    [PSCustomObject]@{ 'Metric' = 'Script End Time'; 'Value' = $scriptEndTime.ToString("yyyy-MM-dd HH:mm:ss") }
)

# Export to Excel/CSV
Write-Host "`nExporting to folder: $outputFolderPath" -ForegroundColor Cyan
Write-Host "Max rows for Excel sheets: $MaxRowsForExcel (larger exports go to CSV)" -ForegroundColor Gray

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

# Track which sheets went to CSV
$csvExports = [System.Collections.ArrayList]::new()

# Helper function to export data - CSV if large, Excel if small
function Export-SheetOrCsv {
    param(
        [Parameter(Mandatory=$true)]$Data,
        [Parameter(Mandatory=$true)][string]$SheetName,
        [Parameter(Mandatory=$true)][string]$ExcelPath,
        [Parameter(Mandatory=$true)][string]$OutputFolder,
        [Parameter(Mandatory=$true)][int]$MaxRows,
        [Parameter(Mandatory=$true)][ref]$CsvList,
        [string[]]$SelectColumns = $null
    )

    $count = @($Data).Count
    $safeSheetName = $SheetName -replace '[\\\/\*\?\[\]:]', '_'

    if ($count -eq 0) {
        Write-Host "  Exporting $SheetName sheet (empty)..." -ForegroundColor Gray
        @([PSCustomObject]@{'Message' = "No $SheetName entries found"}) | Export-Excel -Path $ExcelPath -WorksheetName $safeSheetName -AutoSize
        return
    }

    # Apply column selection if specified
    $exportData = if ($SelectColumns) { $Data | Select-Object $SelectColumns } else { $Data }

    if ($count -gt $MaxRows) {
        # Export as CSV
        $csvFileName = "$safeSheetName.csv"
        $csvPath = Join-Path -Path $OutputFolder -ChildPath $csvFileName
        Write-Host "  Exporting $SheetName to CSV ($count entries - exceeds $MaxRows)..." -ForegroundColor Yellow
        $exportData | Export-Csv -Path $csvPath -NoTypeInformation -Encoding UTF8
        [void]$CsvList.Value.Add([PSCustomObject]@{ Sheet = $SheetName; File = $csvFileName; Count = $count })
        # Add placeholder in Excel
        @([PSCustomObject]@{'Message' = "Data exported to separate CSV file: $csvFileName"; 'Row Count' = $count }) | Export-Excel -Path $ExcelPath -WorksheetName $safeSheetName -AutoSize
    } else {
        # Export to Excel
        Write-Host "  Exporting $SheetName sheet ($count entries)..." -ForegroundColor Gray
        $exportData | Export-Excel -Path $ExcelPath -WorksheetName $safeSheetName -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow
    }
}

# Column order for detailed sheets
$detailColumns = @('Occurrences', 'FirstSeen', 'LastSeen', 'Status', 'Type', 'Title', 'Action', 'SourceFiles', 'Source Team Name', 'Source Channel Name', 'Source Site URL', 'Source Site Name', 'Destination Team Name', 'Destination Channel Name', 'Destination Site URL', 'Destination Site Name', 'Messages', 'Warnings', 'Errors', 'Details', 'Help Links')

# Export each sheet (Summary and File Report always go to Excel)
Write-Host "  Exporting Summary sheet..." -ForegroundColor Gray
$summaryData | Export-Excel -Path $OutputFileName -WorksheetName "Summary" -AutoSize -BoldTopRow

Write-Host "  Exporting File Report sheet ($($reportData.Count) entries)..." -ForegroundColor Gray
$reportData | Export-Excel -Path $OutputFileName -WorksheetName "File Report" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow

# Export data sheets (may go to CSV if large)
Export-SheetOrCsv -Data $teamTabErrorsSorted -SheetName "Team Tabs" -ExcelPath $OutputFileName -OutputFolder $outputFolderPath -MaxRows $MaxRowsForExcel -CsvList ([ref]$csvExports) -SelectColumns $detailColumns

Export-SheetOrCsv -Data $teamChannelIssuesSorted -SheetName "Team Channels" -ExcelPath $OutputFileName -OutputFolder $outputFolderPath -MaxRows $MaxRowsForExcel -CsvList ([ref]$csvExports) -SelectColumns $detailColumns

Export-SheetOrCsv -Data $teamIssuesSorted -SheetName "Teams" -ExcelPath $OutputFileName -OutputFolder $outputFolderPath -MaxRows $MaxRowsForExcel -CsvList ([ref]$csvExports) -SelectColumns $detailColumns

Export-SheetOrCsv -Data $allErrorsSorted -SheetName "All Errors" -ExcelPath $OutputFileName -OutputFolder $outputFolderPath -MaxRows $MaxRowsForExcel -CsvList ([ref]$csvExports) -SelectColumns $detailColumns

Export-SheetOrCsv -Data $allWarningsSorted -SheetName "All Warnings" -ExcelPath $OutputFileName -OutputFolder $outputFolderPath -MaxRows $MaxRowsForExcel -CsvList ([ref]$csvExports) -SelectColumns $detailColumns

# Build hierarchical view: Team > Channel > Tab with aggregated status
Write-Host "  Building hierarchical Teams view..." -ForegroundColor Gray
$hierarchyHash = @{}

# Helper to determine worst status (Error > Warning > Success/other)
$getWorstStatus = {
    param($status1, $status2)
    $statusRank = @{ 'Error' = 3; 'Failed' = 3; 'Warning' = 2; 'Success' = 1; 'Skipped' = 1 }
    $rank1 = if ($statusRank.ContainsKey($status1)) { $statusRank[$status1] } else { 0 }
    $rank2 = if ($statusRank.ContainsKey($status2)) { $statusRank[$status2] } else { 0 }
    if ($rank1 -ge $rank2) { return $status1 } else { return $status2 }
}

# Process all Teams
foreach ($entry in $teamsHash.Values) {
    $teamName = $entry.'Source Team Name'
    if ([string]::IsNullOrWhiteSpace($teamName)) { continue }

    $key = "$teamName|||"  # Team level: no channel, no tab
    if (-not $hierarchyHash.ContainsKey($key)) {
        $hierarchyHash[$key] = [PSCustomObject]@{
            'Team Name' = $teamName
            'Channel Name' = ''
            'Tab Name' = ''
            'Level' = 'Team'
            'Status' = $entry.Status
            'Occurrences' = $entry.Occurrences
            'Destination Team Name' = $entry.'Destination Team Name'
            'Source Site URL' = $entry.'Source Site URL'
            'Destination Site URL' = $entry.'Destination Site URL'
            'Errors' = $entry.Errors
            'Warnings' = $entry.Warnings
        }
    } else {
        $hierarchyHash[$key].Occurrences += $entry.Occurrences
        $hierarchyHash[$key].Status = & $getWorstStatus $hierarchyHash[$key].Status $entry.Status
    }
}

# Process all Channels
foreach ($entry in $teamChannelsHash.Values) {
    $teamName = $entry.'Source Team Name'
    $channelName = $entry.Title
    if ([string]::IsNullOrWhiteSpace($teamName)) { $teamName = "(Unknown Team)" }
    if ([string]::IsNullOrWhiteSpace($channelName)) { $channelName = $entry.'Source Channel Name' }

    $key = "$teamName|$channelName||"  # Channel level: no tab
    if (-not $hierarchyHash.ContainsKey($key)) {
        $hierarchyHash[$key] = [PSCustomObject]@{
            'Team Name' = $teamName
            'Channel Name' = $channelName
            'Tab Name' = ''
            'Level' = 'Channel'
            'Status' = $entry.Status
            'Occurrences' = $entry.Occurrences
            'Destination Team Name' = $entry.'Destination Team Name'
            'Source Site URL' = $entry.'Source Site URL'
            'Destination Site URL' = $entry.'Destination Site URL'
            'Errors' = $entry.Errors
            'Warnings' = $entry.Warnings
        }
    } else {
        $hierarchyHash[$key].Occurrences += $entry.Occurrences
        $hierarchyHash[$key].Status = & $getWorstStatus $hierarchyHash[$key].Status $entry.Status
    }
}

# Process all Tabs
foreach ($entry in $teamTabsHash.Values) {
    $teamName = $entry.'Source Team Name'
    $channelName = $entry.'Source Channel Name'
    $tabName = $entry.Title
    if ([string]::IsNullOrWhiteSpace($teamName)) { $teamName = "(Unknown Team)" }
    if ([string]::IsNullOrWhiteSpace($channelName)) { $channelName = "(Unknown Channel)" }

    $key = "$teamName|$channelName|$tabName|"
    if (-not $hierarchyHash.ContainsKey($key)) {
        $hierarchyHash[$key] = [PSCustomObject]@{
            'Team Name' = $teamName
            'Channel Name' = $channelName
            'Tab Name' = $tabName
            'Level' = 'Tab'
            'Status' = $entry.Status
            'Occurrences' = $entry.Occurrences
            'Destination Team Name' = $entry.'Destination Team Name'
            'Source Site URL' = $entry.'Source Site URL'
            'Destination Site URL' = $entry.'Destination Site URL'
            'Errors' = $entry.Errors
            'Warnings' = $entry.Warnings
        }
    } else {
        $hierarchyHash[$key].Occurrences += $entry.Occurrences
        $hierarchyHash[$key].Status = & $getWorstStatus $hierarchyHash[$key].Status $entry.Status
    }
}

# Convert status to OK/Warning/Error for cleaner display
$hierarchyData = $hierarchyHash.Values | ForEach-Object {
    $displayStatus = switch ($_.Status) {
        'Success' { 'OK' }
        'Skipped' { 'OK' }
        'Warning' { 'Warning' }
        'Error' { 'Error' }
        'Failed' { 'Error' }
        default { $_.Status }
    }
    $_ | Add-Member -NotePropertyName 'Overall Status' -NotePropertyValue $displayStatus -PassThru
} | Sort-Object 'Team Name', 'Channel Name', 'Tab Name' |
    Select-Object 'Team Name', 'Channel Name', 'Tab Name', 'Level', 'Overall Status', 'Occurrences', 'Destination Team Name', 'Source Site URL', 'Destination Site URL', 'Errors', 'Warnings'

Export-SheetOrCsv -Data $hierarchyData -SheetName "Teams Hierarchy" -ExcelPath $OutputFileName -OutputFolder $outputFolderPath -MaxRows $MaxRowsForExcel -CsvList ([ref]$csvExports)

# Final summary
Write-Host "`n========================================" -ForegroundColor Cyan
Write-Host "Processing Complete!" -ForegroundColor Green
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "`nOutput Folder: $outputFolderPath" -ForegroundColor Yellow
Write-Host "Excel File: $(Split-Path $OutputFileName -Leaf)" -ForegroundColor Yellow
if ($csvExports.Count -gt 0) {
    Write-Host "`nLarge datasets exported to CSV (>$MaxRowsForExcel rows):" -ForegroundColor Yellow
    foreach ($csv in $csvExports) {
        Write-Host "  - $($csv.File) ($($csv.Count.ToString('N0')) rows)" -ForegroundColor Yellow
    }
}
Write-Host "`nSummary:" -ForegroundColor Cyan
Write-Host "  - CSV Files Processed:    $($csvFiles.Count)" -ForegroundColor White
Write-Host "  - Total Rows Scanned:     $($totalRowsScanned.ToString('N0'))" -ForegroundColor White
Write-Host "  - Team Tabs:              $($teamTabsHash.Count) unique ($totalTeamTabs total occurrences)" -ForegroundColor White
Write-Host "  - Team Channels:          $($teamChannelsHash.Count) unique ($totalTeamChannels total occurrences)" -ForegroundColor White
Write-Host "  - Teams:                  $($teamsHash.Count) unique ($totalTeams total occurrences)" -ForegroundColor White
Write-Host "  - Errors:                 $($allErrorsHash.Count) unique ($totalErrors total occurrences)" -ForegroundColor $(if ($allErrorsHash.Count -gt 0) { "Red" } else { "White" })
Write-Host "  - Warnings:               $($allWarningsHash.Count) unique ($totalWarnings total occurrences)" -ForegroundColor $(if ($allWarningsHash.Count -gt 0) { "Yellow" } else { "White" })
Write-Host "  - Total Processing Time:  $($totalDuration.ToString('hh\:mm\:ss'))" -ForegroundColor White
Write-Host "`nReports created (sheets >$MaxRowsForExcel rows exported as CSV):" -ForegroundColor Cyan
Write-Host "  1. Summary - Overall metrics and counts" -ForegroundColor White
Write-Host "  2. File Report - Per-file processing details" -ForegroundColor White
Write-Host "  3. Team Tabs - Unique Team Tab entries with occurrence counts" -ForegroundColor White
Write-Host "  4. Team Channels - Unique Team Channel entries" -ForegroundColor White
Write-Host "  5. Teams - Unique Team entries" -ForegroundColor White
Write-Host "  6. All Errors - Unique errors with occurrence counts" -ForegroundColor White
Write-Host "  7. All Warnings - Unique warnings with occurrence counts" -ForegroundColor White
Write-Host "  8. Teams Hierarchy - Teams/Channels/Tabs with OK/Warning/Error status" -ForegroundColor White

Write-Host "`nPress any key to exit..." -ForegroundColor Gray
$null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
