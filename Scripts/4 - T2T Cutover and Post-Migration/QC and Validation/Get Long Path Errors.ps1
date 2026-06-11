# ============================================================
#  Get Long Path Errors - SPMT Log Analyzer
#  Finds "Scan File Failure:Target path is too long" failures
#  across all FailureSummaryReport.csv files in a log folder.
# ============================================================

$ScriptDir    = $PSScriptRoot
$lastPathFile = Join-Path $ScriptDir "LastLogsPath.txt"

function Get-LastPath {
    if (Test-Path $lastPathFile) {
        $val = (Get-Content $lastPathFile -Raw -ErrorAction SilentlyContinue).Trim()
        if ($val) { return $val }
    }
    return $null
}

function Save-LastPath([string]$Path) {
    Set-Content -Path $lastPathFile -Value $Path -Encoding UTF8
}

# ── Header ─────────────────────────────────────────────────
Write-Host ""
Write-Host "================================================" -ForegroundColor Cyan
Write-Host "  Get Long Path Errors  -  SPMT Log Analyzer   " -ForegroundColor Cyan
Write-Host "================================================" -ForegroundColor Cyan
Write-Host ""

# ── Prompt: Logs folder ────────────────────────────────────
$lastPath = Get-LastPath
if ($lastPath) {
    Write-Host "Last used path: " -NoNewline -ForegroundColor Gray
    Write-Host $lastPath -ForegroundColor Yellow
    $logsPath = Read-Host "Enter full path to logs folder (Enter = use above)"
    if ([string]::IsNullOrWhiteSpace($logsPath)) { $logsPath = $lastPath }
} else {
    $logsPath = Read-Host "Enter full path to logs folder"
}

$logsPath = $logsPath.Trim('"').Trim("'").TrimEnd('\').TrimEnd('/')

if (-not (Test-Path $logsPath -PathType Container)) {
    Write-Host "ERROR: Path not found: $logsPath" -ForegroundColor Red
    Write-Host "Press any key to exit..."
    $null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
    exit 1
}

Save-LastPath $logsPath

# ── Prompt: Number of days ─────────────────────────────────
$days = 0
do {
    $daysInput = Read-Host "How many last days to process? (1-365)"
    $parsed = 0
    $ok = [int]::TryParse($daysInput.Trim(), [ref]$parsed) -and $parsed -ge 1 -and $parsed -le 365
    if ($ok) { $days = $parsed }
    else     { Write-Host "Please enter a whole number between 1 and 365." -ForegroundColor Red }
} while (-not $ok)

$cutoffDate = (Get-Date).Date.AddDays(-$days + 1)   # inclusive: today minus (N-1) full days

Write-Host ""
Write-Host "Cutoff : $($cutoffDate.ToString('yyyy-MM-dd')) (last $days day(s))" -ForegroundColor Green
Write-Host "Folder : $logsPath" -ForegroundColor Green
Write-Host ""

# ── Find all FailureSummaryReport.csv ──────────────────────
$failureReports = @(Get-ChildItem -Path $logsPath -Filter "FailureSummaryReport.csv" -Recurse -ErrorAction SilentlyContinue)

if ($failureReports.Count -eq 0) {
    Write-Host "No FailureSummaryReport.csv files found under: $logsPath" -ForegroundColor Yellow
    Write-Host "Press any key to exit..."
    $null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
    exit 0
}

Write-Host "Found $($failureReports.Count) FailureSummaryReport.csv file(s). Scanning..." -ForegroundColor Cyan

# ── Process each report ────────────────────────────────────
# Dedup key = Source path of the failed item
# If the same source path appears in multiple runs, keep the most recent.
$seen = @{}   # Source -> [PSCustomObject]

foreach ($reportFile in $failureReports) {

    $reportDir = $reportFile.DirectoryName

    # ---- Load SummaryReport from the same Report folder ----
    $summaryPath = Join-Path $reportDir "SummaryReport.csv"

    $workflowId      = "N/A"
    $taskId          = "N/A"
    $jobSource       = "N/A"
    $jobDestination  = "N/A"
    $jobStartTime    = "N/A"
    $jobDate         = $null

    if (Test-Path $summaryPath) {
        try {
            # Import-Csv handles the UTF-8 BOM fine in PS5+; strip it from first header just in case
            $summaryRows = Import-Csv -Path $summaryPath -Encoding UTF8

            # Fix BOM on first property name if present
            if ($summaryRows -and $summaryRows[0].psobject.Properties.Name[0] -match '^\xEF\xBB\xBF|^\uFEFF') {
                $badProp = $summaryRows[0].psobject.Properties.Name[0]
                $cleanName = $badProp -replace '^\uFEFF', ''
                foreach ($r in $summaryRows) {
                    $val = $r.$badProp
                    $r.psobject.Properties.Remove($badProp)
                    $r | Add-Member -NotePropertyName $cleanName -NotePropertyValue $val
                }
            }

            # Use the first row for common job-level fields
            $firstRow = $summaryRows[0]
            $workflowId     = $firstRow.'Workflow ID'
            $taskId         = $firstRow.'Task ID'
            $jobSource      = $firstRow.Source
            $jobDestination = $firstRow.Destination
            $jobStartTime   = $firstRow.'Start time'

            if ($jobStartTime -and $jobStartTime.Trim() -ne "") {
                try { $jobDate = [DateTime]::Parse($jobStartTime) } catch { $jobDate = $null }
            }
        }
        catch {
            Write-Host "  Warning: Could not read $summaryPath - $_" -ForegroundColor Yellow
        }
    }

    # Fall back: derive Workflow ID from folder name (WF_<guid-prefix>)
    if ($workflowId -eq "N/A") {
        $wfFolder = Split-Path (Split-Path $reportFile.FullName -Parent) -Leaf
        # folder is "Report"; go one more level up to get WF_xxx
        $wfFolder = Split-Path (Split-Path (Split-Path $reportFile.FullName -Parent) -Parent) -Leaf
        if ($wfFolder -match '^WF_(.+)$') { $workflowId = $Matches[1] }
        # Fall back date = file modified time
        if (-not $jobDate) {
            $jobDate      = $reportFile.LastWriteTime
            $jobStartTime = $reportFile.LastWriteTime.ToString("M/d/yyyy h:mm:ss tt")
        }
    }

    # ---- Date filter ----
    if ($jobDate -and $jobDate.Date -lt $cutoffDate) {
        Write-Host "  Skipping (outside date range, started $($jobDate.ToString('yyyy-MM-dd'))): $($reportFile.FullName)" -ForegroundColor DarkGray
        continue
    }

    $jobDateStr = if ($jobDate) { $jobDate.ToString("yyyy-MM-dd") } else { "Unknown" }

    # ---- Parse FailureSummaryReport ----
    try {
        $rows = Import-Csv -Path $reportFile.FullName -Encoding UTF8 | Where-Object {
            $_.Status -eq "Failed" -and
            $_.Message -eq "Scan File Failure:Target path is too long"
        }

        $matchCount = 0
        foreach ($row in $rows) {
            $matchCount++
            $sourceKey = $row.Source.Trim()

            $entry = [PSCustomObject]@{
                Date                  = $jobDateStr
                StartTime             = $jobStartTime
                WorkflowID            = $workflowId
                TaskID                = $taskId
                JobSourceRoot         = $jobSource
                JobDestinationRoot    = $jobDestination
                FailedItemSource      = $row.Source
                FailedItemDestination = $row.Destination
                ItemName              = $row.'Item name'
                Extension             = $row.Extension
                ItemSizeBytes         = $row.'Item size (bytes)'
                Type                  = $row.Type
                Message               = $row.Message
                ErrorCode             = $row.'Error code'
                ReportFile            = $reportFile.FullName
            }

            if (-not $seen.ContainsKey($sourceKey)) {
                $seen[$sourceKey] = $entry
            } else {
                # Keep the most recent occurrence
                $existing = $seen[$sourceKey]
                $existDate = $null
                try { $existDate = [DateTime]::Parse($existing.StartTime) } catch {}
                if ($jobDate -and ($existDate -eq $null -or $jobDate -gt $existDate)) {
                    $seen[$sourceKey] = $entry
                }
            }
        }

        if ($matchCount -gt 0) {
            Write-Host "  $($reportFile.FullName) -> $matchCount long-path failure(s)" -ForegroundColor White
        }
    }
    catch {
        Write-Host "  Warning: Could not parse $($reportFile.FullName) - $_" -ForegroundColor Yellow
    }
}

# ── Output ─────────────────────────────────────────────────
Write-Host ""

if ($seen.Count -eq 0) {
    Write-Host "No 'Scan File Failure:Target path is too long' errors found in the selected period." -ForegroundColor Yellow
    Write-Host "Press any key to exit..."
    $null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
    exit 0
}

Write-Host "Total unique long-path failures: $($seen.Count)" -ForegroundColor Green

$timestamp  = Get-Date -Format "yyyyMMdd_HHmmss"
$outputFile = Join-Path $ScriptDir "LongPathErrors_$timestamp.csv"

$seen.Values |
    Sort-Object Date, WorkflowID, FailedItemSource |
    Export-Csv -Path $outputFile -NoTypeInformation -Encoding UTF8

Write-Host ""
Write-Host "Report saved to:" -ForegroundColor Green
Write-Host $outputFile -ForegroundColor Cyan
Write-Host ""
Write-Host "Press any key to exit..."
$null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
