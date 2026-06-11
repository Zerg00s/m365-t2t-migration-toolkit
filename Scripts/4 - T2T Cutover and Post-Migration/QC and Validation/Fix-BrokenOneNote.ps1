# Fix-BrokenOneNote.ps1
# Finds OneNote notebooks displayed as plain folders after migration and fixes them.
# Fix: sets HTML_x0020_File_x0020_Type = "OneNote.Notebook" on the folder item.
#
# Uses Id-based batching to page through all items (bypasses the 5000-item list view threshold).
#
# Requires: PnP.PowerShell module
#   Install-Module PnP.PowerShell -Scope CurrentUser

$ErrorActionPreference = "Stop"

# --- Prompt for inputs ---
Write-Host ""
Write-Host "=== Fix Broken OneNote Notebooks ===" -ForegroundColor Cyan
Write-Host ""

$siteUrl = Read-Host "Enter SharePoint site URL (e.g. https://contoso.sharepoint.com/sites/MySite)"
$siteUrl = $siteUrl.TrimEnd('/')

if ([string]::IsNullOrWhiteSpace($siteUrl)) {
    Write-Host "No URL provided. Exiting." -ForegroundColor Red
    exit 1
}

Write-Host ""
Write-Host "  [R] Report only - scan and show broken notebooks"
Write-Host "  [F] Fix - scan and fix broken notebooks"
Write-Host ""
$mode = Read-Host "Choose mode (R/F)"
$fixMode = $mode -eq 'F'

if ($fixMode) {
    Write-Host ""
    Write-Host "FIX MODE: Broken notebooks will be repaired." -ForegroundColor Yellow
} else {
    Write-Host ""
    Write-Host "REPORT MODE: No changes will be made." -ForegroundColor Gray
}

# --- Connect ---
Write-Host ""
Write-Host "Connecting to $siteUrl ..." -ForegroundColor Cyan
Connect-PnPOnline -Url $siteUrl -UseWebLogin
Write-Host "Connected." -ForegroundColor Green

# --- Get document libraries via REST ---
Write-Host ""
Write-Host "Loading document libraries..." -ForegroundColor Cyan

$libsResponse = Invoke-PnPSPRestMethod -Url "$siteUrl/_api/web/lists?`$select=Id,Title,BaseType,Hidden,RootFolder/ServerRelativeUrl&`$expand=RootFolder&`$filter=BaseType eq 1 and Hidden eq false"

$libraries = @()
foreach ($lib in $libsResponse.value) {
    $libraries += [PSCustomObject]@{
        Id       = $lib.Id
        Title    = $lib.Title
        RootUrl  = $lib.RootFolder.ServerRelativeUrl
    }
}

Write-Host "Found $($libraries.Count) document libraries."

# --- Scan each library using Id-based batching (threshold-safe) ---
Write-Host "Scanning for OneNote notebooks..." -ForegroundColor Cyan

$allNotebooks = @()
$processedFolders = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)

foreach ($lib in $libraries) {
    Write-Host "  Scanning: $($lib.Title) ..." -NoNewline

    try {
        # Page through ALL items using Id-based batching (Id is always indexed = threshold-safe)
        $onetoc2Dirs = @{}       # parent dir path -> $true
        $folderItems = @{}       # FileRef -> @{Id; Name; HtmlFileType}
        $lastId = 0
        $hasMore = $true
        $totalItems = 0

        while ($hasMore) {
            $itemsUrl = "$siteUrl/_api/web/lists(guid'$($lib.Id)')/items?`$select=Id,FileLeafRef,FileRef,FileDirRef,HTML_x0020_File_x0020_Type,FSObjType&`$top=5000&`$orderby=Id asc&`$filter=Id gt $lastId"

            try {
                $itemsResponse = Invoke-PnPSPRestMethod -Url $itemsUrl -Method Get -ErrorAction Stop
            } catch {
                Write-Host " error on page: $($_.Exception.Message)" -ForegroundColor Red
                $hasMore = $false
                break
            }

            $pageItems = $itemsResponse.value
            if (-not $pageItems -or $pageItems.Count -eq 0) {
                $hasMore = $false
                break
            }

            foreach ($item in $pageItems) {
                $lastId = $item.Id
                $totalItems++

                if ($item.FSObjType -eq 1) {
                    # Folder item — store for later cross-reference
                    if ($item.FileRef) {
                        $folderItems[$item.FileRef] = @{
                            Id           = $item.Id
                            Name         = $item.FileLeafRef
                            HtmlFileType = $item.HTML_x0020_File_x0020_Type
                        }
                    }
                }
                elseif ($item.FileLeafRef -and $item.FileLeafRef.EndsWith('.onetoc2', [StringComparison]::OrdinalIgnoreCase)) {
                    # .onetoc2 file — record its parent directory
                    if ($item.FileDirRef) {
                        $onetoc2Dirs[$item.FileDirRef] = $true
                    }
                }
            }

            $hasMore = $pageItems.Count -ge 5000
        }

        # Cross-reference: each .onetoc2 parent dir is the notebook (or section group).
        # Deduplicate section groups: skip dirs whose ancestor is also a .onetoc2 parent.
        $candidateDirs = @($onetoc2Dirs.Keys)
        $notebookDirs = @()
        foreach ($dir in $candidateDirs) {
            $isSectionGroup = $false
            foreach ($otherDir in $candidateDirs) {
                if ($dir -ne $otherDir -and $dir.StartsWith("$otherDir/", [StringComparison]::OrdinalIgnoreCase)) {
                    $isSectionGroup = $true
                    break
                }
            }
            if (-not $isSectionGroup) { $notebookDirs += $dir }
        }

        $libNotebooks = @()

        foreach ($dir in $notebookDirs) {
            if (-not $processedFolders.Add($dir)) { continue }

            if ($folderItems.ContainsKey($dir)) {
                $fi = $folderItems[$dir]
                $htmlFileType = $fi.HtmlFileType

                # Skip folders with a known non-notebook type (e.g. Team.Channel)
                if ($htmlFileType -and $htmlFileType -ne 'OneNote.Notebook') { continue }

                $isBroken = $htmlFileType -ne "OneNote.Notebook"

                $libNotebooks += [PSCustomObject]@{
                    Library      = $lib.Title
                    LibraryId    = $lib.Id
                    FolderName   = $fi.Name
                    FolderPath   = $dir
                    ItemId       = $fi.Id
                    HtmlFileType = if ($htmlFileType) { $htmlFileType } else { "(empty)" }
                    IsBroken     = $isBroken
                }
            }
        }

        $brokenCount = @($libNotebooks | Where-Object { $_.IsBroken }).Count
        $totalCount = $libNotebooks.Count

        if ($totalCount -gt 0) {
            Write-Host " $totalItems items scanned, $totalCount notebook(s), $brokenCount broken." -ForegroundColor $(if ($brokenCount -gt 0) { "Yellow" } else { "Green" })
        } else {
            Write-Host " $totalItems items scanned, no notebooks." -ForegroundColor Gray
        }

        $allNotebooks += $libNotebooks

    } catch {
        Write-Host " error: $($_.Exception.Message)" -ForegroundColor Red
    }
}

# --- Display results ---
Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  RESULTS" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

$broken = @($allNotebooks | Where-Object { $_.IsBroken })
$healthy = @($allNotebooks | Where-Object { -not $_.IsBroken })

Write-Host "Total notebooks found:  $($allNotebooks.Count)"
Write-Host "Healthy:                $($healthy.Count)" -ForegroundColor Green
Write-Host "Broken:                 $($broken.Count)" -ForegroundColor $(if ($broken.Count -gt 0) { "Red" } else { "Green" })
Write-Host ""

if ($allNotebooks.Count -gt 0) {
    $allNotebooks | Format-Table -AutoSize -Property @(
        @{L='Library';E={$_.Library}},
        @{L='Notebook';E={$_.FolderName}},
        @{L='HTML File Type';E={$_.HtmlFileType}},
        @{L='Status';E={ if ($_.IsBroken) { 'BROKEN' } else { 'OK' } }},
        @{L='Item ID';E={$_.ItemId}}
    )
}

if ($broken.Count -eq 0) {
    Write-Host "No broken notebooks found. Nothing to fix!" -ForegroundColor Green
    exit 0
}

# --- Fix ---
if (-not $fixMode) {
    Write-Host "Report complete. Run again with Fix mode to apply repairs." -ForegroundColor Gray
    exit 0
}

Write-Host "Fixing $($broken.Count) broken notebook(s)..." -ForegroundColor Yellow
Write-Host ""

$fixedCount = 0
$failedCount = 0

foreach ($nb in $broken) {
    Write-Host "  Fixing: $($nb.FolderName) (Item $($nb.ItemId)) ..." -NoNewline

    try {
        # Use ValidateUpdateListItem — standard update silently ignores this system field
        $body = '{"formValues":[{"FieldName":"HTML_x0020_File_x0020_Type","FieldValue":"OneNote.Notebook"}],"bNewDocumentUpdate":false}'

        $restUrl = "$siteUrl/_api/web/lists(guid'$($nb.LibraryId)')/items($($nb.ItemId))/ValidateUpdateListItem"
        $response = Invoke-PnPSPRestMethod -Method Post -Url $restUrl -Content $body -ContentType "application/json;odata=nometadata"

        # Check for field-level errors
        $hasError = $false
        $resultValues = $null
        if ($response.value) {
            $resultValues = $response.value
        } elseif ($response.d -and $response.d.ValidateUpdateListItem -and $response.d.ValidateUpdateListItem.results) {
            $resultValues = $response.d.ValidateUpdateListItem.results
        }

        if ($resultValues) {
            foreach ($fieldResult in $resultValues) {
                if ($fieldResult.HasException) {
                    Write-Host " FAILED: $($fieldResult.ErrorMessage)" -ForegroundColor Red
                    $hasError = $true
                    $failedCount++
                    break
                }
            }
        }

        if (-not $hasError) {
            Write-Host " OK" -ForegroundColor Green
            $fixedCount++
        }
    } catch {
        Write-Host " FAILED: $($_.Exception.Message)" -ForegroundColor Red
        $failedCount++
    }
}

Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  FIX COMPLETE" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  Fixed:  $fixedCount" -ForegroundColor Green
if ($failedCount -gt 0) {
    Write-Host "  Failed: $failedCount" -ForegroundColor Red
}
Write-Host ""
