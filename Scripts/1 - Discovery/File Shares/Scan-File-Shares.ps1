#===============================================================================
# File Share Scanner - CSV-Driven
# Compatible with: PowerShell 2.0+ (Windows Server 2008 R2)
# Reads UNC paths from a CSV file, scans each path
# Outputs (user selects which):
#   1. Summary per share       (always - CSV for Excel, one row per UNC path)
#   2. File listing with sizes (optional)
#   3. Permissions report      (optional - NTFS ACLs on folders + Share perms)
#===============================================================================

#region CSV Selection
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Definition

# Find all CSV files in the script directory
$csvFiles = @(Get-ChildItem -Path $scriptDir -Filter "*.csv" | Sort-Object Name)

if ($csvFiles.Count -eq 0) {
    Write-Host "ERROR: No CSV files found in $scriptDir" -ForegroundColor Red
    Write-Host "Place a CSV file containing UNC folder paths in the same folder as this script."
    exit 1
}

$selectedCsv = $null

if ($csvFiles.Count -eq 1) {
    $selectedCsv = $csvFiles[0]
    Write-Host "Found CSV file: $($selectedCsv.Name)" -ForegroundColor Cyan
} else {
    Write-Host "Multiple CSV files found:" -ForegroundColor Cyan
    Write-Host ""
    for ($i = 0; $i -lt $csvFiles.Count; $i++) {
        Write-Host ("  [{0}] {1}" -f ($i + 1), $csvFiles[$i].Name)
    }
    Write-Host ""

    do {
        $choice = Read-Host "Select a CSV file (1-$($csvFiles.Count))"
        $choiceNum = 0
        $valid = [int]::TryParse($choice, [ref]$choiceNum)
        if ($valid -and $choiceNum -ge 1 -and $choiceNum -le $csvFiles.Count) {
            $selectedCsv = $csvFiles[$choiceNum - 1]
        } else {
            Write-Host "Invalid selection. Please enter a number between 1 and $($csvFiles.Count)." -ForegroundColor Yellow
            $valid = $false
        }
    } while (-not $valid)
}

Write-Host ""
Write-Host "Using CSV: $($selectedCsv.FullName)" -ForegroundColor Green
Write-Host ""
#endregion

#region Extract UNC Paths from CSV
$csvData = Import-Csv -Path $selectedCsv.FullName
if ($csvData.Count -eq 0) {
    Write-Host "ERROR: CSV file is empty." -ForegroundColor Red
    exit 1
}

# Get all column headers
$headers = $csvData[0] | Get-Member -MemberType NoteProperty | Select-Object -ExpandProperty Name

# Find columns that contain UNC paths (values starting with \\)
$uncColumns = @()
foreach ($header in $headers) {
    foreach ($row in $csvData) {
        $val = $row.$header
        if ($val -and $val.ToString().Trim() -match '^\\\\') {
            $uncColumns += $header
            break
        }
    }
}

if ($uncColumns.Count -eq 0) {
    Write-Host "ERROR: No columns containing UNC paths (\\...) found in the CSV." -ForegroundColor Red
    Write-Host ""
    Write-Host "Available columns:" -ForegroundColor Yellow
    foreach ($h in $headers) { Write-Host "  - $h" }
    exit 1
}

$selectedColumn = $null

if ($uncColumns.Count -eq 1) {
    $selectedColumn = $uncColumns[0]
    Write-Host "Detected UNC path column: $selectedColumn" -ForegroundColor Cyan
} else {
    Write-Host "Multiple columns with UNC paths detected:" -ForegroundColor Cyan
    Write-Host ""
    for ($i = 0; $i -lt $uncColumns.Count; $i++) {
        $sample = ""
        foreach ($row in $csvData) {
            $val = $row.($uncColumns[$i])
            if ($val -and $val.ToString().Trim() -match '^\\\\') {
                $sample = $val.ToString().Trim()
                break
            }
        }
        Write-Host ("  [{0}] {1}  (e.g. {2})" -f ($i + 1), $uncColumns[$i], $sample)
    }
    Write-Host ""

    do {
        $choice = Read-Host "Select the column containing folder paths (1-$($uncColumns.Count))"
        $choiceNum = 0
        $valid = [int]::TryParse($choice, [ref]$choiceNum)
        if ($valid -and $choiceNum -ge 1 -and $choiceNum -le $uncColumns.Count) {
            $selectedColumn = $uncColumns[$choiceNum - 1]
        } else {
            Write-Host "Invalid selection." -ForegroundColor Yellow
            $valid = $false
        }
    } while (-not $valid)
}

# Extract unique UNC paths from the selected column
$uncPaths = @()
$seen = @{}
foreach ($row in $csvData) {
    $val = $row.$selectedColumn
    if ($val) {
        $path = $val.ToString().Trim()
        if ($path -match '^\\\\' -and -not $seen.ContainsKey($path)) {
            $uncPaths += $path
            $seen[$path] = $true
        }
    }
}

if ($uncPaths.Count -eq 0) {
    Write-Host "ERROR: No UNC paths found in column '$selectedColumn'." -ForegroundColor Red
    exit 1
}

Write-Host ""
Write-Host "Found $($uncPaths.Count) unique UNC path(s) to scan:" -ForegroundColor Green
foreach ($p in $uncPaths) {
    Write-Host "  $p"
}
Write-Host ""
#endregion

#region Report Options (non-interactive defaults baked in)
$includeFileListing = $true
$includeACL         = $true
$aclFilesToo        = $false   # folder-level ACLs only (files inherit)

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  Report Options (defaults)" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  Summary report:   ALWAYS"                         -ForegroundColor Green
Write-Host "  File listing:     YES  (always included)"         -ForegroundColor Green
Write-Host "  ACL report:       YES (folder level only)"        -ForegroundColor Green
Write-Host ""
#endregion

#region Configuration
$timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
$config = @{
    OutputDir   = Join-Path $scriptDir "Reports"
    BatchSize   = 1000
    Timestamp   = $timestamp
}
# File type category definitions (extension -> category)
$categoryMap = @{
    ".doc" = "Word"; ".docx" = "Word"; ".docm" = "Word"; ".dot" = "Word"; ".dotx" = "Word"; ".dotm" = "Word"; ".rtf" = "Word"
    ".xls" = "Excel"; ".xlsx" = "Excel"; ".xlsm" = "Excel"; ".xlsb" = "Excel"; ".xlt" = "Excel"; ".xltx" = "Excel"; ".xltm" = "Excel"; ".csv" = "Excel"
    ".ppt" = "PowerPoint"; ".pptx" = "PowerPoint"; ".pptm" = "PowerPoint"; ".pot" = "PowerPoint"; ".potx" = "PowerPoint"; ".pps" = "PowerPoint"; ".ppsx" = "PowerPoint"
    ".pdf" = "PDF"
    ".one" = "OneNote"; ".onetoc2" = "OneNote"
    ".vsd" = "Visio"; ".vsdx" = "Visio"; ".vsdm" = "Visio"; ".vst" = "Visio"; ".vstx" = "Visio"
    ".mpp" = "Project"; ".mpt" = "Project"
    ".accdb" = "Access"; ".accde" = "Access"; ".mdb" = "Access"; ".mde" = "Access"
    ".msg" = "Email"; ".eml" = "Email"; ".pst" = "Email"; ".ost" = "Email"
    ".jpg" = "Images"; ".jpeg" = "Images"; ".png" = "Images"; ".gif" = "Images"; ".bmp" = "Images"; ".tif" = "Images"; ".tiff" = "Images"; ".svg" = "Images"; ".ico" = "Images"; ".webp" = "Images"; ".raw" = "Images"
    ".mp4" = "Video"; ".avi" = "Video"; ".mov" = "Video"; ".wmv" = "Video"; ".mkv" = "Video"; ".flv" = "Video"; ".webm" = "Video"; ".mpg" = "Video"; ".mpeg" = "Video"; ".m4v" = "Video"
    ".mp3" = "Audio"; ".wav" = "Audio"; ".wma" = "Audio"; ".aac" = "Audio"; ".flac" = "Audio"; ".ogg" = "Audio"; ".m4a" = "Audio"
    ".txt" = "Text"; ".log" = "Text"; ".ini" = "Text"; ".cfg" = "Text"; ".xml" = "Text"; ".json" = "Text"; ".yml" = "Text"; ".yaml" = "Text"
    ".htm" = "Web"; ".html" = "Web"; ".css" = "Web"; ".js" = "Web"; ".aspx" = "Web"; ".asp" = "Web"; ".php" = "Web"
    ".zip" = "Archives"; ".rar" = "Archives"; ".7z" = "Archives"; ".tar" = "Archives"; ".gz" = "Archives"; ".cab" = "Archives"
    ".exe" = "Executables"; ".msi" = "Executables"; ".dll" = "Executables"; ".bat" = "Executables"; ".cmd" = "Executables"; ".ps1" = "Executables"; ".vbs" = "Executables"
    ".dwg" = "CAD"; ".dxf" = "CAD"; ".dgn" = "CAD"
}
# Ordered list of categories for CSV columns
$categoryList = @("Word", "Excel", "PowerPoint", "PDF", "OneNote", "Visio", "Project", "Access", "Email", "Images", "Video", "Audio", "Text", "Web", "Archives", "Executables", "CAD", "Other")
#endregion

#region Initialize
if (!(Test-Path $config.OutputDir)) {
    New-Item -ItemType Directory -Path $config.OutputDir -Force | Out-Null
}

$outputFiles = @{
    Summary       = Join-Path $config.OutputDir ("Summary_" + $config.Timestamp + ".csv")
    FileTypes     = Join-Path $config.OutputDir ("FileTypes_" + $config.Timestamp + ".csv")
    Extensions    = Join-Path $config.OutputDir ("Extensions_" + $config.Timestamp + ".csv")
    ErrorLog      = Join-Path $config.OutputDir ("Errors_" + $config.Timestamp + ".csv")
}

if ($includeFileListing) {
    $outputFiles.FileListing = Join-Path $config.OutputDir ("FileListing_" + $config.Timestamp + ".csv")
}
if ($includeACL) {
    $outputFiles.Permissions      = Join-Path $config.OutputDir ("Permissions_" + $config.Timestamp + ".csv")
    $outputFiles.SharePermissions = Join-Path $config.OutputDir ("SharePermissions_" + $config.Timestamp + ".csv")
}

# ArrayLists for batch writing
$errorLog = New-Object System.Collections.ArrayList

if ($includeFileListing) {
    $fileListBatch = New-Object System.Collections.ArrayList
}
if ($includeACL) {
    $permissionsBatch = New-Object System.Collections.ArrayList
    $sharePermissions = New-Object System.Collections.ArrayList
}

# Per-share summary tracking
$shareSummaries = @{}

# Write CSV headers
"Path,ErrorMessage,Timestamp" |
    Out-File -FilePath $outputFiles.ErrorLog -Encoding UTF8

if ($includeFileListing) {
    "SourceShare,FullPath,Name,Extension,Type,SizeBytes,SizeMB,CreatedDate,ModifiedDate,Owner,PathLength" |
        Out-File -FilePath $outputFiles.FileListing -Encoding UTF8
}
if ($includeACL) {
    "SourceShare,Path,IdentityReference,FileSystemRights,AccessControlType,IsInherited,InheritanceFlags,PropagationFlags" |
        Out-File -FilePath $outputFiles.Permissions -Encoding UTF8
    "ShareName,SharePath,IdentityReference,Permission,AccessType" |
        Out-File -FilePath $outputFiles.SharePermissions -Encoding UTF8
}
#endregion

#region Functions
function Write-Log {
    param([string]$Message, [string]$Level = "INFO")
    $ts = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $color = switch ($Level) {
        "ERROR"   { "Red" }
        "WARNING" { "Yellow" }
        "SUCCESS" { "Green" }
        default   { "White" }
    }
    Write-Host "[$ts] [$Level] $Message" -ForegroundColor $color
}

function Format-Size {
    param([long]$Bytes)
    if ($Bytes -ge 1GB) { return "{0:N2} GB" -f ($Bytes / 1GB) }
    if ($Bytes -ge 1MB) { return "{0:N2} MB" -f ($Bytes / 1MB) }
    if ($Bytes -ge 1KB) { return "{0:N2} KB" -f ($Bytes / 1KB) }
    return "$Bytes B"
}

function Export-FileListBatch {
    param(
        [System.Collections.ArrayList]$Data,
        [string]$FilePath
    )
    if ($Data.Count -eq 0) { return }

    $Data | ForEach-Object {
        '"{0}","{1}","{2}","{3}","{4}",{5},{6},"{7}","{8}","{9}",{10}' -f `
            ($_.SourceShare -replace '"', '""'),
            ($_.FullPath -replace '"', '""'),
            ($_.Name -replace '"', '""'),
            $_.Extension,
            $_.Type,
            $_.SizeBytes,
            $_.SizeMB,
            $_.CreatedDate,
            $_.ModifiedDate,
            ($_.Owner -replace '"', '""'),
            $_.PathLength
    } | Out-File -FilePath $FilePath -Append -Encoding UTF8

    $Data.Clear()
}

function Export-PermissionsBatch {
    param(
        [System.Collections.ArrayList]$Data,
        [string]$FilePath
    )
    if ($Data.Count -eq 0) { return }

    $Data | ForEach-Object {
        '"{0}","{1}","{2}","{3}","{4}","{5}","{6}","{7}"' -f `
            ($_.SourceShare -replace '"', '""'),
            ($_.Path -replace '"', '""'),
            $_.IdentityReference,
            $_.FileSystemRights,
            $_.AccessControlType,
            $_.IsInherited,
            $_.InheritanceFlags,
            $_.PropagationFlags
    } | Out-File -FilePath $FilePath -Append -Encoding UTF8

    $Data.Clear()
}

function Export-SharePermBatch {
    param(
        [System.Collections.ArrayList]$Data,
        [string]$FilePath
    )
    if ($Data.Count -eq 0) { return }

    $Data | ForEach-Object {
        '"{0}","{1}","{2}","{3}","{4}"' -f `
            $_.ShareName, ($_.SharePath -replace '"', '""'), $_.IdentityReference, $_.Permission, $_.AccessType
    } | Out-File -FilePath $FilePath -Append -Encoding UTF8

    $Data.Clear()
}

function Export-ErrorBatch {
    param(
        [System.Collections.ArrayList]$Data,
        [string]$FilePath
    )
    if ($Data.Count -eq 0) { return }

    $Data | ForEach-Object {
        '"{0}","{1}","{2}"' -f ($_.Path -replace '"', '""'), ($_.ErrorMessage -replace '"', '""'), $_.Timestamp
    } | Out-File -FilePath $FilePath -Append -Encoding UTF8

    $Data.Clear()
}

function Process-SharePath {
    param([string]$RootPath)

    Write-Log "Scanning: $RootPath"

    # Initialize per-share summary
    $summary = @{
        UNCPath         = $RootPath
        TotalSizeBytes  = [long]0
        TotalFiles      = 0
        TotalFolders    = 0
        LargestFileSize = [long]0
        LargestFilePath = ""
        LongestPath     = 0
        LongestPathName = ""
        Errors          = 0
        StartTime       = Get-Date
    }

    # Category tracking: hashtable of category -> @{ Count = 0; Size = [long]0 }
    $catStats = @{}
    foreach ($cat in $categoryList) {
        $catStats[$cat] = @{ Count = 0; Size = [long]0 }
    }

    # Extension tracking: hashtable of extension -> @{ Count = 0; Size = [long]0 }
    $extStats = @{}

    # Enumerate all items (files + folders) in one call
    $items = @()
    try {
        $rootItem = Get-Item -Path $RootPath -ErrorAction Stop
        $items += $rootItem
        $items += @(Get-ChildItem -Path $RootPath -Recurse -Force -ErrorAction SilentlyContinue)
    }
    catch {
        $errObj = New-Object PSObject
        $errObj | Add-Member -Type NoteProperty -Name "Path" -Value $RootPath
        $errObj | Add-Member -Type NoteProperty -Name "ErrorMessage" -Value $_.Exception.Message
        $errObj | Add-Member -Type NoteProperty -Name "Timestamp" -Value (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
        [void]$errorLog.Add($errObj)
        $summary.Errors++
        $summary.EndTime = Get-Date
        $shareSummaries[$RootPath] = $summary
        Write-Log "Cannot access $RootPath : $($_.Exception.Message)" "ERROR"
        return
    }

    $totalItems = $items.Count
    Write-Log "Found $totalItems items in $RootPath"

    $lastProgress = Get-Date
    $localCount = 0

    foreach ($item in $items) {
        $localCount++
        $currentPath = $item.FullName
        $pathLength = $currentPath.Length

        # Track longest path
        if ($pathLength -gt $summary.LongestPath) {
            $summary.LongestPath = $pathLength
            $summary.LongestPathName = $currentPath
        }

        # Progress every 5 seconds
        $now = Get-Date
        if (($now - $lastProgress).TotalSeconds -ge 5) {
            $pct = [math]::Round(($localCount / $totalItems) * 100, 1)
            Write-Log ("  Progress: {0}/{1} ({2}%) - {3} files, {4}" -f $localCount, $totalItems, $pct, $summary.TotalFiles, (Format-Size $summary.TotalSizeBytes))
            $lastProgress = $now
        }

        $isFolder = $item.PSIsContainer
        $fileSize = [long]0
        $owner = ""

        if ($isFolder) {
            $summary.TotalFolders++
        } else {
            $summary.TotalFiles++
            try { $fileSize = $item.Length } catch { $fileSize = 0 }
            $summary.TotalSizeBytes += $fileSize
            if ($fileSize -gt $summary.LargestFileSize) {
                $summary.LargestFileSize = $fileSize
                $summary.LargestFilePath = $currentPath
            }

            # Track by category and extension
            $ext = ""
            if ($item.Extension) { $ext = $item.Extension.ToLower() }
            $cat = "Other"
            if ($ext -and $categoryMap.ContainsKey($ext)) { $cat = $categoryMap[$ext] }
            $catStats[$cat].Count++
            $catStats[$cat].Size += $fileSize

            if ($ext) {
                if (-not $extStats.ContainsKey($ext)) {
                    $extStats[$ext] = @{ Count = 0; Size = [long]0 }
                }
                $extStats[$ext].Count++
                $extStats[$ext].Size += $fileSize
            }
        }

        # ACL: folders always, files only if user chose "folders + files"
        if ($includeACL -and ($isFolder -or $aclFilesToo)) {
            try {
                $acl = Get-Acl -Path $currentPath -ErrorAction Stop
                $owner = $acl.Owner

                foreach ($accessRule in $acl.Access) {
                    $permObj = New-Object PSObject
                    $permObj | Add-Member -Type NoteProperty -Name "SourceShare" -Value $RootPath
                    $permObj | Add-Member -Type NoteProperty -Name "Path" -Value $currentPath
                    $permObj | Add-Member -Type NoteProperty -Name "IdentityReference" -Value $accessRule.IdentityReference.ToString()
                    $permObj | Add-Member -Type NoteProperty -Name "FileSystemRights" -Value $accessRule.FileSystemRights.ToString()
                    $permObj | Add-Member -Type NoteProperty -Name "AccessControlType" -Value $accessRule.AccessControlType.ToString()
                    $permObj | Add-Member -Type NoteProperty -Name "IsInherited" -Value $accessRule.IsInherited.ToString()
                    $permObj | Add-Member -Type NoteProperty -Name "InheritanceFlags" -Value $accessRule.InheritanceFlags.ToString()
                    $permObj | Add-Member -Type NoteProperty -Name "PropagationFlags" -Value $accessRule.PropagationFlags.ToString()
                    [void]$permissionsBatch.Add($permObj)
                }
            }
            catch {
                $errObj = New-Object PSObject
                $errObj | Add-Member -Type NoteProperty -Name "Path" -Value $currentPath
                $errObj | Add-Member -Type NoteProperty -Name "ErrorMessage" -Value $_.Exception.Message
                $errObj | Add-Member -Type NoteProperty -Name "Timestamp" -Value (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
                [void]$errorLog.Add($errObj)
                $summary.Errors++
            }
        }

        # File listing entry (no Get-Acl call - uses file system properties only)
        if ($includeFileListing) {
            $sizeMB = [math]::Round($fileSize / 1MB, 2)
            $createdDate = ""
            $modifiedDate = ""
            try {
                $createdDate = $item.CreationTime.ToString("yyyy-MM-dd HH:mm:ss")
                $modifiedDate = $item.LastWriteTime.ToString("yyyy-MM-dd HH:mm:ss")
            } catch {}

            $ext = ""
            if (-not $isFolder -and $item.Extension) { $ext = $item.Extension }

            $listObj = New-Object PSObject
            $listObj | Add-Member -Type NoteProperty -Name "SourceShare" -Value $RootPath
            $listObj | Add-Member -Type NoteProperty -Name "FullPath" -Value $currentPath
            $listObj | Add-Member -Type NoteProperty -Name "Name" -Value $item.Name
            $listObj | Add-Member -Type NoteProperty -Name "Extension" -Value $ext
            $listObj | Add-Member -Type NoteProperty -Name "Type" -Value $(if ($isFolder) { "Folder" } else { "File" })
            $listObj | Add-Member -Type NoteProperty -Name "SizeBytes" -Value $fileSize
            $listObj | Add-Member -Type NoteProperty -Name "SizeMB" -Value $sizeMB
            $listObj | Add-Member -Type NoteProperty -Name "CreatedDate" -Value $createdDate
            $listObj | Add-Member -Type NoteProperty -Name "ModifiedDate" -Value $modifiedDate
            $listObj | Add-Member -Type NoteProperty -Name "Owner" -Value $owner
            $listObj | Add-Member -Type NoteProperty -Name "PathLength" -Value $pathLength
            [void]$fileListBatch.Add($listObj)
        }

        # Batch export when buffers are full
        $needFlush = $false
        if ($includeFileListing -and $fileListBatch.Count -ge $config.BatchSize) { $needFlush = $true }
        if ($includeACL -and $permissionsBatch.Count -ge $config.BatchSize) { $needFlush = $true }

        if ($needFlush) {
            if ($includeFileListing) {
                Export-FileListBatch -Data $fileListBatch -FilePath $outputFiles.FileListing
            }
            if ($includeACL) {
                Export-PermissionsBatch -Data $permissionsBatch -FilePath $outputFiles.Permissions
            }
            Export-ErrorBatch -Data $errorLog -FilePath $outputFiles.ErrorLog
        }
    }

    $summary.EndTime = Get-Date
    $summary.CatStats = $catStats
    $summary.ExtStats = $extStats
    $shareSummaries[$RootPath] = $summary

    Write-Log ("Completed {0} : {1} files, {2} folders, {3} ({4})" -f `
        $RootPath, $summary.TotalFiles, $summary.TotalFolders, `
        (Format-Size $summary.TotalSizeBytes), `
        ($summary.EndTime - $summary.StartTime).ToString("hh\:mm\:ss")) "SUCCESS"
}
#endregion

#region Main
$globalStart = Get-Date

Write-Log ("=" * 60)
Write-Log "File Share Scanner (CSV-Driven)"
Write-Log ("=" * 60)
Write-Log "Source CSV: $($selectedCsv.Name)"
Write-Log "Path column: $selectedColumn"
Write-Log "Paths to scan: $($uncPaths.Count)"
Write-Log "File listing: $(if ($includeFileListing) { 'Yes' } else { 'No' })"
Write-Log "ACL report: $(if ($includeACL) { if ($aclFilesToo) { 'Yes (folders + files)' } else { 'Yes (folders only)' } } else { 'No' })"
Write-Log ("=" * 60)

# Collect share-level permissions first (if ACL enabled)
if ($includeACL) {
    foreach ($uncPath in $uncPaths) {
        if ($uncPath -match '^\\\\([^\\]+)\\([^\\]+)') {
            $serverName = $matches[1]
            $shareName = $matches[2]
            try {
                $shareSecurity = Get-WmiObject -Class Win32_LogicalShareSecuritySetting -Filter "Name='$shareName'" -ComputerName $serverName -ErrorAction Stop
                if ($shareSecurity) {
                    $securityDescriptor = $shareSecurity.GetSecurityDescriptor().Descriptor
                    foreach ($ace in $securityDescriptor.DACL) {
                        $trustee = $ace.Trustee
                        $userName = if ($trustee.Domain) { "$($trustee.Domain)\$($trustee.Name)" } else { $trustee.Name }
                        $permission = switch ($ace.AccessMask) {
                            2032127 { "Full Control" }
                            1245631 { "Change" }
                            1179817 { "Read" }
                            default { "Custom ($($ace.AccessMask))" }
                        }
                        $accessType = switch ($ace.AceType) {
                            0 { "Allow" }
                            1 { "Deny" }
                            default { "Unknown" }
                        }
                        $obj = New-Object PSObject
                        $obj | Add-Member -Type NoteProperty -Name "ShareName" -Value $shareName
                        $obj | Add-Member -Type NoteProperty -Name "SharePath" -Value $uncPath
                        $obj | Add-Member -Type NoteProperty -Name "IdentityReference" -Value $userName
                        $obj | Add-Member -Type NoteProperty -Name "Permission" -Value $permission
                        $obj | Add-Member -Type NoteProperty -Name "AccessType" -Value $accessType
                        [void]$sharePermissions.Add($obj)
                    }
                }
                Write-Log "Share permissions collected: \\$serverName\$shareName"
            }
            catch {
                Write-Log "Could not get share permissions for \\$serverName\$shareName : $($_.Exception.Message)" "WARNING"
            }
        }
    }
}

# Process each UNC path
foreach ($uncPath in $uncPaths) {
    if (Test-Path $uncPath) {
        Process-SharePath -RootPath $uncPath
    } else {
        Write-Log "Path not accessible: $uncPath" "WARNING"
        $errObj = New-Object PSObject
        $errObj | Add-Member -Type NoteProperty -Name "Path" -Value $uncPath
        $errObj | Add-Member -Type NoteProperty -Name "ErrorMessage" -Value "Path not accessible or does not exist"
        $errObj | Add-Member -Type NoteProperty -Name "Timestamp" -Value (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
        [void]$errorLog.Add($errObj)

        # Still add a summary row for inaccessible paths
        $emptyCats = @{}
        foreach ($cat in $categoryList) { $emptyCats[$cat] = @{ Count = 0; Size = [long]0 } }
        $shareSummaries[$uncPath] = @{
            UNCPath         = $uncPath
            TotalSizeBytes  = 0
            TotalFiles      = 0
            TotalFolders    = 0
            LargestFileSize = 0
            LargestFilePath = ""
            LongestPath     = 0
            LongestPathName = ""
            Errors          = 1
            StartTime       = Get-Date
            EndTime         = Get-Date
            CatStats        = $emptyCats
            ExtStats        = @{}
        }
    }
}

# Flush remaining batches
if ($includeFileListing) {
    Export-FileListBatch -Data $fileListBatch -FilePath $outputFiles.FileListing
}
if ($includeACL) {
    Export-PermissionsBatch -Data $permissionsBatch -FilePath $outputFiles.Permissions
    Export-SharePermBatch -Data $sharePermissions -FilePath $outputFiles.SharePermissions
}
Export-ErrorBatch -Data $errorLog -FilePath $outputFiles.ErrorLog
#endregion

#region Generate Summary CSV (Excel)
$globalEnd = Get-Date
$globalDuration = $globalEnd - $globalStart

# Write summary CSV
"UNC Path,Total Size (Bytes),Total Size,Total Files,Total Folders,Total Items,Largest File (Bytes),Largest File Size,Largest File Path,Longest Path (chars),Longest Path,Errors,Scan Duration" |
    Out-File -FilePath $outputFiles.Summary -Encoding UTF8

foreach ($uncPath in $uncPaths) {
    $s = $shareSummaries[$uncPath]
    $totalItems = $s.TotalFiles + $s.TotalFolders
    $sizeFormatted = Format-Size $s.TotalSizeBytes
    $largestFormatted = Format-Size $s.LargestFileSize
    $dur = ""
    if ($s.EndTime -and $s.StartTime) {
        $dur = ($s.EndTime - $s.StartTime).ToString("hh\:mm\:ss")
    }

    '"{0}",{1},"{2}",{3},{4},{5},{6},"{7}","{8}",{9},"{10}",{11},"{12}"' -f `
        ($uncPath -replace '"', '""'),
        $s.TotalSizeBytes,
        $sizeFormatted,
        $s.TotalFiles,
        $s.TotalFolders,
        $totalItems,
        $s.LargestFileSize,
        $largestFormatted,
        ($s.LargestFilePath -replace '"', '""'),
        $s.LongestPath,
        ($s.LongestPathName -replace '"', '""'),
        $s.Errors,
        $dur |
    Out-File -FilePath $outputFiles.Summary -Append -Encoding UTF8
}

# --- File Types by Category (pivot CSV) ---
# Build header: UNC Path, then Count + Size for each category
$ftHeader = '"UNC Path"'
foreach ($cat in $categoryList) {
    $ftHeader += ',"' + $cat + ' (Count)","' + $cat + ' (Size)"'
}
$ftHeader | Out-File -FilePath $outputFiles.FileTypes -Encoding UTF8

# Totals row accumulator
$totalCats = @{}
foreach ($cat in $categoryList) { $totalCats[$cat] = @{ Count = 0; Size = [long]0 } }

foreach ($uncPath in $uncPaths) {
    $s = $shareSummaries[$uncPath]
    $line = '"{0}"' -f ($uncPath -replace '"', '""')
    foreach ($cat in $categoryList) {
        $c = $s.CatStats[$cat]
        $line += ',{0},"{1}"' -f $c.Count, (Format-Size $c.Size)
        $totalCats[$cat].Count += $c.Count
        $totalCats[$cat].Size += $c.Size
    }
    $line | Out-File -FilePath $outputFiles.FileTypes -Append -Encoding UTF8
}

# TOTAL row
$totLine = '"TOTAL"'
foreach ($cat in $categoryList) {
    $c = $totalCats[$cat]
    $totLine += ',{0},"{1}"' -f $c.Count, (Format-Size $c.Size)
}
$totLine | Out-File -FilePath $outputFiles.FileTypes -Append -Encoding UTF8

# --- Extensions breakdown (long-format CSV) ---
"UNC Path,Extension,Category,File Count,Total Size (Bytes),Total Size" |
    Out-File -FilePath $outputFiles.Extensions -Encoding UTF8

# Totals accumulator for extensions
$totalExts = @{}

foreach ($uncPath in $uncPaths) {
    $s = $shareSummaries[$uncPath]
    # Sort extensions by size descending
    $sortedExts = $s.ExtStats.GetEnumerator() | Sort-Object { $_.Value.Size } -Descending
    foreach ($entry in $sortedExts) {
        $ext = $entry.Key
        $cat = "Other"
        if ($categoryMap.ContainsKey($ext)) { $cat = $categoryMap[$ext] }
        '"{0}","{1}","{2}",{3},{4},"{5}"' -f `
            ($uncPath -replace '"', '""'),
            $ext,
            $cat,
            $entry.Value.Count,
            $entry.Value.Size,
            (Format-Size $entry.Value.Size) |
        Out-File -FilePath $outputFiles.Extensions -Append -Encoding UTF8

        # Accumulate totals
        if (-not $totalExts.ContainsKey($ext)) {
            $totalExts[$ext] = @{ Count = 0; Size = [long]0 }
        }
        $totalExts[$ext].Count += $entry.Value.Count
        $totalExts[$ext].Size += $entry.Value.Size
    }
}

# TOTAL rows for extensions
$sortedTotalExts = $totalExts.GetEnumerator() | Sort-Object { $_.Value.Size } -Descending
foreach ($entry in $sortedTotalExts) {
    $ext = $entry.Key
    $cat = "Other"
    if ($categoryMap.ContainsKey($ext)) { $cat = $categoryMap[$ext] }
    '"TOTAL","{0}","{1}",{2},{3},"{4}"' -f `
        $ext,
        $cat,
        $entry.Value.Count,
        $entry.Value.Size,
        (Format-Size $entry.Value.Size) |
    Out-File -FilePath $outputFiles.Extensions -Append -Encoding UTF8
}
#endregion

#region Console Summary
Write-Log ("-" * 60)
Write-Host ""
Write-Host "===============================================================================" -ForegroundColor Cyan
Write-Host "  SCAN COMPLETE" -ForegroundColor Cyan
Write-Host "===============================================================================" -ForegroundColor Cyan
Write-Host ""
Write-Host ("  Duration:        {0}" -f $globalDuration.ToString("hh\:mm\:ss"))
Write-Host ("  Shares scanned:  {0}" -f $uncPaths.Count)
Write-Host ""

# Per-share summary table
Write-Host "  --- Per-Share Summary ---" -ForegroundColor Yellow
Write-Host ""

foreach ($uncPath in $uncPaths) {
    $s = $shareSummaries[$uncPath]
    Write-Host "  $uncPath" -ForegroundColor White
    Write-Host ("    Files: {0}  |  Folders: {1}  |  Size: {2}  |  Errors: {3}" -f `
        $s.TotalFiles, $s.TotalFolders, (Format-Size $s.TotalSizeBytes), $s.Errors)
    if ($s.LargestFileSize -gt 0) {
        Write-Host ("    Largest file: {0} ({1})" -f (Format-Size $s.LargestFileSize), $s.LargestFilePath)
    }
    if ($s.LongestPath -gt 0) {
        Write-Host ("    Longest path: {0} chars ({1})" -f $s.LongestPath, $s.LongestPathName)
    }
    Write-Host ""
}

Write-Host "  --- Output Files ---" -ForegroundColor Yellow
Write-Host ""
Write-Host "  Summary (Excel):  $($outputFiles.Summary)"
Write-Host "  File Types:       $($outputFiles.FileTypes)"
Write-Host "  Extensions:       $($outputFiles.Extensions)"
if ($includeFileListing) {
    Write-Host "  File Listing:     $($outputFiles.FileListing)"
}
if ($includeACL) {
    Write-Host "  Permissions:      $($outputFiles.Permissions)"
    Write-Host "  Share Perms:      $($outputFiles.SharePermissions)"
}
Write-Host "  Error Log:        $($outputFiles.ErrorLog)"
Write-Host ""
Write-Host "===============================================================================" -ForegroundColor Cyan
Write-Log "Done!" "SUCCESS"
#endregion
