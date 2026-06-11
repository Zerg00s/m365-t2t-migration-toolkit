# =================================================================#
# Teams Membership & Channel Report (Flexible)
# Supports:
#   1. All Teams in the tenant
#   2. Specific Teams from a CSV file
#      - Auto-detects whether the selected column contains GUIDs
#        (resolved directly) or URLs (resolved via SPO)
# =================================================================#

# =================================================================#
# MODULE SETUP
# =================================================================#
if (-not (Get-Module -ListAvailable -Name MicrosoftTeams)) {
    Install-Module MicrosoftTeams -Scope CurrentUser -AllowClobber -Force
}
Import-Module MicrosoftTeams

if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Install-Module ImportExcel -Scope CurrentUser -AllowClobber -Force
}
Import-Module ImportExcel

# =================================================================#
# REPORT OUTPUT FOLDER
# =================================================================#
$ReportFolder = Join-Path $PSScriptRoot "Team Membership Reports"
if (-not (Test-Path $ReportFolder)) {
    New-Item -ItemType Directory -Path $ReportFolder | Out-Null
    Write-Host "Created folder: $ReportFolder" -ForegroundColor Green
}

# =================================================================#
# PROMPT: REPORT TYPE
# =================================================================#
Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  Teams Membership & Channel Report"     -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "Select report type:" -ForegroundColor Yellow
Write-Host "  1. All Teams in the tenant"
Write-Host "  2. Specific Teams from a CSV file"
Write-Host ""

do {
    $ReportType = Read-Host "Enter 1 or 2"
} while ($ReportType -ne "1" -and $ReportType -ne "2")

# =================================================================#
# PROMPT: CSV COLUMN SELECTION & AUTO-DETECT
# =================================================================#
$ColumnMode = $null   # "GUID" or "URL"
$ColumnName = $null
$CsvData    = $null

if ($ReportType -eq "2") {
    # List CSV files in the script folder
    $CsvFiles = Get-ChildItem -Path $PSScriptRoot -Filter "*.csv" -File | Sort-Object Name
    if ($CsvFiles.Count -eq 0) {
        Write-Host "No CSV files found in: $PSScriptRoot" -ForegroundColor Red
        exit 1
    }

    Write-Host ""
    Write-Host "CSV files found in script folder:" -ForegroundColor Yellow
    for ($f = 0; $f -lt $CsvFiles.Count; $f++) {
        Write-Host "  $($f + 1). $($CsvFiles[$f].Name)"
    }
    Write-Host ""

    do {
        $FileChoice = Read-Host "Select a CSV file (enter number)"
        $FileIndex = 0
        $ValidFile = [int]::TryParse($FileChoice, [ref]$FileIndex) -and $FileIndex -ge 1 -and $FileIndex -le $CsvFiles.Count
        if (-not $ValidFile) {
            Write-Host "Invalid selection. Please enter a number between 1 and $($CsvFiles.Count)." -ForegroundColor Red
        }
    } while (-not $ValidFile)

    $CsvPath = $CsvFiles[$FileIndex - 1].FullName
    Write-Host "Selected: $($CsvFiles[$FileIndex - 1].Name)" -ForegroundColor Green

    $CsvData = Import-Csv -Path $CsvPath

    # Display columns with numbered list
    $Columns = $CsvData[0].PSObject.Properties.Name
    Write-Host ""
    Write-Host "Columns found in CSV:" -ForegroundColor Yellow
    for ($c = 0; $c -lt $Columns.Count; $c++) {
        Write-Host "  $($c + 1). $($Columns[$c])"
    }
    Write-Host ""

    do {
        $ColChoice = Read-Host "Enter the number of the column to use as data source"
        $ColIndex = 0
        $ValidChoice = [int]::TryParse($ColChoice, [ref]$ColIndex) -and $ColIndex -ge 1 -and $ColIndex -le $Columns.Count
        if (-not $ValidChoice) {
            Write-Host "Invalid selection. Please enter a number between 1 and $($Columns.Count)." -ForegroundColor Red
        }
    } while (-not $ValidChoice)

    $ColumnName = $Columns[$ColIndex - 1]
    Write-Host "Selected column: $ColumnName" -ForegroundColor Green

    # Auto-detect column type from first non-empty value
    $GuidRegex = "^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$"
    $SampleValue = ($CsvData | ForEach-Object { $_.$ColumnName } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -First 1)

    if ([string]::IsNullOrWhiteSpace($SampleValue)) {
        Write-Host "The selected column contains no values." -ForegroundColor Red
        exit 1
    }

    $SampleValue = $SampleValue.Trim()

    if ($SampleValue -match $GuidRegex) {
        $ColumnMode = "GUID"
        Write-Host "Detected column type: GUID (will resolve directly with Get-Team)" -ForegroundColor Green
    } elseif ($SampleValue -like "http*") {
        $ColumnMode = "URL"
        Write-Host "Detected column type: URL (will resolve GroupId via SPO)" -ForegroundColor Green
    } else {
        Write-Host "Could not detect column type. Sample value: '$SampleValue'" -ForegroundColor Red
        Write-Host "Expected GUIDs (e.g. xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx) or URLs (starting with http)." -ForegroundColor Red
        Write-Host "Please re-run and pick a different column." -ForegroundColor Red
        exit 1
    }
}

# =================================================================#
# PROMPT: INCLUDE GUEST USERS
# =================================================================#
Write-Host ""
Write-Host "Include guest users in the report?" -ForegroundColor Yellow
Write-Host "  Y. Yes - include guests"
Write-Host "  N. No  - exclude guests"
Write-Host ""

do {
    $IncludeGuests = Read-Host "Enter Y or N"
} while ($IncludeGuests -notmatch "^[YyNn]$")
$IncludeGuests = $IncludeGuests.ToUpper() -eq "Y"

if ($IncludeGuests) {
    Write-Host "Guest users will be INCLUDED in the report." -ForegroundColor Green
} else {
    Write-Host "Guest users will be EXCLUDED from the report." -ForegroundColor Yellow
}

# =================================================================#
# PROMPT: SPO ADMIN URL (only if URL column)
# =================================================================#
$AdminUrl = $null
if ($ColumnMode -eq "URL") {
    $DefaultAdmin = "https://fabrikam-admin.sharepoint.com"
    Write-Host ""
    Write-Host "SharePoint Online admin URL is required for URL resolution." -ForegroundColor Yellow
    $AdminInput = Read-Host "SPO Admin URL [$DefaultAdmin]"
    if ([string]::IsNullOrWhiteSpace($AdminInput)) {
        $AdminUrl = $DefaultAdmin
    } else {
        $AdminUrl = $AdminInput.Trim()
    }
    Write-Host "Using SPO Admin URL: $AdminUrl" -ForegroundColor Green
}

# =================================================================#
# PROMPT: REPORT NAME
# =================================================================#
Write-Host ""
$ReportName = Read-Host "Enter a name for this report (without extension)"
if ([string]::IsNullOrWhiteSpace($ReportName)) {
    $ReportName = "Teams_Report_$(Get-Date -Format 'yyyy-MM-dd_HHmmss')"
}
$ReportName = [System.IO.Path]::GetFileNameWithoutExtension($ReportName)
$ExportPath = Join-Path $ReportFolder "$ReportName.xlsx"
Write-Host "Report will be saved to: $ExportPath" -ForegroundColor Green

# =================================================================#
# CONNECT
# =================================================================#
Write-Host ""
Write-Host "Connecting to Microsoft Teams..." -ForegroundColor Yellow
Connect-MicrosoftTeams

if ($ColumnMode -eq "URL") {
    if (-not (Get-Module -ListAvailable -Name Microsoft.Online.SharePoint.PowerShell)) {
        Write-Host "Microsoft.Online.SharePoint.PowerShell module is required for URL resolution." -ForegroundColor Red
        Write-Host "Install it with: Install-Module Microsoft.Online.SharePoint.PowerShell" -ForegroundColor Red
        Disconnect-MicrosoftTeams -Confirm:$false
        exit 1
    }
    Import-Module Microsoft.Online.SharePoint.PowerShell -DisableNameChecking
    Write-Host "Connecting to SPO Admin: $AdminUrl" -ForegroundColor Yellow
    Connect-SPOService -Url $AdminUrl
}

# =================================================================#
# RESOLVE TEAMS
# =================================================================#
$Teams       = @()
$SkippedRows = @()
$ZeroGuid    = "00000000-0000-0000-0000-000000000000"

if ($ReportType -eq "1") {
    # --- All Teams ---
    Write-Host ""
    Write-Host "Retrieving all Teams in the tenant..." -ForegroundColor Yellow
    $Teams = Get-Team

} elseif ($ColumnMode -eq "GUID") {
    # --- CSV + GUID column ---
    Write-Host ""
    Write-Host "Resolving Teams from GUID column..." -ForegroundColor Yellow
    Write-Host ""

    $SeenGroupIds = @{}
    $Values = $CsvData | ForEach-Object { $_.$ColumnName } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }

    for ($i = 0; $i -lt $Values.Count; $i++) {
        $gid = $Values[$i].Trim()
        Write-Host "$($i + 1) / $($Values.Count) GroupId: $gid" -ForegroundColor Cyan

        if ($SeenGroupIds.ContainsKey($gid)) {
            Write-Host "  Already queued - skipping duplicate" -ForegroundColor DarkGray
            continue
        }
        $SeenGroupIds[$gid] = $true

        try {
            $team = Get-Team -GroupId $gid -ErrorAction Stop
            $Teams += $team
            Write-Host "  Team: $($team.DisplayName)" -ForegroundColor Green
        } catch {
            Write-Host "  Get-Team failed: $($_.Exception.Message)" -ForegroundColor Red
            $SkippedRows += [PSCustomObject]@{
                Value  = $gid
                Reason = "Get-Team failed: $($_.Exception.Message)"
            }
        }
    }

} elseif ($ColumnMode -eq "URL") {
    # --- CSV + URL column ---
    Write-Host ""
    Write-Host "Resolving Teams from URL column via SPO..." -ForegroundColor Yellow
    Write-Host ""

    $SeenGroupIds = @{}
    $Values = $CsvData | ForEach-Object { $_.$ColumnName } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }

    for ($i = 0; $i -lt $Values.Count; $i++) {
        $SiteUrl = $Values[$i].Trim().TrimEnd("/")
        Write-Host "$($i + 1) / $($Values.Count) $SiteUrl" -ForegroundColor Cyan

        # Get GroupId from SPO
        try {
            $site = Get-SPOSite -Identity $SiteUrl -ErrorAction Stop
        } catch {
            Write-Host "  SPO site not found - skipping" -ForegroundColor Red
            $SkippedRows += [PSCustomObject]@{
                Value  = $SiteUrl
                Reason = "SPO site not found: $($_.Exception.Message)"
            }
            continue
        }

        $gid = $site.GroupId.ToString()
        if ($gid -eq $ZeroGuid) {
            $gid = $site.RelatedGroupId.ToString()
        }
        if ($gid -eq $ZeroGuid -or [string]::IsNullOrWhiteSpace($gid)) {
            Write-Host "  No valid GroupId - skipping" -ForegroundColor DarkYellow
            $SkippedRows += [PSCustomObject]@{
                Value  = $SiteUrl
                Reason = "No valid GroupId on SPO site"
            }
            continue
        }

        if ($SeenGroupIds.ContainsKey($gid)) {
            Write-Host "  GroupId $gid already queued - skipping duplicate" -ForegroundColor DarkGray
            continue
        }
        $SeenGroupIds[$gid] = $true

        # Resolve Team
        try {
            $team = Get-Team -GroupId $gid -ErrorAction Stop
            $Teams += $team
            Write-Host "  Team: $($team.DisplayName)" -ForegroundColor Green
        } catch {
            Write-Host "  Get-Team failed for GroupId $gid : $($_.Exception.Message)" -ForegroundColor Red
            $SkippedRows += [PSCustomObject]@{
                Value  = $SiteUrl
                Reason = "Get-Team failed: $($_.Exception.Message)"
            }
        }
    }
}

Write-Host ""
Write-Host "Teams to process: $($Teams.Count)" -ForegroundColor Green
if ($SkippedRows.Count -gt 0) {
    Write-Host "Skipped entries: $($SkippedRows.Count)" -ForegroundColor DarkYellow
}

# =================================================================#
# PROCESS EACH TEAM
# =================================================================#
Write-Host ""
Write-Host "Collecting membership and channels..." -ForegroundColor Yellow
Write-Host ""

$MembershipRows    = @()
$ChannelRows       = @()
$ChannelMemberRows = @()

for ($i = 0; $i -lt $Teams.Count; $i++) {
    $Team        = $Teams[$i]
    $TeamName    = $Team.DisplayName
    $TeamGroupId = $Team.GroupId
    Write-Host "$($i + 1) / $($Teams.Count) Processing: $TeamName" -ForegroundColor Cyan

    # --- Team Members & Owners ---
    try {
        $Users = Get-TeamUser -GroupId $TeamGroupId
        if (-not $IncludeGuests) {
            $Users = $Users | Where-Object { $_.Role -ne "Guest" }
        }
        foreach ($User in $Users) {
            $MembershipRows += [PSCustomObject]@{
                TeamName          = $TeamName
                GroupId           = $TeamGroupId
                DisplayName       = $User.Name
                UserPrincipalName = $User.User
                Role              = $User.Role
            }
        }
        $OwnerCount  = ($Users | Where-Object { $_.Role -eq "Owner" }).Count
        $MemberCount = ($Users | Where-Object { $_.Role -eq "Member" }).Count
        $GuestCount  = ($Users | Where-Object { $_.Role -eq "Guest" }).Count
        Write-Host "  Users - Owners: $OwnerCount, Members: $MemberCount, Guests: $GuestCount" -ForegroundColor DarkGray
    } catch {
        Write-Host "  Failed to retrieve members for: $TeamName" -ForegroundColor Red
    }

    # --- Channels (Private & Shared only) ---
    try {
        $Channels = Get-TeamChannel -GroupId $TeamGroupId
        $PrivateSharedChannels = $Channels | Where-Object { $_.MembershipType -eq "Private" -or $_.MembershipType -eq "Shared" }

        foreach ($Channel in $PrivateSharedChannels) {
            $ChannelRows += [PSCustomObject]@{
                TeamName       = $TeamName
                GroupId        = $TeamGroupId
                ChannelName    = $Channel.DisplayName
                Description    = $Channel.Description
                MembershipType = $Channel.MembershipType
            }

            # --- Channel Members ---
            try {
                $ChannelUsers = Get-TeamChannelUser -GroupId $TeamGroupId -DisplayName $Channel.DisplayName
                if (-not $IncludeGuests) {
                    $ChannelUsers = $ChannelUsers | Where-Object { $_.Role -ne "Guest" }
                }
                foreach ($CUser in $ChannelUsers) {
                    $ChannelMemberRows += [PSCustomObject]@{
                        TeamName          = $TeamName
                        GroupId           = $TeamGroupId
                        ChannelName       = $Channel.DisplayName
                        MembershipType    = $Channel.MembershipType
                        DisplayName       = $CUser.Name
                        UserPrincipalName = $CUser.User
                        Role              = $CUser.Role
                    }
                }
            } catch {
                Write-Host "    Failed to retrieve members for channel: $($Channel.DisplayName) - $($_.Exception.Message)" -ForegroundColor Red
            }
        }

        $StandardCount = ($Channels | Where-Object { $_.MembershipType -eq "Standard" }).Count
        $PrivateCount  = ($PrivateSharedChannels | Where-Object { $_.MembershipType -eq "Private" }).Count
        $SharedCount   = ($PrivateSharedChannels | Where-Object { $_.MembershipType -eq "Shared" }).Count
        Write-Host "  Channels - Standard: $StandardCount, Private: $PrivateCount, Shared: $SharedCount" -ForegroundColor DarkGray
    } catch {
        Write-Host "  Failed to retrieve channels for: $TeamName" -ForegroundColor Red
    }
}

# =================================================================#
# BUILD SUMMARY SHEET
# =================================================================#
$SummaryRows = @()
foreach ($Team in $Teams) {
    $gid          = $Team.GroupId
    $teamUsers    = $MembershipRows    | Where-Object { $_.GroupId -eq $gid }
    $teamChannels = $ChannelRows       | Where-Object { $_.GroupId -eq $gid }
    $SummaryRows += [PSCustomObject]@{
        TeamName        = $Team.DisplayName
        GroupId         = $gid
        Visibility      = $Team.Visibility
        TotalOwners     = ($teamUsers | Where-Object { $_.Role -eq "Owner" }).Count
        TotalMembers    = ($teamUsers | Where-Object { $_.Role -eq "Member" }).Count
        TotalGuests     = ($teamUsers | Where-Object { $_.Role -eq "Guest" }).Count
        PrivateChannels = ($teamChannels | Where-Object { $_.MembershipType -eq "Private" }).Count
        SharedChannels  = ($teamChannels | Where-Object { $_.MembershipType -eq "Shared" }).Count
    }
}

# =================================================================#
# EXPORT TO EXCEL
# =================================================================#
Write-Host ""
Write-Host "Exporting report to: $ExportPath" -ForegroundColor Yellow

if (Test-Path $ExportPath) { Remove-Item $ExportPath -Force }

$SummaryRows    | Export-Excel -Path $ExportPath -WorksheetName "Summary"         -AutoSize -TableName "Summary"
$MembershipRows | Export-Excel -Path $ExportPath -WorksheetName "Membership"      -AutoSize -TableName "Membership"
$ChannelRows    | Export-Excel -Path $ExportPath -WorksheetName "Channels"        -AutoSize -TableName "Channels"
if ($ChannelMemberRows.Count -gt 0) {
    $ChannelMemberRows | Export-Excel -Path $ExportPath -WorksheetName "Channel Members" -AutoSize -TableName "ChannelMembers"
}
if ($SkippedRows.Count -gt 0) {
    $SkippedRows | Export-Excel -Path $ExportPath -WorksheetName "Skipped" -AutoSize -TableName "Skipped"
}

Write-Host ""
Write-Host "========================================" -ForegroundColor Green
Write-Host "  Report saved: $ExportPath"              -ForegroundColor Green
Write-Host "  Teams processed: $($Teams.Count)"       -ForegroundColor Green
if ($SkippedRows.Count -gt 0) {
    Write-Host "  Skipped: $($SkippedRows.Count)"     -ForegroundColor Green
}
Write-Host "  Team membership rows: $($MembershipRows.Count)"     -ForegroundColor Green
Write-Host "  Private/Shared channels: $($ChannelRows.Count)"     -ForegroundColor Green
Write-Host "  Channel member rows: $($ChannelMemberRows.Count)"   -ForegroundColor Green
Write-Host "========================================" -ForegroundColor Green

# =================================================================#
# DISCONNECT
# =================================================================#
Disconnect-MicrosoftTeams -Confirm:$false
Write-Host "Disconnected from Microsoft Teams." -ForegroundColor Yellow
