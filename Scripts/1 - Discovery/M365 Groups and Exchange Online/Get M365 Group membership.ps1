# =================================================================#
# M365 Group Membership & Mailbox Report
# Connects to Exchange Online and generates a full report of
# M365 Groups, Owners, Members, and mailbox statistics.
# Uses ExchangeOnlineManagement module.
# =================================================================#

# Install required modules if not already installed
if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
    Install-Module ExchangeOnlineManagement -Scope CurrentUser -AllowClobber -Force
}
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Install-Module ImportExcel -Scope CurrentUser -AllowClobber -Force
}
Import-Module ExchangeOnlineManagement
Import-Module ImportExcel

# =================================================================#
# REPORT OUTPUT FOLDER
# =================================================================#
$ReportFolder = Join-Path $PSScriptRoot "Group Membership Reports"
if (-not (Test-Path $ReportFolder)) {
    New-Item -ItemType Directory -Path $ReportFolder | Out-Null
    Write-Host "Created folder: $ReportFolder" -ForegroundColor Green
}

# =================================================================#
# PROMPT: REPORT TYPE
# =================================================================#
Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  M365 Group Membership Report"          -ForegroundColor Cyan
Write-Host "  (ExchangeOnlineManagement)"             -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "Select report type:" -ForegroundColor Yellow
Write-Host "  1. All M365 Groups (Unified Groups) in the tenant"
Write-Host "  2. Specific Groups from a CSV file (must contain an 'ExternalDirectoryObjectId' or 'GroupId' column)"
Write-Host ""

do {
    $ReportType = Read-Host "Enter 1 or 2"
} while ($ReportType -ne "1" -and $ReportType -ne "2")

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
} while ($IncludeGuests -ne "Y" -and $IncludeGuests -ne "y" -and $IncludeGuests -ne "N" -and $IncludeGuests -ne "n")
$IncludeGuests = $IncludeGuests.ToUpper() -eq "Y"

if ($IncludeGuests) {
    Write-Host "Guest users will be INCLUDED in the report." -ForegroundColor Green
} else {
    Write-Host "Guest users will be EXCLUDED from the report." -ForegroundColor Yellow
}

# =================================================================#
# PROMPT: REPORT NAME
# =================================================================#
Write-Host ""
$ReportName = Read-Host "Enter a name for this report (without extension)"
if ([string]::IsNullOrWhiteSpace($ReportName)) {
    $ReportName = "M365_Groups_Report_$(Get-Date -Format 'yyyy-MM-dd_HHmmss')"
}
$ReportName = [System.IO.Path]::GetFileNameWithoutExtension($ReportName)
$ExportPath = Join-Path $ReportFolder "$ReportName.xlsx"
Write-Host "Report will be saved to: $ExportPath" -ForegroundColor Green

# =================================================================#
# PROMPT: CSV PATH (if report type 2)
# =================================================================#
$GroupIds = @()

if ($ReportType -eq "2") {
    Write-Host ""
    $CsvPath = Read-Host "Enter the full path to the CSV file containing GroupId column"
    if (-not (Test-Path $CsvPath)) {
        Write-Host "CSV file not found: $CsvPath" -ForegroundColor Red
        exit 1
    }
    $CsvData = Import-Csv -Path $CsvPath
    # Support both column names
    if ($CsvData | Get-Member -Name "ExternalDirectoryObjectId" -ErrorAction SilentlyContinue) {
        $GroupIds = $CsvData | Select-Object -ExpandProperty ExternalDirectoryObjectId
    } elseif ($CsvData | Get-Member -Name "GroupId" -ErrorAction SilentlyContinue) {
        $GroupIds = $CsvData | Select-Object -ExpandProperty GroupId
    } else {
        Write-Host "CSV file must contain an 'ExternalDirectoryObjectId' or 'GroupId' column." -ForegroundColor Red
        exit 1
    }
    # Filter out empty/null GUIDs
    $GroupIds = $GroupIds | Where-Object { $_ -and $_ -ne "00000000-0000-0000-0000-000000000000" }
    Write-Host "Loaded $($GroupIds.Count) Group IDs from CSV." -ForegroundColor Green
}

# =================================================================#
# CONNECT TO EXCHANGE ONLINE
# =================================================================#
Write-Host ""
Write-Host "Connecting to Exchange Online..." -ForegroundColor Yellow
Connect-ExchangeOnline -ShowBanner:$false

# =================================================================#
# GATHER GROUPS
# =================================================================#
if ($ReportType -eq "1") {
    Write-Host "Retrieving all Unified Groups..." -ForegroundColor Yellow
    $Groups = Get-UnifiedGroup -ResultSize Unlimited
} else {
    Write-Host "Retrieving specified Groups..." -ForegroundColor Yellow
    $Groups = @()
    foreach ($gid in $GroupIds) {
        try {
            $g = Get-UnifiedGroup -Identity $gid -ErrorAction Stop
            $Groups += $g
        } catch {
            Write-Host "  Could not retrieve Group: $gid - $($_.Exception.Message)" -ForegroundColor Red
        }
    }
}

Write-Host "Found $($Groups.Count) M365 Groups to process." -ForegroundColor Green

# =================================================================#
# PROCESS EACH GROUP
# =================================================================#
$MembershipRows = @()
$SummaryRows = @()

for ($i = 0; $i -lt $Groups.Count; $i++) {
    $Group = $Groups[$i]
    $GroupName = $Group.DisplayName
    $GroupId = $Group.ExternalDirectoryObjectId
    Write-Host "$($i + 1) / $($Groups.Count) Processing: $GroupName" -ForegroundColor Cyan

    # --- Group Owners ---
    $OwnerCount = 0
    try {
        $Owners = Get-UnifiedGroupLinks -Identity $GroupId -LinkType Owners -ResultSize Unlimited
        foreach ($Owner in $Owners) {
            if (-not $IncludeGuests -and $Owner.PrimarySmtpAddress -match "#EXT#") { continue }
            $MembershipRows += [PSCustomObject]@{
                GroupName         = $GroupName
                GroupId           = $GroupId
                DisplayName       = $Owner.DisplayName
                UserPrincipalName = $Owner.PrimarySmtpAddress
                Role              = "Owner"
            }
            $OwnerCount++
        }
    } catch {
        Write-Host "  Failed to retrieve owners: $($_.Exception.Message)" -ForegroundColor Red
    }

    # --- Group Members ---
    $MemberCount = 0
    $GuestCount = 0
    try {
        $Members = Get-UnifiedGroupLinks -Identity $GroupId -LinkType Members -ResultSize Unlimited
        foreach ($Member in $Members) {
            $IsGuest = $Member.PrimarySmtpAddress -match "#EXT#"
            if (-not $IncludeGuests -and $IsGuest) { continue }
            $MembershipRows += [PSCustomObject]@{
                GroupName         = $GroupName
                GroupId           = $GroupId
                DisplayName       = $Member.DisplayName
                UserPrincipalName = $Member.PrimarySmtpAddress
                Role              = if ($IsGuest) { "Guest" } else { "Member" }
            }
            if ($IsGuest) { $GuestCount++ } else { $MemberCount++ }
        }
    } catch {
        Write-Host "  Failed to retrieve members: $($_.Exception.Message)" -ForegroundColor Red
    }

    Write-Host "  Owners: $OwnerCount, Members: $MemberCount, Guests: $GuestCount" -ForegroundColor DarkGray

    # --- Build summary row with mailbox stats ---
    $MailboxSize = ""
    $MailboxItems = ""
    try {
        $Stats = Get-MailboxStatistics -Identity $GroupId -ErrorAction Stop
        $MailboxSize = $Stats.TotalItemSize.ToString()
        $MailboxItems = $Stats.ItemCount
    } catch {
        # Some groups may not have a mailbox or stats may not be available
        $MailboxSize = "N/A"
        $MailboxItems = "N/A"
    }

    $SummaryRows += [PSCustomObject]@{
        GroupName       = $GroupName
        GroupId         = $GroupId
        Email           = $Group.PrimarySmtpAddress
        Visibility      = $Group.AccessType
        Description     = $Group.Notes
        TotalOwners     = $OwnerCount
        TotalMembers    = $MemberCount
        TotalGuests     = $GuestCount
        MailboxSize     = $MailboxSize
        MailboxItems    = $MailboxItems
        WhenCreated     = $Group.WhenCreated
        LastActivity    = $Group.WhenChanged
    }
}

# =================================================================#
# EXPORT TO EXCEL
# =================================================================#
Write-Host ""
Write-Host "Exporting report to: $ExportPath" -ForegroundColor Yellow

# Remove existing file to avoid appending to stale data
if (Test-Path $ExportPath) { Remove-Item $ExportPath -Force }

$SummaryRows    | Export-Excel -Path $ExportPath -WorksheetName "Summary"    -AutoSize -TableName "Summary"
$MembershipRows | Export-Excel -Path $ExportPath -WorksheetName "Membership" -AutoSize -TableName "Membership"

Write-Host ""
Write-Host "========================================" -ForegroundColor Green
Write-Host "  Report saved: $ExportPath" -ForegroundColor Green
Write-Host "  Groups processed: $($Groups.Count)" -ForegroundColor Green
Write-Host "  Total membership rows: $($MembershipRows.Count)" -ForegroundColor Green
Write-Host "========================================" -ForegroundColor Green

# Disconnect
Disconnect-ExchangeOnline -Confirm:$false
Write-Host "Disconnected from Exchange Online." -ForegroundColor Yellow
