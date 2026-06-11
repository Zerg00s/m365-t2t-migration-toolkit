# =================================================================#
# Security Group Membership Report
# Connects to Microsoft Graph and generates a membership report
# of ALL Security Groups (mail-enabled or not).
# Uses Microsoft.Graph module.
# =================================================================#

# Install required modules if not already installed
if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Groups)) {
    Install-Module Microsoft.Graph.Groups -Scope CurrentUser -AllowClobber -Force
}
if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Users)) {
    Install-Module Microsoft.Graph.Users -Scope CurrentUser -AllowClobber -Force
}
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Install-Module ImportExcel -Scope CurrentUser -AllowClobber -Force
}
Import-Module Microsoft.Graph.Groups
Import-Module Microsoft.Graph.Users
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
Write-Host "  Security Group Membership Report"      -ForegroundColor Cyan
Write-Host "  (Microsoft Graph)"                      -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "Select report type:" -ForegroundColor Yellow
Write-Host "  1. All Security Groups in the tenant"
Write-Host "  2. Specific Groups from a CSV file (must contain a 'GroupId' or 'DisplayName' column)"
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
    $ReportName = "Security_Groups_Report_$(Get-Date -Format 'yyyy-MM-dd_HHmmss')"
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
    $CsvPath = Read-Host "Enter the full path to the CSV file"
    if (-not (Test-Path $CsvPath)) {
        Write-Host "CSV file not found: $CsvPath" -ForegroundColor Red
        exit 1
    }
    $CsvData = Import-Csv -Path $CsvPath
    if ($CsvData | Get-Member -Name "GroupId" -ErrorAction SilentlyContinue) {
        $GroupIds = $CsvData | Select-Object -ExpandProperty GroupId
    } elseif ($CsvData | Get-Member -Name "DisplayName" -ErrorAction SilentlyContinue) {
        $GroupIds = $CsvData | Select-Object -ExpandProperty DisplayName
    } else {
        Write-Host "CSV file must contain a 'GroupId' or 'DisplayName' column." -ForegroundColor Red
        exit 1
    }
    $GroupIds = $GroupIds | Where-Object { $_ }
    Write-Host "Loaded $($GroupIds.Count) Group identifiers from CSV." -ForegroundColor Green
}

# =================================================================#
# CONNECT TO MICROSOFT GRAPH
# =================================================================#
Write-Host ""
Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Yellow
Connect-MgGraph -Scopes "Group.Read.All","GroupMember.Read.All","User.Read.All" -NoWelcome

# =================================================================#
# GATHER GROUPS
# =================================================================#
if ($ReportType -eq "1") {
    Write-Host "Retrieving all Security Groups..." -ForegroundColor Yellow
    $Groups = Get-MgGroup -Filter "securityEnabled eq true and NOT groupTypes/any(g:g eq 'Unified')" -All -Property Id,DisplayName,Description,Mail,CreatedDateTime,SecurityEnabled,MailEnabled,GroupTypes
} else {
    Write-Host "Retrieving specified Groups..." -ForegroundColor Yellow
    $Groups = @()
    foreach ($gid in $GroupIds) {
        try {
            $g = Get-MgGroup -GroupId $gid -Property Id,DisplayName,Description,Mail,CreatedDateTime,SecurityEnabled,MailEnabled,GroupTypes -ErrorAction Stop
            $Groups += $g
        } catch {
            # Try by display name if not a GUID
            try {
                $found = Get-MgGroup -Filter "displayName eq '$gid' and securityEnabled eq true" -Property Id,DisplayName,Description,Mail,CreatedDateTime,SecurityEnabled,MailEnabled,GroupTypes -ErrorAction Stop
                if ($found) { $Groups += $found }
                else { Write-Host "  No security group found: $gid" -ForegroundColor Red }
            } catch {
                Write-Host "  Could not retrieve Group: $gid - $($_.Exception.Message)" -ForegroundColor Red
            }
        }
    }
}

Write-Host "Found $($Groups.Count) Security Groups to process." -ForegroundColor Green

# =================================================================#
# PROCESS EACH GROUP
# =================================================================#
$MembershipRows = @()
$SummaryRows = @()

for ($i = 0; $i -lt $Groups.Count; $i++) {
    $Group = $Groups[$i]
    $GroupName = $Group.DisplayName
    $GroupId = $Group.Id
    Write-Host "$($i + 1) / $($Groups.Count) Processing: $GroupName" -ForegroundColor Cyan

    # --- Group Owners ---
    $OwnerCount = 0
    try {
        $Owners = Get-MgGroupOwner -GroupId $GroupId -All
        foreach ($Owner in $Owners) {
            $OwnerUser = Get-MgUser -UserId $Owner.Id -Property DisplayName,UserPrincipalName,UserType -ErrorAction SilentlyContinue
            if (-not $OwnerUser) { continue }
            $IsGuest = $OwnerUser.UserType -eq "Guest"
            if (-not $IncludeGuests -and $IsGuest) { continue }
            $MembershipRows += [PSCustomObject]@{
                GroupName         = $GroupName
                GroupId           = $GroupId
                DisplayName       = $OwnerUser.DisplayName
                UserPrincipalName = $OwnerUser.UserPrincipalName
                UserType          = $OwnerUser.UserType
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
        $Members = Get-MgGroupMember -GroupId $GroupId -All
        foreach ($Member in $Members) {
            $MemberUser = Get-MgUser -UserId $Member.Id -Property DisplayName,UserPrincipalName,UserType -ErrorAction SilentlyContinue
            if (-not $MemberUser) { continue }
            $IsGuest = $MemberUser.UserType -eq "Guest"
            if (-not $IncludeGuests -and $IsGuest) { continue }
            $MembershipRows += [PSCustomObject]@{
                GroupName         = $GroupName
                GroupId           = $GroupId
                DisplayName       = $MemberUser.DisplayName
                UserPrincipalName = $MemberUser.UserPrincipalName
                UserType          = $MemberUser.UserType
                Role              = if ($IsGuest) { "Guest" } else { "Member" }
            }
            if ($IsGuest) { $GuestCount++ } else { $MemberCount++ }
        }
    } catch {
        Write-Host "  Failed to retrieve members: $($_.Exception.Message)" -ForegroundColor Red
    }

    Write-Host "  Owners: $OwnerCount, Members: $MemberCount, Guests: $GuestCount" -ForegroundColor DarkGray

    # --- Build summary row ---
    $SummaryRows += [PSCustomObject]@{
        GroupName       = $GroupName
        GroupId         = $GroupId
        Email           = $Group.Mail
        MailEnabled     = $Group.MailEnabled
        Description     = $Group.Description
        TotalOwners     = $OwnerCount
        TotalMembers    = $MemberCount
        TotalGuests     = $GuestCount
        CreatedDateTime = $Group.CreatedDateTime
    }
}

# =================================================================#
# EXPORT TO EXCEL
# =================================================================#
Write-Host ""
Write-Host "Exporting report to: $ExportPath" -ForegroundColor Yellow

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
Disconnect-MgGraph | Out-Null
Write-Host "Disconnected from Microsoft Graph." -ForegroundColor Yellow
