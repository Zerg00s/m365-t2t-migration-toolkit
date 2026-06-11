<#
.SYNOPSIS
    Exports AD security groups and their memberships to CSV files.

.DESCRIPTION
    Generates two CSV files:
    - SecurityGroups.csv: All security groups with member counts
    - GroupMemberships.csv: One row per member per group

.NOTES
    No parameters required - just run it.
    Requires: ActiveDirectory PowerShell module (RSAT)
#>

# Ensure Active Directory module is available
function Ensure-ADModule {
    # Try to import first
    if (Get-Module -ListAvailable -Name ActiveDirectory) {
        Import-Module ActiveDirectory -ErrorAction Stop
        return $true
    }

    Write-Host "ActiveDirectory module not found. Attempting to install..." -ForegroundColor Yellow

    # Check if running as admin (required for installation)
    $isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)

    if (-not $isAdmin) {
        Write-Host "Installation requires Administrator privileges." -ForegroundColor Red
        Write-Host "Please run PowerShell as Administrator and try again." -ForegroundColor Yellow
        return $false
    }

    # Detect OS type and install accordingly
    $os = Get-CimInstance -ClassName Win32_OperatingSystem
    $isServer = $os.ProductType -ne 1  # 1 = Workstation, 2 = DC, 3 = Server

    try {
        if ($isServer) {
            # Windows Server - use Install-WindowsFeature
            Write-Host "Detected Windows Server. Installing RSAT-AD-PowerShell..." -ForegroundColor Cyan
            $result = Install-WindowsFeature -Name RSAT-AD-PowerShell -ErrorAction Stop
            if ($result.Success) {
                Write-Host "Installation successful." -ForegroundColor Green
            }
        } else {
            # Windows 10/11 - use Add-WindowsCapability
            Write-Host "Detected Windows Client. Installing RSAT AD tools..." -ForegroundColor Cyan
            Add-WindowsCapability -Online -Name "Rsat.ActiveDirectory.DS-LDS.Tools~~~~0.0.1.0" -ErrorAction Stop
            Write-Host "Installation successful." -ForegroundColor Green
        }

        # Try importing again after install
        Import-Module ActiveDirectory -ErrorAction Stop
        return $true

    } catch {
        Write-Host "Failed to install: $_" -ForegroundColor Red
        Write-Host "`nManual installation options:" -ForegroundColor Yellow
        if ($isServer) {
            Write-Host "  Install-WindowsFeature RSAT-AD-PowerShell" -ForegroundColor Gray
        } else {
            Write-Host "  Settings > Apps > Optional Features > Add 'RSAT: Active Directory...'" -ForegroundColor Gray
            Write-Host "  Or: Add-WindowsCapability -Online -Name Rsat.ActiveDirectory.DS-LDS.Tools~~~~0.0.1.0" -ForegroundColor Gray
        }
        return $false
    }
}

if (-not (Ensure-ADModule)) {
    exit 1
}
Write-Host "Active Directory module loaded." -ForegroundColor Green

# Output directory = script location
$outputPath = Split-Path -Parent $MyInvocation.MyCommand.Definition
if ([string]::IsNullOrEmpty($outputPath)) { $outputPath = Get-Location }

$groupsFile = Join-Path $outputPath "SecurityGroups.csv"
$membersFile = Join-Path $outputPath "GroupMemberships.csv"

Write-Host "`nAD Groups & Memberships Export" -ForegroundColor Cyan
Write-Host "Output: $outputPath`n" -ForegroundColor Gray

# =============================================================================
# STEP 1: Get all security groups
# =============================================================================
Write-Host "Loading security groups..." -ForegroundColor Yellow
$groups = @(Get-ADGroup -Filter {GroupCategory -eq "Security"} -Properties Description, Created, Modified, ManagedBy)
$totalGroups = $groups.Count
Write-Host "Found $totalGroups security groups.`n" -ForegroundColor Green

# =============================================================================
# STEP 2: Process each group - collect members and build output
# =============================================================================
Write-Host "Processing group memberships..." -ForegroundColor Yellow

$groupRows = [System.Collections.ArrayList]::new()
$memberRows = [System.Collections.ArrayList]::new()

$processed = 0
$startTime = Get-Date

foreach ($group in $groups) {
    $processed++
    $pct = [int](($processed / $totalGroups) * 100)

    # Progress display
    if ($processed % 10 -eq 0 -or $processed -eq $totalGroups) {
        $elapsed = (Get-Date) - $startTime
        $rate = if ($elapsed.TotalSeconds -gt 0) { [Math]::Round($processed / $elapsed.TotalSeconds, 1) } else { 0 }
        Write-Progress -Activity "Processing Groups" -Status "$processed / $totalGroups ($pct%)" -PercentComplete $pct
        Write-Host "  $processed / $totalGroups - $($group.Name) [$rate grp/sec]" -ForegroundColor Gray
    }

    # Get direct members
    $members = @()
    try {
        $members = @(Get-ADGroupMember -Identity $group.DistinguishedName -ErrorAction SilentlyContinue)
    } catch {
        Write-Host "    Warning: Could not read members of '$($group.Name)'" -ForegroundColor DarkYellow
    }

    # Count member types
    $userCount = ($members | Where-Object { $_.objectClass -eq 'user' } | Measure-Object).Count
    $groupCount = ($members | Where-Object { $_.objectClass -eq 'group' } | Measure-Object).Count
    $otherCount = ($members | Where-Object { $_.objectClass -notin @('user','group') } | Measure-Object).Count

    # --- Group summary row ---
    [void]$groupRows.Add([PSCustomObject]@{
        GroupID           = $group.SamAccountName
        GroupName         = $group.Name
        GroupScope        = $group.GroupScope
        GroupCategory     = $group.GroupCategory
        Description       = $group.Description
        SID               = $group.SID.Value
        TotalMembers      = $members.Count
        UserMembers       = $userCount
        GroupMembers      = $groupCount
        OtherMembers      = $otherCount
        Created           = $group.Created
        Modified          = $group.Modified
        ManagedBy         = $group.ManagedBy
        DistinguishedName = $group.DistinguishedName
    })

    # --- Membership rows (one per member) ---
    if ($members.Count -eq 0) {
        # Empty group - still add a row
        [void]$memberRows.Add([PSCustomObject]@{
            GroupID            = $group.SamAccountName
            GroupName          = $group.Name
            GroupScope         = $group.GroupScope
            MemberID           = $null
            MemberName         = "[No Members]"
            MemberType         = $null
            DisplayName        = $null
            Title              = $null
            Department         = $null
            Email              = $null
            Enabled            = $null
            MemberDN           = $null
        })
    } else {
        foreach ($member in $members) {
            $displayName = $null
            $title = $null
            $department = $null
            $email = $null
            $enabled = $null

            # Get extra details for users
            if ($member.objectClass -eq 'user') {
                try {
                    $userDetails = Get-ADUser -Identity $member.DistinguishedName -Properties DisplayName, Title, Department, Mail, Enabled -ErrorAction SilentlyContinue
                    $displayName = $userDetails.DisplayName
                    $title = $userDetails.Title
                    $department = $userDetails.Department
                    $email = $userDetails.Mail
                    $enabled = $userDetails.Enabled
                } catch { }
            } elseif ($member.objectClass -eq 'group') {
                try {
                    $grpDetails = Get-ADGroup -Identity $member.DistinguishedName -Properties Description -ErrorAction SilentlyContinue
                    $displayName = $grpDetails.Description
                } catch { }
            }

            [void]$memberRows.Add([PSCustomObject]@{
                GroupID            = $group.SamAccountName
                GroupName          = $group.Name
                GroupScope         = $group.GroupScope
                MemberID           = $member.SamAccountName
                MemberName         = $member.Name
                MemberType         = $member.objectClass
                DisplayName        = $displayName
                Title              = $title
                Department         = $department
                Email              = $email
                Enabled            = $enabled
                MemberDN           = $member.DistinguishedName
            })
        }
    }
}

Write-Progress -Activity "Processing Groups" -Completed

# =============================================================================
# STEP 3: Export to CSV
# =============================================================================
Write-Host "`nExporting CSV files..." -ForegroundColor Yellow

$groupRows | Export-Csv -Path $groupsFile -NoTypeInformation -Encoding UTF8
Write-Host "  Groups: $groupsFile ($($groupRows.Count) rows)" -ForegroundColor Green

$memberRows | Export-Csv -Path $membersFile -NoTypeInformation -Encoding UTF8
Write-Host "  Members: $membersFile ($($memberRows.Count) rows)" -ForegroundColor Green

# =============================================================================
# Summary
# =============================================================================
$totalTime = (Get-Date) - $startTime
Write-Host "`n--- Complete ---" -ForegroundColor Cyan
Write-Host "Groups exported:     $($groupRows.Count)" -ForegroundColor White
Write-Host "Membership rows:     $($memberRows.Count)" -ForegroundColor White
Write-Host "Time elapsed:        $($totalTime.ToString('mm\:ss'))" -ForegroundColor White
Write-Host ""
