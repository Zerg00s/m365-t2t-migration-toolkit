<#
.SYNOPSIS
    Restores a user's Teams and Channel memberships from a snapshot.

.DESCRIPTION
    This script restores a user's Teams and Channel memberships from a previously
    captured snapshot. It handles dynamic membership Teams appropriately and
    provides detailed reporting of restore operations.

.PARAMETER UserUPN
    The User Principal Name of the user to restore memberships for.

.PARAMETER SnapshotDate
    The date of the snapshot to restore from (format: YYYY-MM-DD).

.PARAMETER TenantId
    The Azure AD Tenant ID.

.PARAMETER ClientId
    The Application (Client) ID of the Azure AD App Registration.

.PARAMETER CertificateThumbprint
    The thumbprint of the certificate used for authentication.

.PARAMETER SnapshotPath
    Path where snapshot files are stored. Defaults to ./Teams-Membership-Snapshots/

.PARAMETER SkipDynamic
    Skip Teams with dynamic membership. Defaults to $true.

.PARAMETER WhatIf
    Preview changes without applying them.

.EXAMPLE
    .\Restore-UserTeamsMembership.ps1 -UserUPN "john.doe@contoso.com" -SnapshotDate "2024-01-15" -TenantId "xxx" -ClientId "xxx" -CertificateThumbprint "xxx"

.EXAMPLE
    .\Restore-UserTeamsMembership.ps1 -UserUPN "john.doe@contoso.com" -SnapshotDate "2024-01-15" -TenantId "xxx" -ClientId "xxx" -CertificateThumbprint "xxx" -WhatIf

.NOTES
    Required Azure AD App Permissions (Application):
    - Team.ReadBasic.All
    - TeamMember.ReadWrite.All
    - Channel.ReadBasic.All
    - ChannelMember.ReadWrite.All
    - Group.Read.All
    - User.Read.All
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory = $true)]
    [string]$UserUPN,

    [Parameter(Mandatory = $true)]
    [ValidatePattern("^\d{4}-\d{2}-\d{2}$")]
    [string]$SnapshotDate,

    [Parameter(Mandatory = $true)]
    [string]$TenantId,

    [Parameter(Mandatory = $true)]
    [string]$ClientId,

    [Parameter(Mandatory = $true)]
    [string]$CertificateThumbprint,

    [Parameter(Mandatory = $false)]
    [string]$SnapshotPath = (Join-Path $PSScriptRoot "Teams-Membership-Snapshots"),

    [Parameter(Mandatory = $false)]
    [bool]$SkipDynamic = $true
)

$ErrorActionPreference = "Stop"

# ============================================
# Module Check and Import
# ============================================
function Ensure-ModuleInstalled {
    param([string]$ModuleName)

    if (-not (Get-Module -ListAvailable -Name $ModuleName)) {
        Write-Host "Installing $ModuleName module..." -ForegroundColor Yellow
        Install-Module -Name $ModuleName -Force -AllowClobber -Scope CurrentUser
    }
    Import-Module $ModuleName -ErrorAction Stop
}

Ensure-ModuleInstalled -ModuleName "Microsoft.Graph.Authentication"
Ensure-ModuleInstalled -ModuleName "Microsoft.Graph.Teams"
Ensure-ModuleInstalled -ModuleName "Microsoft.Graph.Users"

# ============================================
# Initialize
# ============================================
$SnapshotFile = Join-Path $SnapshotPath "$SnapshotDate-memberships.csv"
$RestoreDate = Get-Date -Format "yyyy-MM-dd_HH-mm-ss"
$ReportFile = Join-Path $SnapshotPath "restore-report_$($UserUPN -replace '@','_')_$RestoreDate.csv"

# Results tracking
$RestoreResults = [System.Collections.Generic.List[PSCustomObject]]::new()

# ============================================
# Validate Snapshot File
# ============================================
if (-not (Test-Path $SnapshotFile)) {
    Write-Host "ERROR: Snapshot file not found: $SnapshotFile" -ForegroundColor Red
    Write-Host "`nAvailable snapshots:" -ForegroundColor Yellow
    Get-ChildItem -Path $SnapshotPath -Filter "*-memberships.csv" | ForEach-Object {
        Write-Host "  - $($_.BaseName -replace '-memberships','')" -ForegroundColor Cyan
    }
    exit 1
}

# ============================================
# Load and Filter Snapshot Data
# ============================================
Write-Host "`nLoading snapshot from $SnapshotDate..." -ForegroundColor Cyan
$AllMemberships = Import-Csv -Path $SnapshotFile -Encoding UTF8

# Filter to specified user
$UserMemberships = $AllMemberships | Where-Object { $_.UserUPN -eq $UserUPN }

if ($UserMemberships.Count -eq 0) {
    Write-Host "ERROR: No memberships found for user '$UserUPN' in snapshot $SnapshotDate" -ForegroundColor Red
    exit 1
}

Write-Host "Found $($UserMemberships.Count) membership records for $UserUPN" -ForegroundColor Green

# Separate Team memberships from Channel memberships
$TeamMemberships = $UserMemberships | Where-Object { [string]::IsNullOrEmpty($_.ChannelId) }
$ChannelMemberships = $UserMemberships | Where-Object { -not [string]::IsNullOrEmpty($_.ChannelId) }

Write-Host "  - Teams: $($TeamMemberships.Count)" -ForegroundColor White
Write-Host "  - Channels: $($ChannelMemberships.Count)" -ForegroundColor White

# ============================================
# Authentication
# ============================================
if (-not $WhatIfPreference) {
    Write-Host "`nConnecting to Microsoft Graph..." -ForegroundColor Cyan

    try {
        Connect-MgGraph -TenantId $TenantId -ClientId $ClientId -CertificateThumbprint $CertificateThumbprint -NoWelcome
        Write-Host "Successfully connected to Microsoft Graph" -ForegroundColor Green
    } catch {
        Write-Host "Failed to connect to Microsoft Graph: $_" -ForegroundColor Red
        throw
    }

    # Get the user's ID
    try {
        $TargetUser = Get-MgUser -Filter "userPrincipalName eq '$UserUPN'" -Property Id, UserPrincipalName, DisplayName
        if (-not $TargetUser) {
            Write-Host "ERROR: User '$UserUPN' not found in Azure AD" -ForegroundColor Red
            exit 1
        }
        $UserId = $TargetUser.Id
        Write-Host "Target user: $($TargetUser.DisplayName) ($UserUPN)" -ForegroundColor Green
    } catch {
        Write-Host "Failed to find user: $_" -ForegroundColor Red
        throw
    }
} else {
    Write-Host "`n========== WHATIF MODE - No changes will be made ==========" -ForegroundColor Yellow
}

# ============================================
# Restore Team Memberships
# ============================================
Write-Host "`n--- Restoring Team Memberships ---" -ForegroundColor Cyan

foreach ($Membership in $TeamMemberships) {
    $TeamId = $Membership.TeamId
    $TeamName = $Membership.TeamDisplayName
    $IsDynamic = $Membership.IsDynamicMembership -eq "True"
    $Role = $Membership.UserRole

    # Skip dynamic membership Teams if configured
    if ($SkipDynamic -and $IsDynamic) {
        Write-Host "SKIPPED: $TeamName - dynamic membership (user will auto-rejoin if eligible)" -ForegroundColor Yellow
        $RestoreResults.Add([PSCustomObject]@{
            Type       = "Team"
            Name       = $TeamName
            Role       = $Role
            Status     = "Skipped"
            Reason     = "Dynamic membership"
            Timestamp  = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
        })
        continue
    }

    if ($WhatIfPreference) {
        Write-Host "WHATIF: Would add $UserUPN to Team '$TeamName' as $Role" -ForegroundColor Magenta
        $RestoreResults.Add([PSCustomObject]@{
            Type       = "Team"
            Name       = $TeamName
            Role       = $Role
            Status     = "WhatIf"
            Reason     = "Preview mode"
            Timestamp  = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
        })
        continue
    }

    try {
        # Check if user is already a member
        $ExistingMember = Get-MgTeamMember -TeamId $TeamId -All | Where-Object {
            $_.AdditionalProperties["email"] -eq $UserUPN -or
            $_.AdditionalProperties["userId"] -eq $UserId
        }

        if ($ExistingMember) {
            Write-Host "ALREADY MEMBER: $TeamName" -ForegroundColor Gray
            $RestoreResults.Add([PSCustomObject]@{
                Type       = "Team"
                Name       = $TeamName
                Role       = $Role
                Status     = "AlreadyMember"
                Reason     = "User is already a member"
                Timestamp  = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
            })
            continue
        }

        # Prepare member body based on role
        $MemberBody = @{
            "@odata.type"     = "#microsoft.graph.aadUserConversationMember"
            "user@odata.bind" = "https://graph.microsoft.com/v1.0/users('$UserId')"
            "roles"           = @()
        }

        if ($Role -eq "Owner") {
            $MemberBody["roles"] = @("owner")
        }

        # Add user to Team
        New-MgTeamMember -TeamId $TeamId -BodyParameter $MemberBody | Out-Null
        Write-Host "SUCCESS: Added to '$TeamName' as $Role" -ForegroundColor Green
        $RestoreResults.Add([PSCustomObject]@{
            Type       = "Team"
            Name       = $TeamName
            Role       = $Role
            Status     = "Success"
            Reason     = ""
            Timestamp  = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
        })

    } catch {
        $ErrorMessage = $_.Exception.Message
        if ($ErrorMessage -match "already exists" -or $ErrorMessage -match "409") {
            Write-Host "ALREADY MEMBER: $TeamName" -ForegroundColor Gray
            $RestoreResults.Add([PSCustomObject]@{
                Type       = "Team"
                Name       = $TeamName
                Role       = $Role
                Status     = "AlreadyMember"
                Reason     = "User is already a member"
                Timestamp  = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
            })
        } else {
            Write-Host "FAILED: $TeamName - $ErrorMessage" -ForegroundColor Red
            $RestoreResults.Add([PSCustomObject]@{
                Type       = "Team"
                Name       = $TeamName
                Role       = $Role
                Status     = "Failed"
                Reason     = $ErrorMessage
                Timestamp  = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
            })
        }
    }
}

# ============================================
# Restore Channel Memberships
# ============================================
Write-Host "`n--- Restoring Channel Memberships ---" -ForegroundColor Cyan

foreach ($Membership in $ChannelMemberships) {
    $TeamId = $Membership.TeamId
    $TeamName = $Membership.TeamDisplayName
    $ChannelId = $Membership.ChannelId
    $ChannelName = $Membership.ChannelDisplayName
    $ChannelType = $Membership.ChannelType
    $IsDynamic = $Membership.IsDynamicMembership -eq "True"
    $Role = $Membership.UserRole

    $FullName = "$TeamName > $ChannelName"

    # Skip standard channels - membership is inherited from Team
    if ($ChannelType -eq "standard") {
        Write-Host "SKIPPED: $FullName - standard channel (inherits Team membership)" -ForegroundColor Gray
        continue
    }

    # Skip dynamic membership Teams if configured
    if ($SkipDynamic -and $IsDynamic) {
        Write-Host "SKIPPED: $FullName - dynamic membership Team" -ForegroundColor Yellow
        $RestoreResults.Add([PSCustomObject]@{
            Type       = "Channel"
            Name       = $FullName
            Role       = $Role
            Status     = "Skipped"
            Reason     = "Dynamic membership Team"
            Timestamp  = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
        })
        continue
    }

    if ($WhatIfPreference) {
        Write-Host "WHATIF: Would add $UserUPN to Channel '$FullName' as $Role" -ForegroundColor Magenta
        $RestoreResults.Add([PSCustomObject]@{
            Type       = "Channel"
            Name       = $FullName
            Role       = $Role
            Status     = "WhatIf"
            Reason     = "Preview mode"
            Timestamp  = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
        })
        continue
    }

    try {
        # Check if user is already a member
        $ExistingMember = Get-MgTeamChannelMember -TeamId $TeamId -ChannelId $ChannelId -All | Where-Object {
            $_.AdditionalProperties["email"] -eq $UserUPN -or
            $_.AdditionalProperties["userId"] -eq $UserId
        }

        if ($ExistingMember) {
            Write-Host "ALREADY MEMBER: $FullName" -ForegroundColor Gray
            $RestoreResults.Add([PSCustomObject]@{
                Type       = "Channel"
                Name       = $FullName
                Role       = $Role
                Status     = "AlreadyMember"
                Reason     = "User is already a member"
                Timestamp  = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
            })
            continue
        }

        # Prepare member body based on role
        $MemberBody = @{
            "@odata.type"     = "#microsoft.graph.aadUserConversationMember"
            "user@odata.bind" = "https://graph.microsoft.com/v1.0/users('$UserId')"
            "roles"           = @()
        }

        if ($Role -eq "Owner") {
            $MemberBody["roles"] = @("owner")
        }

        # Add user to Channel
        New-MgTeamChannelMember -TeamId $TeamId -ChannelId $ChannelId -BodyParameter $MemberBody | Out-Null
        Write-Host "SUCCESS: Added to '$FullName' as $Role" -ForegroundColor Green
        $RestoreResults.Add([PSCustomObject]@{
            Type       = "Channel"
            Name       = $FullName
            Role       = $Role
            Status     = "Success"
            Reason     = ""
            Timestamp  = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
        })

    } catch {
        $ErrorMessage = $_.Exception.Message
        if ($ErrorMessage -match "already exists" -or $ErrorMessage -match "409") {
            Write-Host "ALREADY MEMBER: $FullName" -ForegroundColor Gray
            $RestoreResults.Add([PSCustomObject]@{
                Type       = "Channel"
                Name       = $FullName
                Role       = $Role
                Status     = "AlreadyMember"
                Reason     = "User is already a member"
                Timestamp  = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
            })
        } else {
            Write-Host "FAILED: $FullName - $ErrorMessage" -ForegroundColor Red
            $RestoreResults.Add([PSCustomObject]@{
                Type       = "Channel"
                Name       = $FullName
                Role       = $Role
                Status     = "Failed"
                Reason     = $ErrorMessage
                Timestamp  = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
            })
        }
    }
}

# ============================================
# Disconnect and Generate Report
# ============================================
if (-not $WhatIfPreference) {
    Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
}

# Export restore report
if ($RestoreResults.Count -gt 0) {
    $RestoreResults | Export-Csv -Path $ReportFile -NoTypeInformation -Encoding UTF8
}

# ============================================
# Summary
# ============================================
$SuccessCount = ($RestoreResults | Where-Object { $_.Status -eq "Success" }).Count
$SkippedCount = ($RestoreResults | Where-Object { $_.Status -eq "Skipped" }).Count
$FailedCount = ($RestoreResults | Where-Object { $_.Status -eq "Failed" }).Count
$AlreadyMemberCount = ($RestoreResults | Where-Object { $_.Status -eq "AlreadyMember" }).Count
$WhatIfCount = ($RestoreResults | Where-Object { $_.Status -eq "WhatIf" }).Count

Write-Host "`n========== Restore Summary ==========" -ForegroundColor Green
Write-Host "User:              $UserUPN" -ForegroundColor White
Write-Host "Snapshot Date:     $SnapshotDate" -ForegroundColor White
Write-Host "Skip Dynamic:      $SkipDynamic" -ForegroundColor White
Write-Host "" -ForegroundColor White

if ($WhatIfPreference) {
    Write-Host "Mode:              WhatIf (Preview)" -ForegroundColor Yellow
    Write-Host "Would Restore:     $WhatIfCount" -ForegroundColor Magenta
} else {
    Write-Host "Successful:        $SuccessCount" -ForegroundColor Green
    Write-Host "Already Member:    $AlreadyMemberCount" -ForegroundColor Gray
    Write-Host "Skipped:           $SkippedCount" -ForegroundColor Yellow
    Write-Host "Failed:            $FailedCount" -ForegroundColor Red
    Write-Host "" -ForegroundColor White
    Write-Host "Report File:       $ReportFile" -ForegroundColor White
}
Write-Host "=====================================" -ForegroundColor Green
