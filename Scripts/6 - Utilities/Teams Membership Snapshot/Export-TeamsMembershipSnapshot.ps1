<#
.SYNOPSIS
    Captures a daily snapshot of all Teams and Channel memberships organization-wide.

.DESCRIPTION
    This script exports all Teams memberships and Channel memberships for the entire organization.
    It uses Service Principal authentication with a certificate and stores snapshots locally
    with automatic 365-day retention cleanup.

.PARAMETER TenantId
    The Azure AD Tenant ID.

.PARAMETER ClientId
    The Application (Client) ID of the Azure AD App Registration.

.PARAMETER CertificateThumbprint
    The thumbprint of the certificate used for authentication.

.PARAMETER SnapshotPath
    Path to store snapshot files. Defaults to ./Teams-Membership-Snapshots/

.PARAMETER RetentionDays
    Number of days to retain snapshots. Defaults to 365.

.EXAMPLE
    .\Export-TeamsMembershipSnapshot.ps1 -TenantId "your-tenant-id" -ClientId "your-client-id" -CertificateThumbprint "ABC123..."

.NOTES
    Required Azure AD App Permissions (Application):
    - Team.ReadBasic.All
    - TeamMember.Read.All
    - Channel.ReadBasic.All
    - ChannelMember.Read.All
    - Group.Read.All (to detect dynamic membership)

    Requires admin consent for these permissions.
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$TenantId,

    [Parameter(Mandatory = $true)]
    [string]$ClientId,

    [Parameter(Mandatory = $true)]
    [string]$CertificateThumbprint,

    [Parameter(Mandatory = $false)]
    [string]$SnapshotPath = (Join-Path $PSScriptRoot "Teams-Membership-Snapshots"),

    [Parameter(Mandatory = $false)]
    [int]$RetentionDays = 365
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
Ensure-ModuleInstalled -ModuleName "Microsoft.Graph.Groups"

# ============================================
# Initialize
# ============================================
$SnapshotDate = Get-Date -Format "yyyy-MM-dd"
$SnapshotFile = Join-Path $SnapshotPath "$SnapshotDate-memberships.csv"
$LogFile = Join-Path $SnapshotPath "$SnapshotDate-export.log"

# Create snapshot directory if it doesn't exist
if (-not (Test-Path $SnapshotPath)) {
    New-Item -ItemType Directory -Path $SnapshotPath -Force | Out-Null
    Write-Host "Created snapshot directory: $SnapshotPath" -ForegroundColor Green
}

# ============================================
# Logging Function
# ============================================
function Write-Log {
    param(
        [string]$Message,
        [ValidateSet("INFO", "WARN", "ERROR")]
        [string]$Level = "INFO"
    )

    $Timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $LogMessage = "[$Timestamp] [$Level] $Message"

    switch ($Level) {
        "WARN"  { Write-Host $LogMessage -ForegroundColor Yellow }
        "ERROR" { Write-Host $LogMessage -ForegroundColor Red }
        default { Write-Host $LogMessage -ForegroundColor Cyan }
    }

    Add-Content -Path $LogFile -Value $LogMessage
}

# ============================================
# Authentication
# ============================================
Write-Log "Connecting to Microsoft Graph with Service Principal..."

try {
    Connect-MgGraph -TenantId $TenantId -ClientId $ClientId -CertificateThumbprint $CertificateThumbprint -NoWelcome
    Write-Log "Successfully connected to Microsoft Graph"
} catch {
    Write-Log "Failed to connect to Microsoft Graph: $_" -Level "ERROR"
    throw
}

# ============================================
# Main Export Logic
# ============================================
$MembershipData = [System.Collections.Generic.List[PSCustomObject]]::new()

try {
    # Get all Teams
    Write-Log "Retrieving all Teams..."
    $AllTeams = Get-MgGroup -Filter "resourceProvisioningOptions/Any(x:x eq 'Team')" -All -Property Id, DisplayName, GroupTypes
    Write-Log "Found $($AllTeams.Count) Teams"

    $TeamCount = 0
    foreach ($Team in $AllTeams) {
        $TeamCount++
        $ProgressPercent = [math]::Round(($TeamCount / $AllTeams.Count) * 100, 1)
        Write-Progress -Activity "Processing Teams" -Status "$TeamCount of $($AllTeams.Count): $($Team.DisplayName)" -PercentComplete $ProgressPercent

        $TeamId = $Team.Id
        $TeamDisplayName = $Team.DisplayName
        $IsDynamic = $Team.GroupTypes -contains "DynamicMembership"

        Write-Log "Processing Team: $TeamDisplayName (Dynamic: $IsDynamic)"

        # Get Team members
        try {
            $TeamMembers = Get-MgTeamMember -TeamId $TeamId -All

            foreach ($Member in $TeamMembers) {
                # Extract user information
                $UserUPN = $Member.AdditionalProperties["email"]
                if (-not $UserUPN) {
                    # Try to get UPN from user ID
                    $UserId = $Member.AdditionalProperties["userId"]
                    if ($UserId) {
                        try {
                            $User = Get-MgUser -UserId $UserId -Property UserPrincipalName -ErrorAction SilentlyContinue
                            $UserUPN = $User.UserPrincipalName
                        } catch {
                            $UserUPN = $UserId
                        }
                    }
                }

                # Determine role
                $Roles = $Member.Roles
                if ($Roles -contains "owner") {
                    $UserRole = "Owner"
                } elseif ($Roles -contains "guest") {
                    $UserRole = "Guest"
                } else {
                    $UserRole = "Member"
                }

                # Add Team-level membership (ChannelId = null for Team membership)
                $MembershipData.Add([PSCustomObject]@{
                    SnapshotDate      = $SnapshotDate
                    TeamId            = $TeamId
                    TeamDisplayName   = $TeamDisplayName
                    IsDynamicMembership = $IsDynamic
                    ChannelId         = ""
                    ChannelDisplayName = ""
                    ChannelType       = ""
                    UserUPN           = $UserUPN
                    UserRole          = $UserRole
                })
            }
        } catch {
            Write-Log "Failed to get members for Team '$TeamDisplayName': $_" -Level "WARN"
        }

        # Get Channels for this Team
        try {
            $Channels = Get-MgTeamChannel -TeamId $TeamId -All

            foreach ($Channel in $Channels) {
                $ChannelId = $Channel.Id
                $ChannelDisplayName = $Channel.DisplayName
                $ChannelType = $Channel.MembershipType

                # Skip General channel as it inherits Team membership
                if ($ChannelDisplayName -eq "General") {
                    continue
                }

                # Get Channel members
                try {
                    $ChannelMembers = Get-MgTeamChannelMember -TeamId $TeamId -ChannelId $ChannelId -All

                    foreach ($Member in $ChannelMembers) {
                        $UserUPN = $Member.AdditionalProperties["email"]
                        if (-not $UserUPN) {
                            $UserId = $Member.AdditionalProperties["userId"]
                            if ($UserId) {
                                try {
                                    $User = Get-MgUser -UserId $UserId -Property UserPrincipalName -ErrorAction SilentlyContinue
                                    $UserUPN = $User.UserPrincipalName
                                } catch {
                                    $UserUPN = $UserId
                                }
                            }
                        }

                        $Roles = $Member.Roles
                        if ($Roles -contains "owner") {
                            $UserRole = "Owner"
                        } elseif ($Roles -contains "guest") {
                            $UserRole = "Guest"
                        } else {
                            $UserRole = "Member"
                        }

                        $MembershipData.Add([PSCustomObject]@{
                            SnapshotDate      = $SnapshotDate
                            TeamId            = $TeamId
                            TeamDisplayName   = $TeamDisplayName
                            IsDynamicMembership = $IsDynamic
                            ChannelId         = $ChannelId
                            ChannelDisplayName = $ChannelDisplayName
                            ChannelType       = $ChannelType
                            UserUPN           = $UserUPN
                            UserRole          = $UserRole
                        })
                    }
                } catch {
                    if ($_.Exception.Message -match "403" -or $_.Exception.Message -match "Forbidden") {
                        Write-Log "Cannot access private channel '$ChannelDisplayName' in '$TeamDisplayName' - insufficient permissions" -Level "WARN"
                    } else {
                        Write-Log "Failed to get members for Channel '$ChannelDisplayName' in '$TeamDisplayName': $_" -Level "WARN"
                    }
                }
            }
        } catch {
            Write-Log "Failed to get channels for Team '$TeamDisplayName': $_" -Level "WARN"
        }
    }

    Write-Progress -Activity "Processing Teams" -Completed

    # Export to CSV
    Write-Log "Exporting $($MembershipData.Count) membership records to CSV..."
    $MembershipData | Export-Csv -Path $SnapshotFile -NoTypeInformation -Encoding UTF8
    Write-Log "Snapshot saved to: $SnapshotFile"

    # ============================================
    # Cleanup Old Snapshots
    # ============================================
    Write-Log "Cleaning up snapshots older than $RetentionDays days..."
    $CutoffDate = (Get-Date).AddDays(-$RetentionDays)
    $OldFiles = Get-ChildItem -Path $SnapshotPath -Filter "*-memberships.csv" | Where-Object {
        $_.LastWriteTime -lt $CutoffDate
    }

    foreach ($OldFile in $OldFiles) {
        try {
            Remove-Item -Path $OldFile.FullName -Force
            Write-Log "Deleted old snapshot: $($OldFile.Name)"

            # Also delete corresponding log file if exists
            $OldLogFile = $OldFile.FullName -replace "-memberships\.csv$", "-export.log"
            if (Test-Path $OldLogFile) {
                Remove-Item -Path $OldLogFile -Force
            }
        } catch {
            Write-Log "Failed to delete old snapshot $($OldFile.Name): $_" -Level "WARN"
        }
    }

    Write-Log "Export completed successfully. Total records: $($MembershipData.Count)"

} catch {
    Write-Log "Export failed: $_" -Level "ERROR"
    throw
} finally {
    # Disconnect from Microsoft Graph
    Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
    Write-Log "Disconnected from Microsoft Graph"
}

# ============================================
# Summary
# ============================================
Write-Host "`n========== Export Summary ==========" -ForegroundColor Green
Write-Host "Snapshot Date:     $SnapshotDate" -ForegroundColor White
Write-Host "Teams Processed:   $($AllTeams.Count)" -ForegroundColor White
Write-Host "Records Exported:  $($MembershipData.Count)" -ForegroundColor White
Write-Host "Snapshot File:     $SnapshotFile" -ForegroundColor White
Write-Host "Log File:          $LogFile" -ForegroundColor White
Write-Host "====================================" -ForegroundColor Green
