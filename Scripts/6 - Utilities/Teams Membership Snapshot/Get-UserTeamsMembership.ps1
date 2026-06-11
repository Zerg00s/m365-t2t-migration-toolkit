<#
.SYNOPSIS
    Quick lookup of a user's current or historical Teams/Channel memberships.

.DESCRIPTION
    This script provides a quick way to look up a user's Teams and Channel memberships.
    It can query live data from Microsoft Graph or look up historical data from snapshots.

.PARAMETER UserUPN
    The User Principal Name of the user to look up.

.PARAMETER FromSnapshot
    Optional date to look up from historical snapshot (format: YYYY-MM-DD).
    If not specified, performs a live query.

.PARAMETER TenantId
    The Azure AD Tenant ID. Required for live queries.

.PARAMETER ClientId
    The Application (Client) ID of the Azure AD App Registration. Required for live queries.

.PARAMETER CertificateThumbprint
    The thumbprint of the certificate used for authentication. Required for live queries.

.PARAMETER SnapshotPath
    Path where snapshot files are stored. Defaults to ./Teams-Membership-Snapshots/

.PARAMETER ExportCsv
    Optional path to export results to CSV.

.EXAMPLE
    # Live query
    .\Get-UserTeamsMembership.ps1 -UserUPN "john.doe@contoso.com" -TenantId "xxx" -ClientId "xxx" -CertificateThumbprint "xxx"

.EXAMPLE
    # Historical lookup from snapshot
    .\Get-UserTeamsMembership.ps1 -UserUPN "john.doe@contoso.com" -FromSnapshot "2024-01-15"

.EXAMPLE
    # Export to CSV
    .\Get-UserTeamsMembership.ps1 -UserUPN "john.doe@contoso.com" -FromSnapshot "2024-01-15" -ExportCsv "C:\output.csv"

.NOTES
    For live queries, requires Azure AD App Permissions:
    - Team.ReadBasic.All
    - TeamMember.Read.All
    - Channel.ReadBasic.All
    - ChannelMember.Read.All
    - Group.Read.All
    - User.Read.All
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$UserUPN,

    [Parameter(Mandatory = $false)]
    [ValidatePattern("^\d{4}-\d{2}-\d{2}$")]
    [string]$FromSnapshot,

    [Parameter(Mandatory = $false)]
    [string]$TenantId,

    [Parameter(Mandatory = $false)]
    [string]$ClientId,

    [Parameter(Mandatory = $false)]
    [string]$CertificateThumbprint,

    [Parameter(Mandatory = $false)]
    [string]$SnapshotPath = (Join-Path $PSScriptRoot "Teams-Membership-Snapshots"),

    [Parameter(Mandatory = $false)]
    [string]$ExportCsv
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

# ============================================
# Historical Lookup from Snapshot
# ============================================
if ($FromSnapshot) {
    $SnapshotFile = Join-Path $SnapshotPath "$FromSnapshot-memberships.csv"

    if (-not (Test-Path $SnapshotFile)) {
        Write-Host "ERROR: Snapshot file not found: $SnapshotFile" -ForegroundColor Red
        Write-Host "`nAvailable snapshots:" -ForegroundColor Yellow
        if (Test-Path $SnapshotPath) {
            Get-ChildItem -Path $SnapshotPath -Filter "*-memberships.csv" | ForEach-Object {
                Write-Host "  - $($_.BaseName -replace '-memberships','')" -ForegroundColor Cyan
            }
        } else {
            Write-Host "  No snapshots found. Run Export-TeamsMembershipSnapshot.ps1 first." -ForegroundColor Gray
        }
        exit 1
    }

    Write-Host "`nLoading historical data from snapshot: $FromSnapshot" -ForegroundColor Cyan
    Write-Host "User: $UserUPN" -ForegroundColor Cyan
    Write-Host "" -ForegroundColor White

    $AllMemberships = Import-Csv -Path $SnapshotFile -Encoding UTF8
    $UserMemberships = $AllMemberships | Where-Object { $_.UserUPN -eq $UserUPN }

    if ($UserMemberships.Count -eq 0) {
        Write-Host "No memberships found for user '$UserUPN' in snapshot $FromSnapshot" -ForegroundColor Yellow
        exit 0
    }

    # Separate and display
    $TeamMemberships = $UserMemberships | Where-Object { [string]::IsNullOrEmpty($_.ChannelId) }
    $ChannelMemberships = $UserMemberships | Where-Object { -not [string]::IsNullOrEmpty($_.ChannelId) }

    # Group by Team for display
    Write-Host "========== Teams ($($TeamMemberships.Count)) ==========" -ForegroundColor Green
    foreach ($Team in $TeamMemberships) {
        $DynamicFlag = if ($Team.IsDynamicMembership -eq "True") { " [DYNAMIC]" } else { "" }
        Write-Host "  $($Team.TeamDisplayName)$DynamicFlag" -ForegroundColor White -NoNewline
        Write-Host " ($($Team.UserRole))" -ForegroundColor Gray
    }

    Write-Host "`n========== Channels ($($ChannelMemberships.Count)) ==========" -ForegroundColor Green
    $GroupedChannels = $ChannelMemberships | Group-Object TeamDisplayName
    foreach ($TeamGroup in $GroupedChannels) {
        Write-Host "  $($TeamGroup.Name)" -ForegroundColor Cyan
        foreach ($Channel in $TeamGroup.Group) {
            Write-Host "    └─ $($Channel.ChannelDisplayName)" -ForegroundColor White -NoNewline
            Write-Host " [$($Channel.ChannelType)]" -ForegroundColor DarkGray -NoNewline
            Write-Host " ($($Channel.UserRole))" -ForegroundColor Gray
        }
    }

    # Export if requested
    if ($ExportCsv) {
        $UserMemberships | Export-Csv -Path $ExportCsv -NoTypeInformation -Encoding UTF8
        Write-Host "`nExported to: $ExportCsv" -ForegroundColor Green
    }

    Write-Host "`n========== Summary ==========" -ForegroundColor Green
    Write-Host "Total Teams:    $($TeamMemberships.Count)" -ForegroundColor White
    Write-Host "Total Channels: $($ChannelMemberships.Count)" -ForegroundColor White
    Write-Host "Dynamic Teams:  $(($TeamMemberships | Where-Object { $_.IsDynamicMembership -eq 'True' }).Count)" -ForegroundColor Yellow
    Write-Host "=============================" -ForegroundColor Green

    exit 0
}

# ============================================
# Live Query
# ============================================
if (-not $TenantId -or -not $ClientId -or -not $CertificateThumbprint) {
    Write-Host "ERROR: For live queries, you must provide -TenantId, -ClientId, and -CertificateThumbprint" -ForegroundColor Red
    Write-Host "Or use -FromSnapshot to query historical data" -ForegroundColor Yellow
    exit 1
}

Ensure-ModuleInstalled -ModuleName "Microsoft.Graph.Authentication"
Ensure-ModuleInstalled -ModuleName "Microsoft.Graph.Teams"
Ensure-ModuleInstalled -ModuleName "Microsoft.Graph.Groups"
Ensure-ModuleInstalled -ModuleName "Microsoft.Graph.Users"

Write-Host "`nConnecting to Microsoft Graph..." -ForegroundColor Cyan

try {
    Connect-MgGraph -TenantId $TenantId -ClientId $ClientId -CertificateThumbprint $CertificateThumbprint -NoWelcome
    Write-Host "Successfully connected to Microsoft Graph" -ForegroundColor Green
} catch {
    Write-Host "Failed to connect to Microsoft Graph: $_" -ForegroundColor Red
    throw
}

$MembershipData = [System.Collections.Generic.List[PSCustomObject]]::new()

try {
    # Get user ID
    $User = Get-MgUser -Filter "userPrincipalName eq '$UserUPN'" -Property Id, UserPrincipalName, DisplayName
    if (-not $User) {
        Write-Host "ERROR: User '$UserUPN' not found" -ForegroundColor Red
        exit 1
    }

    Write-Host "`nQuerying live memberships for: $($User.DisplayName) ($UserUPN)" -ForegroundColor Cyan
    Write-Host "" -ForegroundColor White

    # Get all Teams the user is a member of
    # Using Graph to find groups where user is a member, then filter to Teams
    $UserGroups = Get-MgUserMemberOf -UserId $User.Id -All
    $UserTeamIds = $UserGroups | Where-Object {
        $_.AdditionalProperties["@odata.type"] -eq "#microsoft.graph.group" -and
        $_.AdditionalProperties["resourceProvisioningOptions"] -contains "Team"
    } | Select-Object -ExpandProperty Id

    Write-Host "========== Teams ($($UserTeamIds.Count)) ==========" -ForegroundColor Green

    foreach ($TeamId in $UserTeamIds) {
        try {
            # Get Team details
            $Team = Get-MgTeam -TeamId $TeamId -Property Id, DisplayName

            # Get Group details for dynamic membership check
            $Group = Get-MgGroup -GroupId $TeamId -Property Id, DisplayName, GroupTypes
            $IsDynamic = $Group.GroupTypes -contains "DynamicMembership"

            # Get user's role in the Team
            $TeamMember = Get-MgTeamMember -TeamId $TeamId -All | Where-Object {
                $_.AdditionalProperties["userId"] -eq $User.Id
            }

            $Role = "Member"
            if ($TeamMember.Roles -contains "owner") {
                $Role = "Owner"
            } elseif ($TeamMember.Roles -contains "guest") {
                $Role = "Guest"
            }

            $DynamicFlag = if ($IsDynamic) { " [DYNAMIC]" } else { "" }
            Write-Host "  $($Team.DisplayName)$DynamicFlag" -ForegroundColor White -NoNewline
            Write-Host " ($Role)" -ForegroundColor Gray

            $MembershipData.Add([PSCustomObject]@{
                SnapshotDate        = (Get-Date -Format "yyyy-MM-dd")
                TeamId              = $TeamId
                TeamDisplayName     = $Team.DisplayName
                IsDynamicMembership = $IsDynamic
                ChannelId           = ""
                ChannelDisplayName  = ""
                ChannelType         = ""
                UserUPN             = $UserUPN
                UserRole            = $Role
            })

            # Get Channels for this Team
            $Channels = Get-MgTeamChannel -TeamId $TeamId -All | Where-Object { $_.DisplayName -ne "General" }

            foreach ($Channel in $Channels) {
                try {
                    # Check if user is in this channel
                    $ChannelMember = Get-MgTeamChannelMember -TeamId $TeamId -ChannelId $Channel.Id -All | Where-Object {
                        $_.AdditionalProperties["userId"] -eq $User.Id
                    }

                    if ($ChannelMember) {
                        $ChannelRole = "Member"
                        if ($ChannelMember.Roles -contains "owner") {
                            $ChannelRole = "Owner"
                        }

                        $MembershipData.Add([PSCustomObject]@{
                            SnapshotDate        = (Get-Date -Format "yyyy-MM-dd")
                            TeamId              = $TeamId
                            TeamDisplayName     = $Team.DisplayName
                            IsDynamicMembership = $IsDynamic
                            ChannelId           = $Channel.Id
                            ChannelDisplayName  = $Channel.DisplayName
                            ChannelType         = $Channel.MembershipType
                            UserUPN             = $UserUPN
                            UserRole            = $ChannelRole
                        })
                    }
                } catch {
                    # Skip channels we can't access (private channels)
                }
            }

        } catch {
            Write-Host "  ERROR getting Team $TeamId : $_" -ForegroundColor Red
        }
    }

    # Display Channels
    $ChannelMemberships = $MembershipData | Where-Object { -not [string]::IsNullOrEmpty($_.ChannelId) }
    Write-Host "`n========== Channels ($($ChannelMemberships.Count)) ==========" -ForegroundColor Green

    $GroupedChannels = $ChannelMemberships | Group-Object TeamDisplayName
    foreach ($TeamGroup in $GroupedChannels) {
        Write-Host "  $($TeamGroup.Name)" -ForegroundColor Cyan
        foreach ($Channel in $TeamGroup.Group) {
            Write-Host "    └─ $($Channel.ChannelDisplayName)" -ForegroundColor White -NoNewline
            Write-Host " [$($Channel.ChannelType)]" -ForegroundColor DarkGray -NoNewline
            Write-Host " ($($Channel.UserRole))" -ForegroundColor Gray
        }
    }

    # Export if requested
    if ($ExportCsv) {
        $MembershipData | Export-Csv -Path $ExportCsv -NoTypeInformation -Encoding UTF8
        Write-Host "`nExported to: $ExportCsv" -ForegroundColor Green
    }

    # Summary
    $TeamCount = ($MembershipData | Where-Object { [string]::IsNullOrEmpty($_.ChannelId) }).Count
    $DynamicCount = ($MembershipData | Where-Object { [string]::IsNullOrEmpty($_.ChannelId) -and $_.IsDynamicMembership }).Count

    Write-Host "`n========== Summary ==========" -ForegroundColor Green
    Write-Host "Total Teams:    $TeamCount" -ForegroundColor White
    Write-Host "Total Channels: $($ChannelMemberships.Count)" -ForegroundColor White
    Write-Host "Dynamic Teams:  $DynamicCount" -ForegroundColor Yellow
    Write-Host "=============================" -ForegroundColor Green

} catch {
    Write-Host "Error: $_" -ForegroundColor Red
    throw
} finally {
    Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
}
