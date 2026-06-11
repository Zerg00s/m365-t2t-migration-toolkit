# Teams Membership Snapshot & Restore Solution

When users are disabled in Azure AD, Microsoft automatically removes them from all Teams and Channels. When re-enabled, Team memberships are restored with a delay of 24-48 hours. Private channel membership is not restored automatically at all. This solution captures daily organization-wide snapshots of Teams memberships and enables restoration when needed.

## Scripts Overview

| Script | Purpose |
|--------|---------|
| `Export-TeamsMembershipSnapshot.ps1` | Daily scheduled job to capture all Teams/Channel memberships |
| `Restore-UserTeamsMembership.ps1` | Restore a user's memberships from a specific snapshot |
| `Get-UserTeamsMembership.ps1` | Quick lookup of current or historical memberships |

## Prerequisites

### Azure AD App Registration

1. Create an Azure AD App Registration
2. Add the following **Application** permissions:
   - `Team.ReadBasic.All`
   - `TeamMember.ReadWrite.All`
   - `Channel.ReadBasic.All`
   - `ChannelMember.ReadWrite.All`
   - `Group.Read.All`
   - `User.Read.All`
3. Grant admin consent for these permissions
4. Create a certificate for authentication and upload the public key to the app registration

![alt text](image.png)

### Certificate Setup

```powershell
# Generate a self-signed certificate (run as Administrator)
$cert = New-SelfSignedCertificate -Subject "CN=TeamsSnapshot" `
    -CertStoreLocation "Cert:\CurrentUser\My" `
    -KeyExportPolicy Exportable `
    -KeySpec Signature `
    -KeyLength 2048 `
    -KeyAlgorithm RSA `
    -HashAlgorithm SHA256 `
    -NotAfter (Get-Date).AddYears(2)

# Export public key for Azure AD upload
Export-Certificate -Cert $cert -FilePath "TeamsSnapshot.cer"

# Note the thumbprint for script parameters
$cert.Thumbprint
```

Upload `TeamsSnapshot.cer` to your Azure AD App Registration under **Certificates & secrets**.

### Required PowerShell Modules

The scripts will auto-install these modules if missing:
- `Microsoft.Graph.Authentication`
- `Microsoft.Graph.Teams`
- `Microsoft.Graph.Groups`
- `Microsoft.Graph.Users`

## Usage

### 1. Daily Snapshot Export

Run manually or schedule:

```powershell
.\Export-TeamsMembershipSnapshot.ps1 `
    -TenantId "your-tenant-id" `
    -ClientId "your-client-id" `
    -CertificateThumbprint "your-cert-thumbprint"
```

**Parameters:**
| Parameter | Required | Description |
|-----------|----------|-------------|
| `-TenantId` | Yes | Azure AD Tenant ID |
| `-ClientId` | Yes | App Registration Client ID |
| `-CertificateThumbprint` | Yes | Certificate thumbprint |
| `-SnapshotPath` | No | Custom snapshot folder (default: `./Teams-Membership-Snapshots/`) |
| `-RetentionDays` | No | Days to keep snapshots (default: 365) |

**Output:** `./Teams-Membership-Snapshots/YYYY-MM-DD-memberships.csv`

### 2. Restore User Memberships

Restore a user's Teams/Channel memberships from a snapshot:

```powershell
# Preview changes first
.\Restore-UserTeamsMembership.ps1 `
    -UserUPN "john.doe@contoso.com" `
    -SnapshotDate "2024-01-15" `
    -TenantId "your-tenant-id" `
    -ClientId "your-client-id" `
    -CertificateThumbprint "your-cert-thumbprint" `
    -WhatIf

# Execute restore
.\Restore-UserTeamsMembership.ps1 `
    -UserUPN "john.doe@contoso.com" `
    -SnapshotDate "2024-01-15" `
    -TenantId "your-tenant-id" `
    -ClientId "your-client-id" `
    -CertificateThumbprint "your-cert-thumbprint"
```

**Parameters:**
| Parameter | Required | Description |
|-----------|----------|-------------|
| `-UserUPN` | Yes | User to restore |
| `-SnapshotDate` | Yes | Date to restore from (YYYY-MM-DD) |
| `-TenantId` | Yes | Azure AD Tenant ID |
| `-ClientId` | Yes | App Registration Client ID |
| `-CertificateThumbprint` | Yes | Certificate thumbprint |
| `-SkipDynamic` | No | Skip dynamic Teams (default: `$true`) |
| `-WhatIf` | No | Preview without changes |

### 3. Lookup User Memberships

**From snapshot (no authentication required):**
```powershell
.\Get-UserTeamsMembership.ps1 `
    -UserUPN "john.doe@contoso.com" `
    -FromSnapshot "2024-01-15"
```

**Live query:**
```powershell
.\Get-UserTeamsMembership.ps1 `
    -UserUPN "john.doe@contoso.com" `
    -TenantId "your-tenant-id" `
    -ClientId "your-client-id" `
    -CertificateThumbprint "your-cert-thumbprint"
```

**Export to CSV:**
```powershell
.\Get-UserTeamsMembership.ps1 `
    -UserUPN "john.doe@contoso.com" `
    -FromSnapshot "2024-01-15" `
    -ExportCsv "C:\output\user-memberships.csv"
```

## Scheduled Task Setup

To run the export daily:

```powershell
$Action = New-ScheduledTaskAction -Execute "pwsh.exe" -Argument @"
-NoProfile -ExecutionPolicy Bypass -File "C:\Scripts\Export-TeamsMembershipSnapshot.ps1" -TenantId "your-tenant-id" -ClientId "your-client-id" -CertificateThumbprint "your-thumbprint"
"@

$Trigger = New-ScheduledTaskTrigger -Daily -At "2:00AM"

$Principal = New-ScheduledTaskPrincipal -UserId "SYSTEM" -LogonType ServiceAccount -RunLevel Highest

Register-ScheduledTask -TaskName "Teams Membership Snapshot" -Action $Action -Trigger $Trigger -Principal $Principal
```

**Note:** Ensure the certificate is installed in the Local Machine store if running as SYSTEM.

## CSV Format

Snapshot files contain these columns:

| Column | Description |
|--------|-------------|
| `SnapshotDate` | Date of the snapshot |
| `TeamId` | Microsoft 365 Group/Team ID |
| `TeamDisplayName` | Team name |
| `IsDynamicMembership` | True if Team uses dynamic membership |
| `ChannelId` | Channel ID (empty for Team-level membership) |
| `ChannelDisplayName` | Channel name |
| `ChannelType` | standard, private, or shared |
| `UserUPN` | User Principal Name |
| `UserRole` | Owner, Member, or Guest |

## Dynamic Membership Handling

Teams with dynamic membership are identified via the `GroupTypes` property containing `DynamicMembership`.

**Behavior:**
- Dynamic Teams are flagged in the snapshot CSV
- During restore, dynamic Teams are **skipped by default** (`-SkipDynamic $true`)
- Users will auto-rejoin dynamic Teams if they still match the membership rules
- Use `-SkipDynamic $false` to force restore attempts (may fail if rules conflict)

## Folder Structure

```
Microsoft Teams Membership Snapshot/
├── Export-TeamsMembershipSnapshot.ps1
├── Restore-UserTeamsMembership.ps1
├── Get-UserTeamsMembership.ps1
├── README.md
└── Teams-Membership-Snapshots/
    ├── 2024-01-15-memberships.csv
    ├── 2024-01-15-export.log
    ├── 2024-01-16-memberships.csv
    └── restore-report_user_domain_com_2024-01-20_10-30-00.csv
```

## Troubleshooting

### Common Issues

**"Access denied" for private channels:**
- The service principal cannot access private channel memberships unless explicitly added
- These channels are logged as warnings during export
- Private channel memberships from before the user was disabled may not be fully captured

**"User not found" during restore:**
- Ensure the user account is enabled in Azure AD
- Verify the UPN hasn't changed

**Dynamic Team restore fails:**
- This is expected if the user no longer matches the dynamic membership rules
- Review the dynamic membership rule in Azure AD

### Logs

- Export logs: `./Teams-Membership-Snapshots/YYYY-MM-DD-export.log`
- Restore reports: `./Teams-Membership-Snapshots/restore-report_*.csv`

## Legacy Script

The file `Get Team Membership Snapshot For Specific User.ps1` is the original script and has been superseded by `Get-UserTeamsMembership.ps1`.
