# Teams Cross-Tenant Message Migration

Migrates channel messages from a source Microsoft Teams tenant to a destination tenant.

---

## Prerequisites

Install on the machine running this migration:

| Tool | Install command |
|------|----------------|
| Azure CLI | `winget install Microsoft.AzureCLI` |
| PowerShell 7 | `winget install Microsoft.PowerShell` |
| MicrosoftTeams PS module | `Install-Module MicrosoftTeams` (run in pwsh) |

---

## Overview

| Step | Script | Run as |
|------|--------|--------|
| 1 | `1-Setup-SourceTenant.bat` | Global Admin of **source** tenant |
| 2 | `2-Setup-TargetTenant.bat` | Global Admin of **target** tenant |
| 3 | `3-Setup-TeamsPolicy.ps1` | Teams Admin of **target** tenant |
| 4 | `4-Run-Migration.bat` | Any user with access to this machine |

---

## Step 1 — Source Tenant App Registration

1. Open `1-Setup-SourceTenant.bat` in Notepad and set `TENANT_ID` to your **source** tenant ID.
2. Double-click `1-Setup-SourceTenant.bat`.
3. Sign in with a **Global Admin** account for the source tenant when prompted.
4. When the script finishes, open Entra portal for the source tenant:
   - Azure Active Directory → App registrations → **TeamsMigration** → API permissions
   - Click **Grant admin consent**
5. The script saves output (Client ID, cert thumbprint) to `app-registration-output-source.txt`.

---

## Step 2 — Target Tenant App Registration

1. Open `2-Setup-TargetTenant.bat` in Notepad and set `TENANT_ID` to your **target** tenant ID.
2. Double-click `2-Setup-TargetTenant.bat`.
3. Sign in with a **Global Admin** account for the target tenant when prompted.
4. When the script finishes, open Entra portal for the target tenant:
   - Azure Active Directory → App registrations → **TeamsMigration** → API permissions
   - Click **Grant admin consent**
5. Output is saved to `app-registration-output-target.txt`.

---

## Step 3 — Teams Policy (Target Tenant)

Required so the app can post messages to channels.

Run in **PowerShell 7** (pwsh):

```powershell
.\3-Setup-TeamsPolicy.ps1 -ClientId <TargetClientId> -TenantId <TargetTenantId>
```

Use the Client ID from `app-registration-output-target.txt`.

> Policy propagation can take up to 30 minutes.

---

## Step 4 — Run the Migration

### 4a. Fill in TeamMapping.csv

Open `TeamMapping.csv` and add one row per team to migrate:

```
SourceTeamId,DestTeamId,TeamName
<source-team-guid>,<dest-team-guid>,My Team Name
```

To find Team IDs: Teams Admin Center → Teams → click a team → copy the Group ID from the URL.

### 4b. Configure 4-Run-Migration.bat

Open `4-Run-Migration.bat` in Notepad and fill in:

```bat
SOURCE_CLIENT_ID   — from app-registration-output-source.txt
SOURCE_TENANT_ID   — your source tenant ID
SOURCE_CERT_THUMBPRINT — from app-registration-output-source.txt
DEST_CLIENT_ID     — from app-registration-output-target.txt
DEST_TENANT_ID     — your target tenant ID
```

### 4c. Run

Double-click `4-Run-Migration.bat`.

- **Source tenant**: authenticates silently using the certificate (no prompt).
- **Target tenant**: prompts for interactive sign-in **once**.

Results are saved to the `MigrationReport\` folder (HTML + CSV report, log file).

---

## Re-running / Resuming

The script caches fetched messages in `MigrationCache\`. If the run is interrupted:

- Re-run with `MODE=All` — already-cached channels are skipped automatically.
- Or set `MODE=PostOnly` to skip the fetch phase entirely and re-post from cache.

To start completely fresh, delete the `MigrationCache\` folder before running.

---

## Pilot / Testing

To test on a subset of teams first, set in `4-Run-Migration.bat`:

```bat
set TEAM_LIMIT=1
```

To do a dry run (no messages posted):

```bat
set WHATIF=1
```
