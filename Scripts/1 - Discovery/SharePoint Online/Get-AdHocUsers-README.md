# Ad Hoc Users Detection Script

## Purpose

Identifies external users who have SharePoint/OneDrive access but are **not registered** in Entra ID (Ad Hoc users).

## Prerequisites

### 1. Export External Users from ShareGate

- Open ShareGate Desktop
- Go to **Reports** → **External Users**
- Export as Excel file
- Save as `External user report.xlsx` in `.\Reports\` folder

### 2. Export Users from Entra ID

- Go to [Azure Portal](https://portal.azure.com) → **Entra ID** → **Users**
- Click **Download users** → **Download users as CSV**
- Save as `Entra ID Users.csv` in `.\Reports\` folder

## Usage

```powershell
# Run with default file paths
.\Get-AdHocUsers-Simple.ps1

# Or specify custom paths
.\Get-AdHocUsers-Simple.ps1 `
    -EntraIDUsersPath ".\Reports\Entra ID Users.csv" `
    -SharePointExternalUsersPath ".\Reports\External user report.xlsx" `
    -OutputPath ".\Reports\Ad Hoc Users Report.xlsx"
```

## Output

Creates `Ad Hoc Users Report.xlsx` with:

- **Summary** - Overview statistics
- **Ad Hoc Users** - Users needing Entra ID registration
- **Ad Hoc Domains** - External domains breakdown
- **Matched Users** - Users properly registered in both systems
- **Sites with Ad Hoc Users** - SharePoint sites affected

## What Are Ad Hoc Users?

External users who:

- ✅ Have SharePoint/OneDrive access
- ❌ Are NOT in your Entra ID as guest users
- ⚠️ Pose a security/compliance risk

## Actions Required

If Ad Hoc users are found:

1. Review the list in the Excel report
2. Either:
   - **Add them to Entra ID** as guest users
   - **Remove their SharePoint access** if no longer needed