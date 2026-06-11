# M365 Groups and SharePoint Renaming Scripts

This folder contains PowerShell scripts for batch renaming Microsoft 365 Groups and SharePoint sites by adding a prefix.

## Scripts Overview

1. **Rename M365 Group Display Names.ps1** - Adds a prefix to M365 Group display names
2. **Rename M365 Group Mailbox.ps1** - Adds a prefix to M365 Group email addresses
3. **Rename SharePoint Sites.ps1** - Adds a prefix to SharePoint site titles

## Prerequisites

- PowerShell 5.1 or higher
- Required PowerShell modules (auto-installed if missing):
  - ExchangeOnlineManagement (for M365 Groups scripts)
  - Microsoft.Online.SharePoint.PowerShell (for SharePoint script)
- Global Admin or Exchange Admin permissions
- Input files:
  - `GroupNames.txt` - List of M365 Group names (one per line)
  - `SharePoint Site URLs.txt` - List of SharePoint site URLs (one per line)

## Script Details

### 1. Rename M365 Group Display Names.ps1

**Purpose:** Renames M365 Group display names by adding a prefix (e.g., "HI-")

**How to run:**
1. Update the variables at the top of the script:
   - `$Prefix` - The prefix to add (default: "HI-")
   - `$AdminAccountUPN` - Your admin account email
2. Create/update `GroupNames.txt` with group names to rename
3. Run: `.\Rename M365 Group Display Names.ps1`

**What it does:**
- Connects to Exchange Online
- Reads group names from the text file
- Skips groups already having the prefix
- Renames group display names

### 2. Rename M365 Group Mailbox.ps1

**Purpose:** Updates M365 Group primary email addresses by adding a prefix

**How to run:**
1. Update the variables at the top of the script:
   - `$Prefix` - The prefix to add (default: "HI-")
   - `$AdminAccountUPN` - Your admin account email
2. Use the same `GroupNames.txt` file
3. Run: `.\Rename M365 Group Mailbox.ps1`

**What it does:**
- Connects to Exchange Online
- Reads group names from the text file
- Updates primary SMTP addresses (e.g., `teamname@domain.com` → `HI-teamname@domain.com`)
- Skips groups already having the prefix in their email

### 3. Rename SharePoint Sites.ps1

**Purpose:** Renames SharePoint site titles by adding a prefix

**How to run:**
1. Update the variables at the top of the script:
   - `$Prefix` - The prefix to add (default: "HI-")
   - `$AdminAccountUPN` - Your admin account email
   - `$SharePointAdminUrl` - Your SharePoint admin center URL
2. Create/update `SharePoint Site URLs.txt` with site URLs to rename
3. Run: `.\Rename SharePoint Sites.ps1`

**What it does:**
- Connects to SharePoint Online
- Reads site URLs from the text file
- Renames site titles only (not URLs)
- Skips sites already having the prefix

## ⚠️ Important Warnings

### Mailbox Renaming Caution
**BE EXTREMELY CAREFUL** when renaming M365 Group mailboxes (email addresses):
- Email addresses are used by users and applications
- Changing them can break:
  - Email delivery to the group
  - Calendar invitations
  - Teams meeting links
  - Automated workflows
  - Email integrations
- Old email addresses become aliases, but some systems may not handle this well

### Safer Options
Renaming display names and SharePoint site titles is much safer:
- These are cosmetic changes only
- They don't affect functionality
- Users can still access resources the same way
- No impact on email delivery or integrations

## SharePoint URL Changes - Not Included

**Note:** There is no script provided for changing SharePoint site URLs. While this can be done if needed, it is **NOT RECOMMENDED** because:
- Changing URLs breaks all existing document links
- Bookmarks and saved links will no longer work
- Embedded links in emails, documents, and other systems will fail
- It can disrupt workflows and integrations
- Users will lose access until they update their bookmarks

If URL changes are absolutely necessary, they should be done manually on a case-by-case basis with proper planning and communication.

## Recommendations

1. **Test First:** Always test with a small subset of groups/sites
2. **Backup:** Document original names before making changes
3. **Timing:** Run during low-usage periods
4. **Order:** If renaming both groups and sites, do groups first
5. **Mailbox Warning:** Only rename mailboxes if absolutely necessary and after thorough testing

## Troubleshooting

- **Access Denied:** Ensure you have proper admin permissions
- **Module Not Found:** Scripts will auto-install required modules
- **Group/Site Not Found:** Check spelling in input files
- **Already Has Prefix:** Script will skip these automatically