# Discovery SOP: SharePoint, Teams, OneDrive, Power Platform, Entra ID

Discovery answers three questions: what exists at the source, what already exists at the target (conflicts), and what will not survive the migration. Run discovery against both tenants. All referenced scripts are in `Scripts/1 - Discovery/`.

## Kickoff Sessions

Run these sessions before touching data. Durations are typical for a mid-size tenant.

| Session | Duration | Purpose |
|---|---|---|
| 1. Remote access validation | 1.5-2 h | Accounts, licenses, MFA, admin roles, VM/VPN access, software install permissions |
| 2. Technical validation | 1-1.5 h | Test ShareGate migration, confirm migration accounts, bandwidth and throttling checks |
| 3. Discovery workshop | 1-1.5 h | Review inventories, migration approach, tool limitations, test migration planning |
| 4. Design workshop | 1-1.5 h | Sharing policies, tenant settings, naming conventions, version history strategy |
| 5. Design review | 1-1.5 h | Finalize design decisions |

Validate in session 1 that admin roles are granted (Global Reader, SharePoint Administrator, Teams Administrator, Compliance Administrator) and that the SharePoint and Teams admin roles are permanent rather than PIM-activated.

## Per-Workload Discovery

### SharePoint Online
- `Get Sites.ps1` and `Get Sites Advanced.ps1` produce the master site inventory with storage, template, and created dates. Run against both tenants; the created-date column is later used for source-to-target mapping.
- `Get-AllDocumentLibraryFiles.ps1` reports every document for count validation.
- `Get File Versions Report.ps1` sizes the version history, which drives the decision on how many versions to migrate.
- `Get all home pages.ps1` and `Get Lists with Customized InfoPath Forms.ps1` find legacy default.aspx pages and InfoPath, which do not migrate (see SOP 09).
- `Find-BrokenInheritance.ps1` and `Get-AdHocUsers-Simple.ps1` surface permission complexity.

### Teams
- `Get All Teams.ps1`, `Get Teams Channels and Tabs.ps1`, `Get All Team and Channel Members.ps1` build the Teams inventory.
- `Get Shared Team Channels.ps1` matters because shared channels cannot be migrated by tools and must be re-created (`Scripts/2 - Staging and Provisioning/Create Shared Team Channels.ps1`).
- `Get Teams Membership and Channel Report.ps1` is the baseline for post-migration membership QC.
- `Get-TeamsMailboxes.ps1` finds Teams with used mailboxes. Those mailboxes carry real mail and must be included in the Exchange migration scope.

### OneDrive
- `Get all OneDrive sites.ps1` and `0_Collect-All-OneDrive-Sites-To-Excel.ps1` enumerate OneDrive sites with sizes.
- `01_Collect_ItemCount for OneDrives.ps1` captures item counts for QC.
- Identify orphaned OneDrive sites (owner disabled or unlicensed). These cannot be migrated normally; see the orphaned-folder-container scripts in staging.

### M365 Groups and Exchange Online
- `Find All MS 365 Groups.ps1` and the Graph-based member export build the group inventory. The Graph module variant is the reliable one; Exchange-module member enumeration is broken on many tenants.
- `Get-M365GroupMailboxesDetailed.ps1` finds group mailboxes with content.
- Inventory shared mailboxes, distribution lists, mail contacts, and approved-senders lists separately through Exchange Online PowerShell.

### Power Platform and Power BI
- `Get Power Apps and Flows.ps1`, `Get Apps - Advanced.ps1`, `Get Flows - Advanced.ps1` inventory canvas apps and cloud flows, including owners and connections.
- `Get DLP Policies and Environment Connections.ps1` captures DLP posture, which must be replicated at the target.
- `GetPowerBIReportScriptRestAPI_V3.ps1` and the Dataflows variant inventory workspaces, reports, and dataflows.
- The pac CLI scripts (`Tenant-pac-cli.ps1` and related) capture environments, model-driven apps, and Power Pages.

### Entra ID and Active Directory
- `Export-ADUsers.ps1` and `Export-ADGroupsAndMembers.ps1` export on-prem identities and nested group membership.
- `ADDS_Inventory_V2.ps1` (community tool by Carl Webster) produces a full AD forest report.
- `M365Discovery.ps1` (in Tenant Settings) is the broad sweep: mailboxes, OneDrive, SharePoint, Teams, DLs, contacts, guests, MFA state, licenses, and devices in one run.

### File Shares (when file servers are also in scope)
- `Scan-File-Shares.ps1` and `Get Stats On Network Drives - Optimized for Performance.ps1` size the shares.
- `Get FS Permissions and Owners.ps1` builds the NTFS permission matrix.
- `Analyze Long Paths.ps1` finds paths that will exceed SharePoint limits.
- `Get-All-PST-Files.ps1` finds PST files, which are an Exchange scope question.

## Tenant Settings and Org Configuration Checklist

Run `Get-Tenant settings.ps1` against both tenants, then review the following areas manually. These settings do not migrate themselves and must be re-created at the target.

Visual identity and user experience:
- Company branding in Entra ID (sign-in page, favicon, CSS, language variants).
- Suite themes and navigation bar colors in the admin center.
- Organization profile (name, address, technical contact, data location).

Release and update management:
- Targeted vs. Standard release cadence and pilot user lists.
- Office client update channels.
- Message center preferences.

Security, compliance, and privacy:
- Security defaults or Conditional Access posture, admin role assignments, Customer Lockbox.
- Cross-tenant access settings, B2B trust for MFA and devices, cross-tenant synchronization if coexistence is needed.
- Sensitivity label policies, DLP, retention, audit log settings.
- Privacy profile and People Insights toggles.

Workload inventory for completeness (each stores data somewhere different):
- Exchange Online (plus To Do, Bookings, Sway), SharePoint Online (plus Lists, Stream, Clipchamp), OneDrive (plus personal Lists, Pages, Whiteboard files), Teams (channels, chats, meetings, Teams Phone), Planner, Loop, Forms, Designer.
- Viva modules (Connections, Engage, Insights, Learning, Goals, Amplify, Pulse, Glint).
- Project Online and Project for the web.
- Power Platform: Power Automate, Power Apps, Power BI, Copilot Studio, Dataverse.
- Defender suite, Purview suite, Intune, Windows 365, Universal Print, Teams Phone.

Note storage gotchas: Sway lives in the author's mailbox with media in Microsoft-managed Azure storage; Loop workspaces have no export API and must be manually re-created; Whiteboard files live in OneDrive as .whiteboard files; Forms live in a regional Forms service and require manual migration.

## Outputs

- Per-workload inventories (Excel) for both tenants.
- Discovery report for stakeholders, including the limitations list (SOP 09) and items needing manual handling.
- A conflict list: objects whose names or URLs collide between tenants, feeding the naming convention decisions.
