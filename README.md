# ShareGate T2T Migration: SOPs and Scripts

A field-tested resource pack for Microsoft 365 tenant-to-tenant (T2T) migrations, distilled from multiple production projects and fully genericized. Throughout the pack, `contoso` is the source tenant and `fabrikam` is the target tenant; replace both with your real tenant names. Service accounts appear as `svc-migration@...`.

Nothing here contains client data. All scripts are templates: review parameters, tenant URLs, and CSV inputs before running anything against a real tenant.

## SOPs

| # | Document | Use it for |
|---|---|---|
| 01 | T2T Migration Phases Overview | Orientation; maps phases to script folders |
| 02 | Discovery SOP | Per-workload discovery plus the org-settings checklist |
| 03 | Identity Mapping SOP | ShareGate mappings, UPN flips, ImmutableID guest-to-member conversion |
| 04 | Mapping File Rules for Business Analysts | Validation rules for migration mapping files |
| 05 | Teams and SharePoint Information Architecture Guide | Container choice, member sharing, channel limits |
| 06 | Teams T2T Migration Runbook | Step-by-step Teams migration with ShareGate |
| 07 | T2T Cutover Weekend Runbook | Cutover structure, task sequencing, direct-call handover protocol |
| 08 | Post-Migration QC and Validation | Scripted comparisons and the user testing checklist |
| 09 | Known Issues and Limitations | Support-desk catalog (K001-K039) and platform limitations |
| 10 | Source Tenant Lockdown and Decommission | Read-only locks, banners, renames, redirects, decommission |
| 11 | Lessons Learned | Hard-won gotchas: incremental sync gaps, staging drift, PIM, GAL visibility |
| 12 | Email and Notification Suppression | Welcome-message noise, domain rewrite forwarding, transport rules |

## Scripts

| Folder | Contents |
|---|---|
| 0 - Prerequisites | PowerShell module list, tool list, PnP install helpers |
| 1 - Discovery | Inventory scripts per workload: SharePoint Online, Teams, OneDrive, M365 Groups and Exchange Online, Power Platform and Power BI, Entra ID and AD, File Shares, Tenant Settings |
| 2 - Staging and Provisioning | Provision OneDrive/SharePoint/Teams targets, assign admins and owners, licenses; `Identity/` holds mapping and ImmutableID scripts |
| 3 - Migration | ShareGate migration scripts by site type (3.1-3.5), OneDrive pre/post-cutover passes (7-A/7-B), channel posts toolkit, Power BI/Power Platform T2T |
| 4 - T2T Cutover and Post-Migration | Read-only locks and rollback, Teams archive, renames, page banners, redirects, QC comparisons, Exchange Online proxy/forwarding |
| 5 - ShareGate Log Tools | Bulk export and parsing of ShareGate logs |
| 6 - Utilities | Teams membership snapshot/restore, mapping-file analyzer, version cleanup, themes and navigation |

## Conventions

- Numbered scripts indicate run order within their folder.
- Most scripts read their scope from a CSV or Excel file; sample paths point at `C:\Migration\...`.
- `.bat` files are drag-and-drop launchers for the `.ps1` of the same name.
- PowerShell module prerequisites are listed in `Scripts/0 - Prerequisites/PowerShell-Modules.md`.
