# T2T Migration Phases Overview

This SOP describes the standard phases of a Microsoft 365 tenant-to-tenant (T2T) migration and maps each phase to the script folders in this resource pack. Placeholders used throughout the pack: `contoso` is the source tenant and `fabrikam` is the target tenant.

## Phase 0: Prerequisites and Access

Before any technical work starts, validate the basics. Skipping this step is the most common cause of lost project days.

- Accounts provisioned at both tenants with E3/E5 licenses and MFA configured.
- Admin roles granted at both tenants: Global Reader, SharePoint Administrator, Teams Administrator, Compliance Administrator.
- SharePoint Administrator and Teams Administrator roles must be permanent, not PIM-activated. If PIM expires mid-copy (8 or 24 hours), Teams migrations and site-level custom script changes fail partway through. (See SOP 11, Lessons Learned.)
- Migration workstation or VM with ShareGate, Excel, VS Code, and the PowerShell modules listed in `Scripts/0 - Prerequisites/PowerShell-Modules.md`.
- ShareGate migration accounts added as Site Collection Administrators and Team/Group owners, with app consent granted at both tenants.

A full session-by-session agenda for this phase (remote access validation, technical validation, discovery workshop, design workshops) is in the discovery SOP.

## Phase 1: Discovery

Inventory everything that exists at the source tenant, and the relevant settings of the target. Scripts: `Scripts/1 - Discovery/`, organized per workload (SharePoint Online, Teams, OneDrive, M365 Groups and Exchange Online, Power Platform and Power BI, Entra ID and Active Directory, File Shares, Tenant Settings).

Deliverables: site/team/OneDrive inventories with sizes and item counts, group membership reports, Power Platform app and flow inventories, tenant settings snapshots for both tenants, and a discovery report for stakeholders. See SOP 02.

## Phase 2: Design and Mapping

Decide what moves, where it lands, and what it will be called. Key artifacts:

- Migration mapping file (source object to target object, per workload). Validation rules live in SOP 04 and the `Analyze-MappingFile` tool in `Scripts/6 - Utilities`.
- Information architecture decisions for Teams and SharePoint (SOP 05).
- Identity mapping strategy (SOP 03).
- Naming conventions for conflicts between tenants (duplicate team and site names are common in T2T).

## Phase 3: Staging and Provisioning

Pre-create target containers so content migration has somewhere to land. Scripts: `Scripts/2 - Staging and Provisioning/`.

- Provision target OneDrive sites and SharePoint sites.
- Stage empty Teams with channels (standard, private, shared).
- Assign site collection administrators and group owners at both tenants.
- Generate ShareGate identity mapping files (`Identity/` subfolder).
- Assign licenses to target accounts.

Timing matters. Stage as close to the cutover as is practical. Early staging causes duplicate folders, orphaned deletions, and rename drift (see SOP 11).

## Phase 4: Migration

Move the content in waves. Scripts: `Scripts/3 - Migration/`.

- SharePoint sites by type: standalone, M365 Group-connected, team-connected, private channel, shared channel sites (numbered scripts 3.1 to 3.5).
- Document libraries, site pages, and folder-to-folder copies.
- Teams channel posts (the `Migrate Channel Posts T2T` toolkit).
- OneDrive pre-cutover and post-cutover passes (7-A and 7-B scripts).
- Power BI reports and Power Platform artifacts.

Run incremental (delta) passes every few days until cutover. Watch for the incremental-copy gaps described in SOP 11.

## Phase 5: Cutover

The coordinated weekend (or window) when users switch tenants. SOP 07 is the runbook. Identity, Exchange, DNS, and device cutover usually run in parallel with the final content deltas.

## Phase 6: Post-Migration

Validate, support, and decommission. Scripts: `Scripts/4 - T2T Cutover and Post-Migration/`.

- QC comparisons (membership, file counts, long paths, broken OneNote notebooks).
- Lock source SharePoint sites and OneDrive sites to read-only; archive source Teams.
- Rename source groups, sites, and mailboxes to free up names, or rename target objects to their final names.
- Deploy migration banners and redirects on the source.
- Hypercare support driven by the known-issues list (SOP 09) and full permission and membership reports captured before cutover (SOP 08).

## ShareGate Log Tools

`Scripts/5 - ShareGate Log Tools/` exports and parses ShareGate logs at scale. Use these during Phase 4 to find failed items and during Phase 6 to prove completeness.
