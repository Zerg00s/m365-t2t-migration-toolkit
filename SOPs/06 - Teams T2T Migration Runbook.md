# Teams T2T Migration Runbook

This runbook covers migrating Microsoft Teams (sites, channels, membership, and channel posts) between tenants with ShareGate plus supporting scripts. Scripts live in `Scripts/2 - Staging and Provisioning/` and `Scripts/3 - Migration/`.

## Non-Negotiable Prerequisites

- Teams Administrator and SharePoint Administrator roles at both tenants must be permanent. PIM activations that expire after 8 or 24 hours will kill long-running Copy Teams jobs and block .aspx page migration (custom scripts must be temporarily allowed per site).
- Source users must remain licensed during Copy Teams. Copying teams whose source users lost licenses causes private channels to be silently skipped.
- The ShareGate identity mapping (SOP 03) must be imported and validated first.

## Sequence

1. Run `Get Sites Advanced.ps1` against the source tenant and the target tenant. The output Excel is the backbone of the mapping; the CreatedDate, site title, and MailNickName columns identify which target site corresponds to which source team.
2. Run `Stage-Teams-Batch.ps1` (or `4. Stage Teams.ps1`) to create the empty target teams. Record the staging date; you will use it to find the newly created target sites.
3. Run `Get Shared Team Channels.ps1` at the source. Shared channels cannot be migrated by any tool and must be re-created.
4. Run `Create Shared Team Channels.ps1` at the target to re-create them. Members added to shared channels post-migration are added by a person, not a service account, so plan who clicks the button (their name appears in notification emails).
5. Run `Get All Teams.ps1` against the target, then re-run `Get Sites Advanced.ps1` against the target. Map source to target sites by title and created date.
6. Populate the mapping for standard, private, and shared channels.
7. Assign owners ahead of the copy: `1 - Assign Microsoft 365 Group Owners to All Groups - Source.ps1` and `2 - Assign Private Channel Owners.ps1`. ShareGate needs the migration account in the owners.
8. Migrate the content with the numbered scripts in `Scripts/3 - Migration/`:
   - 3.1 standalone sites, 3.2 M365 Group sites, 3.3 private channel sites, 3.3 shared channel sites, 3.4 team-connected sites, 3.5 site pages.
   - `Migrate Document Libraries for All Teams.ps1` for the bulk library passes.
9. Migrate channel posts with the `Migrate Channel Posts T2T` toolkit (Graph-based; see its README for app registration setup at both tenants and `Invoke-BulkTeamsMigration.ps1` for bulk execution).
10. QC with `Get Teams Membership and Channel Report.ps1` at both tenants and `Compare Teams Membership Migration.ps1` (in `Scripts/4 - T2T Cutover and Post-Migration/QC and Validation/`) to find missing channels and members.

## Copy Teams Behavior to Plan Around

These are field-verified behaviors, not documentation claims. Details and workarounds in SOP 11.

- Incremental Copy Teams does not bring over channels created after the initial sync. Detect them via Microsoft Purview audit ("Added channel" events) and handle manually.
- Skipping the Files option when copying channel tabs breaks File tabs (an Excel File tab will not appear at the target without Files selected).
- ShareGate preserves the source `HiddenFromAddressListsEnabled` value, and teams created by Teams clients or New-Team default to hidden. Newly staged teams are therefore often missing from the GAL; decide deliberately whether to flip visibility.
- The "Don't show Team email address in Outlook" setting does not migrate.
- Teams mailboxes that contain real mail must be migrated through the Exchange workstream; Copy Teams does not touch them.
- It is faster to migrate SharePoint content via Copy Site and Structure than through Copy Teams when channel posts are not needed for a wave.

## Character Replacement Settings

Configure ShareGate to replace only the characters that are actually invalid at the destination:

- Replace: `" * : < > ? / \`
- Do not replace: `& # % { } ~`

Replacing the second group needlessly renames files and breaks links, since modern SharePoint supports those characters.

## After the Copy

- Archive or lock source teams only after QC passes (SOP 10).
- Keep the full membership and channel report from both tenants as the post-cutover support baseline (SOP 08).
