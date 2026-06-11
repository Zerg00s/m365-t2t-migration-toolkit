# Source Tenant Lockdown and Decommission SOP

After content is migrated and validated, the source tenant must be made read-only, clearly marked as migrated, and eventually decommissioned. Locking too early strands users; locking too late invites post-migration edits that never reach the target. Scripts are in `Scripts/4 - T2T Cutover and Post-Migration/`.

## When to Lock

Lock each wave's source content immediately after its final delta pass, inside the cutover window. Content edited at the source after the final delta is lost unless manually re-copied, so the lock is what makes the delta "final."

## SharePoint and OneDrive Locks

- `Read-Only Locks and Rollback/Lock Source SharePoint Sites.ps1` and `LockSites.ps1` set site collections to read-only from a CSV of URLs (SPO `Set-SPOSite -LockState ReadOnly` pattern, with per-site error reporting).
- `06_SET_ONE_DRIVES_READ_ONLY.ps1` and `9_Lock-Source-OneDrive-Sites.ps1` do the same for OneDrive sites.
- For granular cases (a single library that must stay editable, or staged lockdowns), use the permission-based trio: `1_Break inheritance for specific libraries.ps1`, `2_Set site and subsites and lists to read only.ps1`, and `3_Rollback site and subsites and lists permissions.ps1`. The rollback script is the safety net; test it before you need it.

## Teams Archive

- `ArchiveTeams.ps1` (CSV-driven) and `99_Archive Source MS Teams.ps1` archive source teams, which freezes channel posting while leaving content readable.
- `Delete-Pre-migrated-Teams.ps1` removes target-side teams that were staged for a wave that later changed scope. Verify against the mapping file before deleting anything.

## Make the Old Content Self-Explanatory

Users will keep landing on source content from old links for months. Make every landing self-explanatory:

- Migration banners: the `Page Banner Script` folder deploys a banner on source pages ("This site has been migrated; find it here"), with scripts to prepare folders, upload the CSV of messages, and add, update, or remove the banner.
- Site redirects: see `Site-Redirects-readme.md` for redirecting migrated site URLs.
- Renames: the `Rename Groups Sites and Mailboxes` folder renames source M365 group display names, mailboxes, and SharePoint site URLs (for example, prefixing with "MIGRATED-"). This frees the original names for the target and makes stale references obvious. Follow the README order: sites first, then display names, then mailboxes.

## Help Users Find Their New Sites

After cutover, the fastest self-service answer to "where is my site now?" is the SharePoint search page listing every site the user can access at the target:

```
https://fabrikam.sharepoint.com/_layouts/15/sharepoint.aspx?q=contentclass%3ASTS_Site&v=search
```

The KQL query `contentclass:STS_Site` lists all sites the signed-in user can reach. Include this link in the post-cutover communication and the support desk script.

## Decommission Checklist

Run this only after the agreed retention period and sign-off:

1. Confirm QC sign-off per wave (SOP 08) and that the issue tracker is drained.
2. Confirm eDiscovery and legal hold obligations are satisfied at the target (holds do not migrate; see SOP 09).
3. Export and archive ShareGate and tool logs (`Scripts/5 - ShareGate Log Tools/`) as the migration evidence record.
4. Remove migration service accounts, app registrations, and admin role assignments from both tenants.
5. Disable transport rules and mail forwarding set up for coexistence (see SOP 12); they should not outlive the project.
6. Release or retire source licenses, then the source tenant per the client's contractual schedule.
