# Lessons Learned: T2T Migrations

Field notes from multiple production tenant-to-tenant migrations. Each entry is something that was learned the hard way, with the workaround that ended up working. Tenant placeholders: `contoso` (source), `fabrikam` (target).

## Teams Migration

### Incremental Copy Teams misses channels created after the initial sync
ShareGate's incremental Copy Teams will not bring over channels that were created at the source after the initial sync. Nothing in the logs flags this.

Workaround: use Microsoft Purview audit search for "Added channel" events between the initial sync date and cutover, then create and migrate those channels manually.

### Copy Teams without a source license skips private channels
If the source user backing a team has lost their license, Copy Teams silently skips private channels. Keep source licenses in place until the team's content has fully migrated.

### Skipping Files breaks File-type tabs
When copying channel tabs, a tab that points at a file (an Excel File tab, for example) will not be migrated unless the Files option is selected in the copy settings.

### Teams hidden from the address list
ShareGate preserves the source team's `HiddenFromAddressListsEnabled` value, and that value is usually True (hidden) because of how the team was created. Default visibility by creation method:

| Creation method | HiddenFromAddressListsEnabled default |
|---|---|
| ShareGate migration | Preserves the source value (usually True, hidden) |
| Teams client (desktop or browser) | True (hidden) |
| New-Team PowerShell cmdlet | True (hidden) |
| Teams Admin Center | False (visible) |
| Microsoft 365 Admin Center | False (visible) |
| Entra admin center | False (visible) |
| New-UnifiedGroup cmdlet | False (visible) |
| Microsoft Graph API | False (visible) |

Other defaults that differ by creation method and bite during staging: Teams client and New-Team default privacy to Private while the admin centers, New-UnifiedGroup, and Graph default to Public; only client/PowerShell/admin-center methods add the owner as a member automatically; New-UnifiedGroup and Graph do not create the Team itself without an extra step; every method sends the welcome message by default (see SOP 12). Decide GAL visibility and privacy deliberately for staged teams instead of inheriting whatever the creation method produced.

### Teams can have mailboxes with real mail
A team's group mailbox can be actively used and must then be migrated through the Exchange workstream. Inventory them during discovery (`Get-TeamsMailboxes.ps1`).

### Other Teams settings that do not migrate
"Don't show Team email address in Outlook" is not migrated by ShareGate. Profile pictures are not migrated.

### Teams Apps across tenants: scope the engagement deliberately
A scope that works well in practice: report on all Teams apps at source and target, list the apps missing at the destination, provide app usage reports, and instruct the client to make required apps available at the target. Explicitly out of scope: designing per-app migration approaches and installing or configuring Teams apps and policies at the destination. This gives the client real value without taking responsibility for third-party app behavior.

### Faster SharePoint path
When channel posts are not required for a wave, migrating the SharePoint content via Copy Site and Structure is faster than Copy Teams.

## Staging and Content Drift

### Early staging causes duplicate folders and files
Files and folders deleted at the source after staging are not deleted at the target by incremental passes. Renames and moves after staging produce duplicates at the target. Instruct owners to refrain from deleting, renaming, or moving content between staging and cutover, or accept that they must redo deletions at the target. Stage as late as practical.

## Identity and Devices

### Microsoft Authenticator survives UPN changes
Authenticator keys off the user object ID, not the UPN, so it keeps working for weeks after a UPN flip. Do not plan emergency re-registration around the UPN change.

### Teams caches the old UPN
Profile cards may show the old UPN for days after the change. Communicate to the support desk; it self-heals.

### Both SharePoint and Teams admin roles must be permanent
PIM activations of 8 or 24 hours expire mid-migration and break Copy Teams runs and site-level custom-script changes (needed to migrate .aspx pages). Grant the roles permanently for the project duration. Teams Admin is needed to migrate teams; SharePoint Admin is needed to temporarily allow custom scripts per site.

### Track password changes during cutover week
Keep a script or audit query ready that reports who changed passwords, since resets against the wrong tenant are a recurring support theme.

## Whiteboards

Whiteboard files live in users' OneDrive as `.whiteboard` files and migrate with OneDrive content. Whiteboard tabs in Teams channels are the limitation: no tool migrates them, and Teams does not support adding a tab that points to an existing whiteboard. Two workarounds: users open whiteboards directly from OneDrive (search `*.whiteboard`), or pin a Website tab using the whiteboard's sharing link, accepting that it opens in a browser tab.

## Post-Cutover Support

### Keep the permission matrix and membership report at hand
The ShareGate document permission matrix and the full teams/channels/members report, captured at cutover, are the two artifacts that resolve most "I lost access" tickets. Capture them as part of the cutover runbook, not as an afterthought.

### Help users find their sites with KQL
Point users to `https://fabrikam.sharepoint.com/_layouts/15/sharepoint.aspx?q=contentclass%3ASTS_Site&v=search`, which lists every site the signed-in user can access.

## Email Noise During Migration

Welcome messages and notification emails generated by staging and migration activity are disruptive enough to warrant their own SOP. See SOP 12.
