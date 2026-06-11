# Known Issues and Limitations: T2T Migrations

A categorized catalog of issues encountered during T2T cutovers (Quest ODM for identity/Exchange/OneDrive/chats, ShareGate for SharePoint/Teams content) plus platform limitations that apply regardless of tool. Use it to brief the support desk before hypercare and to set expectations in user communications.

## What Does Not Migrate (Platform Limitations)

| Area | Limitation | Handling |
|---|---|---|
| Guest users | Not migrated | Re-invite to all SharePoint, OneDrive, and Teams resources; license manually if needed |
| Sharing links | Break at cutover | Users re-share; communicate in advance |
| Loop and Designer workspaces | No export API | Manual re-creation by owners |
| default.aspx home pages | Legacy feature; tools cannot create them at target | Site owners rebuild before migration |
| Classic video portal sites | Deprecated | Pre-create modern sites; only files are migrated |
| SharePoint themes | Not preserved | Re-apply manually (`Scripts/6 - Utilities/Branding Themes and Navigation`) |
| Site-level app catalogs | Not migrated | Re-deploy apps |
| Hyperlinks inside documents | Tools cannot rewrite links embedded in Word/Excel/PDF | Communicate; owners update business-critical documents |
| Embedded iframes / script editor web parts | Not guaranteed | Out of migration scope; fix per site |
| Personal Planner plans | Not migrated | Only group-connected plans move; backgrounds, favorites, notification settings lost; authorship and timestamps preserved only as comments |
| Microsoft Forms | Manual migration by form owners | Provide the Forms migration guide |
| Orphaned OneDrive sites | Cannot migrate for disabled/unlicensed owners | Use the orphaned-folder-container approach in `Scripts/2 - Staging and Provisioning` |
| OneDrive shortcuts ("Add shortcut to My files") | Not supported by tools | Users recreate; consider disabling the button during migration (`Disable-Shortcut-Button.ps1`) |
| Favorites / followed sites | Not migrated | Users re-favorite |
| Personal SharePoint lists and pages | Not migrated | Communicate |
| Whiteboard tabs in Teams | Files migrate via OneDrive (.whiteboard), but tabs cannot be re-pointed; Teams does not support adding tabs to existing whiteboards | Users open whiteboards from OneDrive, or add a Website tab with the sharing link (opens in browser) |
| Shared channels | No tool support | Re-create and re-populate members (SOP 06) |
| Teams meeting recordings expiration, "Don't show Team email address in Outlook", profile pictures | Not migrated | Reconfigure at target |

## Cutover Known Issues (Field Catalog)

Issues observed repeatedly during cutovers, with the standard resolution. IDs are stable so the support desk can reference them.

Teams and meetings:
- K001 Host cannot start a migrated meeting ("we'll let people know you're waiting"). Re-run the meeting link migration for that user; if it persists, resend the invite.
- K004 Chat history missing or limited to ~60 days. Expected tool behavior; communicate.
- K014 Meeting notes from private meetings missing. Expected.
- K021 Chats not migrated for users lacking Teams + OneDrive licenses. License before migration.
- K022 Files in chats arrive as links, not attachments. Expected.
- K023 Chats initiated by external users are not migrated. Expected.
- K026 Loop components in chats are not migrated. Re-create manually.
- K027 Skype 1:1 history not migrated. Expected.
- K028/K029 Chats are re-created, not moved; 1:1 chats may appear as group chats with formatting and timestamp differences. Communicate.

Outlook and Exchange:
- K003 Only recent mail visible after migration. Re-run the Outlook profile migration for the user.
- K008 Personal Archive (PST) missing. PSTs are not copied; export pre-cutover and import after.
- K009 Outlook rules missing. Only server-side rules survive; users recreate client-side rules.
- K010/K011/K017 RSS feeds, client customizations, UI differences. Re-add or recreate; new profile if needed.
- K013 Send-as rights on DLs lost. Admin reapplies post-cutover.
- K016 Outlook login errors. Verify connectivity and credentials; recreate the profile.
- K030 "Logon to Exchange Mailbox failed" on Outlook 2013. Basic auth only; upgrade or enable modern auth.
- K031 Migrated signatures invisible in settings but applied in new mail. Restart Outlook; disable roaming signatures via registry if persistent.
- K032 Contacts missing in OWA only. Known Microsoft issue; verify in the Outlook client.
- K033 Bookings (SchedulingMailbox) not supported by ODM. No workaround.
- K038 Archive mailbox over 100 GB fails. Auto-expanding archive must grow first; trigger expansion via PowerShell and re-run.
- K039 Old OST files remain after DUA re-profiles Outlook. Expected; clean up manually.

OneDrive, SharePoint, and devices:
- K005/K006/K007 Desktop, SharePoint-to-OneDrive, and browser shortcuts broken. Recreate from new URLs; clear browser cache.
- K012 Legal hold, retention labels, Power Apps settings not migrated. Reapply manually.
- K015 Personal OneNote notebooks missing. Export from old OneDrive and reimport.
- K018/K019 Storage location changes and lost shared links. Re-share.
- K020 Mobile Outlook/Teams broken. Sign out, re-add the account, complete one-time MFA registration.
- K024 Users cannot be blocked from either tenant during migration. Set expectations through communications.
- K025 Unmapped users are not migrated. Validate mappings before each wave (SOP 03).
- K034 Profile pictures not migrated. Users re-upload.
- K035 Entra ID device cutover joins then drops the device. MFA enforcement removes the provisioning account; add an MFA exclusion for the provisioning (package_) account.
- K036 Device cutover blocked by antivirus. Exclude the migration agent directory and .ppkg files.
- K037 BitLocker recovery keys do not migrate with AD objects. Re-escrow keys in the target domain after cutover.

## ShareGate Character Replacement

Configure replacement only for characters genuinely invalid at the destination: `" * : < > ? / \`. Never replace `& # % { } ~`; modern SharePoint accepts them, and replacing them silently renames content.
