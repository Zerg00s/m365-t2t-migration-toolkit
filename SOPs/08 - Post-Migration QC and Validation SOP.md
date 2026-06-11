# Post-Migration QC and Validation SOP

Validation has two layers: scripted comparisons run by the migration team, and a user-facing testing checklist executed by pilot users from each department. Scripts referenced are in `Scripts/4 - T2T Cutover and Post-Migration/QC and Validation/`.

## Scripted Comparisons

- `Get Teams Membership and Channel Report.ps1` run against both tenants, then `Compare Teams Membership Migration.ps1` to find teams with missing channels or members. Membership gaps are the most common Teams defect.
- `Compare ShareGate source File Share to Target SharePoint site report.ps1` (plus the rolled-up-folders variant) compares source and target item counts from ShareGate reports.
- `Get Long Path Errors.ps1` parses SPMT logs for path-length failures.
- `Fix-BrokenOneNote.ps1` finds and repairs OneNote notebooks that render as plain folders after migration (a known migration artifact).
- ShareGate log exports (`Scripts/5 - ShareGate Log Tools/`) prove per-item completeness and isolate errors at scale.

## The Post-Cutover Support Baseline

Capture these two reports before the cutover completes and keep them with the support desk. They answer most "I lost access" tickets in minutes instead of hours:

1. The full ShareGate document permission matrix for migrated sites.
2. The complete report of all teams, channels, and their members and owners.

When a user claims lost access, the baseline shows what they actually had at the source.

## User Testing Checklist

Recruit one or two testers per department, each with their own row of results (Pass / Fail / Incomplete / Not Applicable) and a comments column. Areas and representative checks:

SharePoint sites:
- Home page renders; top and left navigation work.
- Site membership is accurate.
- All lists, libraries, and pages are present; file counts match the source.
- Site title and URL are correct; file-level permissions carried over.
- Metadata (columns, content types), version history (if in scope), web parts, custom views.
- Created/modified dates and modified-by values are preserved (not the migration account).

Teams:
- All channels migrated; channel conversations present and readable.
- Channel tabs present (Planner tabs and connector-based tabs are common gaps).
- Team membership and owners correct; private channels and their separate sites migrated.

Teams chats (when 1:1 chat migration is in scope):
- 1:1 chats visible for matched accounts; agreed history window present (e.g., 30 days).

Identity and mailbox:
- Sign-in with final UPN works across the portal and apps; MFA configured.
- Mail, folder structure, calendar items, contacts present. Expect known gaps: client-side rules, signatures (roaming), online archive timing, meeting organizer showing the old address on pre-migration invites.

Workstation switch (DUA or equivalent):
- The agent prompts, presents correct old and new account names, and completes the license, Outlook, OneDrive, and Teams steps.
- Outlook opens against the new account; OneDrive re-links; Teams signs into the target tenant.

OneDrive:
- Files and folders present, counts match; shared-with-me links expectedly broken (re-share is a known limitation).

## Recording and Triage

- Log every Fail/Incomplete with the tester's comment verbatim in the issue tracker.
- Classify against the known-issues list (SOP 09) before raising defects; many results are expected tool behavior that needs user communication rather than a fix.
- Re-run the failed scripted comparison after each remediation to confirm closure.
