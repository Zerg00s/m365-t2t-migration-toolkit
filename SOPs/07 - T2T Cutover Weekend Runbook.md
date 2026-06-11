# T2T Cutover Weekend Runbook

This SOP describes how to structure and run the cutover window of a T2T migration. It is distilled from production cutover runbooks (identity, Exchange, OneDrive, Teams chats via Quest ODM; SharePoint and Teams content via ShareGate) and is tool-agnostic where possible.

## Runbook Structure

Maintain the runbook as a workbook with one task per row. Columns that earn their keep: TaskID, task, description, responsible person, responsible organization, status, start/due dates, planned start and end time with timezone, dependency (TaskID), and tool. Typical sheets in a master runbook:

- M365 Cutover Runbook (the task list itself)
- Validation, UAT, Testing checklists
- Migration wave sheets per workload (Mailbox, OneDrive, SharePoint/Teams sites, Teams 1:1 chats)
- Issues summary and post-cutover issue tracker
- Go/No-Go checklist, contact info, known issues/FAQ

Freeze the runbook several days before the window. Late edits are how steps get skipped.

## Phase A: Migration Tools Readiness (weeks before)

- Prepare migration workstations and confirm tool licensing covers the object counts (ShareGate seats, Quest licenses per user object).
- Convert public teams to private before migration to avoid oversharing at the target.
- Configure the migration tool tenant connections, grant consent, validate service-account throttling policies.
- Sign off the final list of users, groups, teams, and sites under change freeze.
- Create migration collections/batches and map sites and teams in the tool.
- Mobile devices: assess BYOD vs corporate, export MAM/MDM/Conditional Access/Wi-Fi/VPN policies from the source, confirm Apple Business Manager and Android Enterprise setup at the target.

## Phase B: Pre-Cutover (days before)

Identity and Exchange:
- Complete and validate final UPN list, including late-arriving new hires.
- Gather and insert user attributes at the target (company, phone, office, department, manager).
- Prepare scripted changes in advance, ready to execute: alias and x500 insertion, UPN flips, shared/resource mailbox primary SMTP changes, DL primary SMTP changes, approved senders reinsertion, mail contact export/import.
- Let users pre-register MFA at the target tenant.
- Run delta syncs every 3 to 5 days: mailbox, OneDrive, Teams 1:1 chats.

Services and domain preparation:
- Disable DirSync at the source tenant about 72 hours before cutover so the vanity domain can be released cleanly.
- Clean up unlicensed users and stale contacts that would collide at the target.
- Disable any federated IdP for the moving domain (e.g., Duo) so the domain is unfederated at release time.
- Export source transport rules; pre-create connectors and a mail queue service at the target.
- Lower MX, SPF, and Autodiscover TTLs to 5 minutes at least 24 hours ahead.
- Deploy the desktop update agent (DUA or equivalent) to all workstations and confirm coverage twice a week via reporting.

Content:
- Final ShareGate deltas for SharePoint/Teams content; lock-down preparation per SOP 10.
- Capture the post-cutover support baseline: full ShareGate permission matrix and the Teams membership and channel report from both tenants (SOP 08).

## Phase C: Go/No-Go

Hold a formal Go/No-Go meeting 3 to 5 days out with a written checklist: tool readiness, delta status, identity validation, communications sent, support staffing, rollback criteria. Record the decision and attendees.

## Phase D: Cutover Window

Typical order of operations (each step gated on the previous):

1. Final delta passes (mailbox, OneDrive, chats, content).
2. Lock source content: SharePoint sites and OneDrive read-only, source teams archived (SOP 10).
3. Remove the vanity domain from the source: strip proxyAddresses (backed up first), release the domain.
4. Verify the domain at the target; run UPN flips and alias insertion scripts.
5. Switch DNS: MX to the target (or mail queue service during the gap), SPF, Autodiscover, DKIM.
6. Quest/tool "application switch" and DUA runs on workstations (license, Outlook, OneDrive, Teams re-profiling).
7. Mailbox/OneDrive/chat finalization passes against the now-final UPNs.
8. Validation team executes the testing checklist (SOP 08).

## The Direct-Call Handover Protocol

During the cutover window, adopt a direct-call handover protocol rather than chat monitoring. It eliminates idle gaps between dependent tasks and removes the burden of staying glued to a Teams meeting overnight.

1. Direct phone call to the next resource. When an engineer completes their task, they call the next person in the sequence directly to tell them their step can begin. No waiting on chat messages, mentions, or passive monitoring.
2. No requirement to stay online or watch chat. Team members can step away, sleep, or work offline, knowing they will be called when needed.
3. Formal progress tracking still happens in the runbook. Engineers update task status (started/finished) in the runbook sheet, but real-time coordination relies on the direct call, not chat updates.
4. The initial kickoff call remains mandatory. At the start of the window, key participants join to confirm readiness and alignment before work begins.

Publish the calling sequence (task order, name, phone number) in the runbook contact sheet.

## Phase E: Hypercare

- Staff a support bridge for the first business days with the known-issues list (SOP 09) as the triage script.
- Track every report in the post-cutover issue tracker with owner and status.
- Expect the recurring themes: meeting links needing re-runs, Outlook profile re-runs, missing personal OneNote notebooks, mobile app re-sign-ins, shortcut and bookmark breakage.
