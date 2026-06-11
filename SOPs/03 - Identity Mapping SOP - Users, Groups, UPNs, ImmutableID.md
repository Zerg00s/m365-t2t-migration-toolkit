# Identity Mapping SOP: Users, Groups, UPNs, ImmutableID

Every content migration tool needs to know that `jsmith@contoso.com` at the source is `john.smith@fabrikam.com` at the target. Bad identity mapping is the single most common cause of broken permissions, broken "modified by" values, and skipped content. Scripts referenced here are in `Scripts/2 - Staging and Provisioning/Identity/`.

## Building the ShareGate Mapping File

1. Export source and target users. `000_Get-UPNsFromEmails.ps1` resolves UPNs from email lists when HR provides emails only.
2. Match source to target users by immutable attributes where possible (employee ID, object ID pairs maintained in a master list), not by display name. Fuzzy display-name matching needs human review.
3. `03_Update Source and target UPNS based on Object IDs.ps1` refreshes a mapping file when UPNs changed after the file was first generated. UPNs drift during long projects; re-run this before every migration wave.
4. `Generate ShareGate M365 Group Identity Mapping.ps1` adds group-to-group mappings so that group-granted permissions translate.
5. `1-A-Generate-Pre-Cutover User-Mapping-File-For-ShareGate.ps1` and the 1-B post-cutover variant produce the .sgum import for ShareGate. Two variants exist because the target UPNs differ before and after the cutover UPN flip: pre-cutover the target accounts still carry temporary UPNs (e.g. `user@fabrikam.onmicrosoft.com`), post-cutover they carry the final vanity domain.
6. Import the mapping into ShareGate and spot-check a handful of users and groups before running any copy.

Validate the mapping before every wave (K025 in SOP 09: unmapped users are silently skipped by migration tools).

## Guest-to-Member Conversion (Tenant Consolidation Pattern)

In consolidation projects, source users often already exist at the target as guests. Converting guests to members preserves their object ID, group memberships, and sharing history, which beats deleting and re-creating.

The three-script sequence (from a 2-to-1 consolidation, sanitized):

1. `New-Step1-ImmutableIDInjection.ps1` reads `ms-DS-ConsistencyGuid` from the source AD account, base64-encodes it, and writes it as the ImmutableID (onPremisesImmutableId) on the target cloud account via Graph. It runs in a parallel runspace pool for bulk batches. Certificate-based app authentication is required.
2. `New-Step2-ConvertToMember.ps1` flips the converted accounts from `Guest` to `Member` user type.
3. `Stand-Alone-CloudOnly-Acct-Conversion.ps1` is the single-account variant for cloud-only users (no AD source).

Prerequisites: the target domain must be verified before injection, and Entra Connect at the target must be ready to soft-match on the injected ImmutableID when sync is enabled.

## UPN Change Behavior (Lessons Learned)

Two behaviors surprise every project:

- Microsoft Authenticator keeps working for weeks after a UPN change. It authenticates by user object ID, not UPN. Do not plan re-registration around the UPN flip itself; plan it around tenant switch.
- Microsoft Teams caches the old UPN on user profile cards after the change. This resolves itself over days. Warn the support desk so they do not chase it as a defect.

Also keep a "who changed passwords" audit script handy during cutover week, since password resets at the wrong tenant are a recurring support theme.

## Exchange-Side Identity Work at Cutover

Identity mapping extends into Exchange attributes during the cutover window (see SOP 07 for sequencing):

- Back up, then remove proxyAddresses at the source before the vanity domain moves.
- Insert proxyAddresses, x500 addresses, and final UPNs at the target. The x500 entries preserve reply-ability for old internal messages.
- Re-point shared mailbox and distribution list primary SMTP, then reinsert approved senders.
- `Scripts/4 - T2T Cutover and Post-Migration/Exchange Online/Remove-proxy and set-forwarding address.ps1` removes stale source-tenant aliases and sets forwarding for coexistence scenarios.

## Mapping File Hygiene

- Keep one master list (users, groups, teams, sites in scope) under change control with a freeze date before cutover.
- Reconcile by object ID, not display name, whenever the same person exists in both tenants.
- Treat new hires during the project as a standing agenda item; they need mapping rows, target accounts, and licenses before each delta pass.
