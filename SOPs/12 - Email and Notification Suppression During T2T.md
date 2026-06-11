# Email and Notification Suppression During T2T

Staging and migration activity generates system emails to users at the destination tenant. When mail coexistence is in place, those emails do not stay in the staged (unused) mailboxes: they get forwarded to the live source mailboxes and confuse users weeks before cutover.

## Why Staged Users Receive Migration Noise

When the migration tool (e.g., Quest ODM) is configured for domain rewrite (email address rewrite), or Mimecast (or similar) has an address alteration / domain rewriting policy, all mail sent to staged users at the destination tenant is forwarded to the corresponding users at the source tenant. Every group add, Planner assignment, and share that the migration performs can therefore land in a real inbox.

## What Actually Sends Email (Tested)

Field-tested matrix of staging activities and whether they generate user-visible email:

| Activity | Email sent? | Notes |
|---|---|---|
| User added to a private or public Team as member | No | Tested; nothing after an hour |
| User added to a private channel | No | Tested |
| User added to a private or public M365 Group | Yes | "You've joined the ... group", sent on behalf of the group mailbox, ~15 min delay |
| User added to a shared channel | n/a via tools | Shared channels cannot be migrated by tools; the add is done by a person, so the email comes on behalf of that person |
| Planner plan migrated: task assigned | Possible | Task assignment and comment emails cannot be disabled by the tool (see SOP 09, Planner) |
| Planner plan migrated: task comment added | Possible | Same |
| Power BI report shared | No | Tested |
| Power App (canvas) shared | No | Tested |
| Power Automate flow shared | No | Tested |

The M365 Group welcome message is the confirmed noisy one. Teams-level adds do not send mail.

## Mitigations, in Order of Preference

1. Notify the client up front. Baseline communication: "please ignore migration-related emails over the next several days." Cheap and always correct.
2. Suppress group welcome messages in the migration tool. Quest ODM has a "Suppress Group Welcome Message" setting; use it when migrating M365 groups.
3. Exchange transport rule to capture and redirect. Create a rule at the destination that captures mail from the migration service accounts (ShareGate, Quest) and redirects it to a temporary triage mailbox. Cautions:
   - Some tool emails matter (error notifications, consent requests). Review the triage mailbox rather than deleting outright.
   - Inspect actual mail flow to learn which senders the tools use before writing the rule.
   - Disable the rule after cutover; it should not outlive the project (SOP 10 decommission checklist).
4. `Set-UnifiedGroup` for existing groups:
   ```powershell
   Set-UnifiedGroup -Identity 'Group Name' -UnifiedGroupWelcomeMessageEnabled:$false
   ```
   Run before members are inserted.
5. Create groups with welcome email disabled from the start (Graph). Not generally recommended because the behavior option is not reversible on the group, but useful for bulk-provisioned groups that will never need welcome mail:
   ```powershell
   $OwnerId = ("https://graph.microsoft.com/v1.0/users/{0}" -f (Get-MgUser -UserId owner@fabrikam.com).Id)
   $NewGroupSettings = @{
       "displayName"            = "Paris Employees"
       "mailNickname"           = "Paris.Employees"
       "description"            = "Employees working in the Paris region"
       "owners@odata.bind"      = @($OwnerId)
       "groupTypes"             = @("Unified")
       "mailEnabled"            = "true"
       "securityEnabled"        = "false"
       "ResourceBehaviorOptions"= @("WelcomeEmailDisabled")
   }
   $Group = New-MgGroup -BodyParameter $NewGroupSettings
   ```

## Questions to Resolve Before Blaming the Tools

When users report unexpected forwarded mail, answer these with the messaging/security team before acting:

1. Is the migration tool configured for domain rewrite, and for which domains?
2. Is Mimecast (or the equivalent) configured with an address alteration policy, and how?
3. Who configured each (partner or client), and where is it documented?
4. What does message trace at the destination show as the actual senders?

Suppressing by sender is workable for service accounts. Correctly suppressing mail sent on behalf of Teams and M365 group mailboxes is hard bordering on impossible, which is why the communication in mitigation 1 always ships.
