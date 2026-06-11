# Teams and SharePoint Information Architecture Guide (Oct 2025)

## Target Audience
This document is primarily intended for use by business analysts and Project Managers.

## Executive Summary
The migration from SharePoint on-prem and File Share to Microsoft Teams is complex. The stakeholders are interested in designing the collaboration workspaces that span multiple departments and groups.

The migration project team, on the other hand, need to complete the large migration from file shares and on-prem SharePoint while adhering to strict compliance and permissions requirements.

To avoid issues related to Microsoft 365 technical limitations and organizational policies, the migration partner prepared this document containing a list of migration rules and best practices for conducting pre-migration analysis for waves. To improve collaboration, this document also describes proposed changes to waves that have already been migrated (See Appendices).

## Resolving the Conflict Between the Business Needs and Migration Requirements
As you will see, there are numerous limitations that will make it impossible to deploy only a few Teams and private Team channels for large migration waves. However, the business units can still get the Teams and channels they want, regardless of the migration requirements.

This is as long as both coexist. This is a compromise, but it might be necessary. In other words, to complete the migration, we must have the required target containers, but the executives, directors, and managers can also maintain their Teams and channels to support their ongoing collaboration needs.

However, it is important to understand that the Teams and channels required by executives, directors, and managers will, in many cases, not have any content migrated from on-prem SharePoint or File Servers.

## Key Principles for Business Analysts
* Choosing types of destination containers (Teams/Private/Shared/Standard channels) and member sharing are independent decisions. It is not an either-or choice.
* First, choose the container type. Then, enable member sharing if it is safe to do so.
* **Member sharing must be disabled for the entire Team if one or more standard channels contain confidential or restricted documents.**
* This is because all standard channels within a team are stored within a single SharePoint Documents Library (see Figure 2).
* Due to this architectural design by Microsoft, it is not possible to allow sharing across all standard channels while restricting it to specific standard channels that contain confidential files. So, it’s all or nothing.

> **[IMAGE CONTEXT: Figure 1]**
> Diagram illustrates that sharing for members must be disabled for the *entire* Team if any standard channel contains confidential or restricted documents.
> *Note:* All Standard channels must have the same default retention and sensitivity label.

* Because of the rule above, whenever possible, place confidential and restricted documents in private channels. This will allow members to share most of the files stored in a Team.
* **Large repositories:** Repositories of 10,000 or more documents should be placed within a separate SharePoint Document Library, private channel, document library within a private channel, or a separate team altogether. (See Figure 7 and Figure 8).
* **Do not place large document repositories into standard channels.**
* The number of documents across all standard channels within a single Team should not exceed 100,000 documents. (See Figure 3).
* All standard channels will share the same default sensitivity label and retention label within a single team.
* SharePoint Server libraries and lists must be migrated to the Team or a private channel. They must **not** be migrated to standard channels due to technical limitations. (See Figure 7).

### Shared Channels
* **Criteria:** Only when up to 3 specific teams need ALL documents for editing together (not just read-only access). A member of a Shared channel can see and edit ALL documents in that channel.
* **Must Be Locked Down:** Always disable member sharing in shared channels.

### Private Channels
* **Must Be Locked Down:** Always disable member sharing in private channels.

### Member Sharing Rules of Thumb
* Member sharing **can** be allowed for existing Teams where there are no confidential or restricted documents stored across all its standard (general) channels.
* Confidential and restricted documents should go to private channels. Otherwise, the entire team will have the membership sharing disabled.
* Do not create more than 15 lists and document libraries within a single Team or a channel. Having too many makes it hard for users to navigate.
* During training, encourage team owners to continue separating confidential content into private channels to keep member sharing enabled on the main team and standard channels.
* **After the migration**, a ticket needs to be submitted to the Service Desk to create shared channels.

## Teams and Channel Limitations
You must take the critical limitations into account when choosing the destination containers. Choosing an inadequate container type may cause significant issues during or after migration.

### Teams
* **Best practice:** Few Owners, multiple members. No more than 3 Owners.
* **Why it matters:** Having too many owners is similar to having no owners at all; there must be 1-2 clear owners to take responsibility for content and attestation.

### Standard Channels
In SharePoint, Standard Team channels are stored as subfolders within the SharePoint Document library. This design decision by Microsoft imposes significant restrictions on file volumes, retention, sensitivity labels, etc.

> **[IMAGE CONTEXT: Figure 2]**
> Diagram shows that Standard Team Channels are stored simply as folders within a single parent Document Library.

**Limitations:**
1.  Standard channels can’t house document libraries or lists.
    * *Workaround:* Migrate on-prem Lists/Libraries to the root of the parent Team or a private channel.
2.  Standard channels can’t house home pages, wiki pages, or any other pages.
    * *Workaround:* Migrate on-prem pages to the root of the parent Team or a private channel.
3.  Standard channels can’t have a separate default retention or sensitivity label applied. A single label (usually "Internal") applies across all standard channels.
4.  **Volume Limit:** Ideally, no more than 100,000 documents across **all** standard channels. Exceeding this causes instability and breakage.
5.  Standard channels can’t have a Planner plan.
6.  Documents are available to ALL Team members for editing.
7.  Metadata changes (e.g., adding/deleting a "Status" column) affect ALL documents in ALL standard channels.
8.  You can’t convert standard channels to private channels later without manually moving documents (losing metadata) or using a tool like ShareGate.

> **[IMAGE CONTEXT: Figure 3]**
> Visual summary of the Standard Team Channel limitations listed above.

### Private Channels
* Maximum of 30 private channels per Team.
* Can’t have a Planner plan.

> **[IMAGE CONTEXT: Figure 4]**
> Visual reminder: Limitation of 30 private channels maximum per team.

### Private Channels and Teams Best Practices
* No more than 15-20 document libraries and lists per team or channel.
* Do not store over 100,000 files within a single document library. If a library is very large, break it up into multiple libraries.

## Pre-Migration Analysis (All Migration Waves)

### Analysis Plan
*Disclaimer: The migration team may not have directly interviewed every business unit. This section is not a comprehensive playbook but covers critical areas.*

**Questions BAs should ask business units:**

**Cross-Team Sharing Expectations:**
* How many files do you currently have?
* How many new files do you expect each year?
* Do you expect team members will need to share files/folders with employees in **other teams/departments**?
* How often? (Daily/Weekly/Monthly/Rarely)
* Is sharing for individual files (selective) OR full access to all documents in an area?
* Which teams/departments will receive these shares?
* Will recipients need to **edit** or just **view/download**?
* What document types and retention periods exist?

**Cross-Department Collaboration:**
* Do you have ongoing collaboration with other specific teams where you work on the same set of documents?
* If yes, which teams and what type of work?
* How long will this last?

**Content Sensitivity:**
* Review sensitivity labels to determine Team members' sharing eligibility.

### Pre-Migration Decision Process
1.  Determine Object Structure (refer to Teams/Channel limitations and Mapping sections).
2.  Determine Member Sharing (Evaluation based on sensitivity labels and cross-team sharing needs).
3.  If enabling member sharing: document in the master migration mapping file.
4.  **Private and Shared channels must not have member sharing enabled.**

> **[IMAGE CONTEXT: Figure 5 - Decision Tree]**
> A decision tree for allowing member sharing and shared channels.
> * Logic Path 1: Are there confidential/restricted docs? Yes -> Disable Member Sharing.
> * Logic Path 2: Are there confidential/restricted docs? No -> Is cross-team sharing needed? Yes -> Enable Member Sharing.

### Plan Shared Channels
* If site owners request shared channels during analysis, the migration partner will create them.
* Owners of Shared channels are responsible for inviting members.

### Pre-Migration Deliverables
* Team and channel structure diagram captured in the master migration mapping file.
* List of teams requiring member sharing enabled.

> **[IMAGE CONTEXT: Figure 6]**
> Screenshot of the "Mapping Master" Excel file showing a new column "Allow Member Sharing" (Values: Yes/No).

## Mapping SharePoint Server to Microsoft 365 Containers

Follow the logic below to determine where on-prem SharePoint artifacts must be migrated. You can usually choose a separate Team or Private Channel. **Standard channels should only be used in niche cases** because they are all stored in a single library.

> **[IMAGE CONTEXT: Figure 7]**
> Diagram showing arrows mapping Source Artifacts to Destination Containers.
> * Regular Library -> Team OR Private Channel OR Standard Channel.
> * Library with specific Content Type/Sensitivity -> Team OR Private Channel (NOT Standard).
> * Library > 10k files -> Team OR Private Channel (NOT Standard).
> * Pages/Home Page -> Team OR Private Channel (NOT Standard).

### Table 1: SharePoint Server Mapping to Allowed Containers

| Source Artifact | Team | Private / Shared Channel 🔒 | Standard Channel |
| :--- | :---: | :---: | :---: |
| Regular Document Library | ✅ | ✅ | ✅ |
| Library with a Specific Content Type or Sensitivity level | ✅ | ✅ | ❌ |
| Document Library with metadata | ✅ | ✅ | ❌ |
| Document Library with over 10,000 files | ✅ | ✅ | ❌ |
| Pages Library (Wiki, Webpart pages, Publishing Pages) | ✅ | ✅ | ❌ |
| Home Page (Default.aspx) | ✅ | ✅ | ❌ |
| SharePoint List (Calendars, Members, Tasks, etc.) | ✅ | ✅ | ❌ |

## Mapping File Share Folders to Microsoft 365 Containers

Follow the logic below for file shares. Standard channels are a poor fit for supporting labels, retention, and large data volumes.

> **[IMAGE CONTEXT: Figure 8]**
> Diagram mapping File Share folders to containers.
> * Regular folder -> Team, Private Channel, or Standard Channel.
> * Folder with Specific Content Type/Sensitivity -> Team OR Private/Shared Channel.
> * Folder with > 10k files -> Team OR Private/Shared Channel.

### Table 2: File Share Mapping to Allowed Containers

| Source Folder | Team | Private / Shared Channel 🔒 | Standard Channel |
| :--- | :---: | :---: | :---: |
| Folder with a Specific Content Type or Sensitivity level | ✅ | ✅ | ❌ |
| Folder with over 10,000 files | ✅ | ✅ | ❌ |
| Regular folder | ✅ | ✅ | ✅ |

## Additional Considerations After Target Containers are Chosen
Review the mapping and consider:
* **Convert to Private Channels?** Is it possible to convert some Teams to private channels?
* **Too many Private Channels?** Max is 30. If close, break the Team into several Teams to allow for growth.
* **Too many Lists/Libraries?** If > 15-20, move some to separate channels or Teams.
* **Executive Support?** Do executives/directors have Teams for collaboration?
* **Non-Migration Targets?** Do empty Teams need to be created to support business needs?
* **Growth?** Do business units expect significant growth in Standard channels? If so, break them up (remember the 100k limit per Team).
* **Too many Owners?** Ideal is 2 (Primary + Backup). If > 3, split the team or demote owners to members.
* **Shared Channels Opportunity?** Can we create Shared channels to anticipate collaboration needs?

## Appendix A: MS Teams and SharePoint Site’s Architecture
> **[IMAGE CONTEXT: Figure 9]**
> Diagram depicting the SharePoint site architecture that exists behind Teams and private channels.

## Appendix B: Microsoft Teams Policy: Allow Shared Channel Creation
To deploy Shared channels, a new MS Teams policy is required.
* **Policy Requirement:** Must allow creation of shared channels.
* **Target Audience:** Service Desk, Designated IT group, the migration partner migration team.

> **[IMAGE CONTEXT: Figure 10]**
> Screenshot showing Global Team Policy has "Create shared channels" disabled. A new policy must be made for the specific groups listed above.

## Appendix C: Governance Requirements for Teams with Member Sharing Enabled

**Ongoing Access Reviews (Quarterly - Recommended):**
* Review cross-team shares created by members.
* Validate recipients still require access.
* Remove expired shares.
* Verify no inappropriate sharing (entire libraries/channels).
* Confirm only individual files/folders are shared.

**Semi-Annual Sensitivity Label Audits (Every 6 Months - Recommended):**
* Re-validate sensitivity labels.
* Check for new Confidential/Restricted content.
* **Action:** If Confidential content is found, move to a private channel OR disable member sharing immediately.

**Responsibility:** Team Owners are primarily responsible.

## Appendix D: Consider Using More Standalone Sites
Consider using standalone SharePoint sites (not connected to Teams) to cut down on the number of Teams.

> **[IMAGE CONTEXT: Figure 11]**
> Decision tree showing:
> * Do you need real-time chat? **No** -> Are files sensitive? **No** -> Create **Communication Site**.
> * Do you need real-time chat? **No** -> Are files sensitive? **Yes** -> Create **SharePoint Site** (M365 Group with AD Security Membership).
> * Do you need real-time chat? **Yes** -> Create **New Team**.

* **Advantage:** Reduces Team/Channel sprawl.
* **Note:** Most channels are not used for conversation without training. Standalone sites can be promoted to a Team later if needed.
* **Sharing:** Sharing on standalone sites is the same as Teams; owners can share, and members can share if content is not restricted.

### Hub Sites
To help discovery, associate Teams and Standalone sites with a Hub site.

> **[IMAGE CONTEXT: Figure 12]**
> Diagram showing Hubs and Spokes architecture.

## Appendix E: Visual Indicators for Member Sharing
A SharePoint text webpart should be used as a visual indicator on the site.

**Required Information:**
* Sharing for members: Allowed/Not Allowed
* Document classification
* Channel/Team expiration date (if applicable)

> **[IMAGE CONTEXT: Figure 13]**
> Screenshot of a SharePoint site "Documents" view. On the right, a dark banner serves as the Visual Indicator.
> Text reads:
> * Sharing for members: ✅ Allowed
> * Document classification: Internal
> * Channel will be deleted on: 1 April, 2026
> * **Owners:** Jane Doe, Office 365 Architect

## Appendix F: Analysis of Previously Migrated Teams
All migrated teams currently have member sharing disabled. They can be retroactively enabled if safe.

> **[IMAGE CONTEXT: Figure 14]**
> Decision Tree for retroactive assessment.
> Similar logic to Pre-Migration: Check sensitivity -> Check Need -> Enable Sharing or Create Shared Channel.

**Retroactive Assessment Process:**
1.  **Analyze:** Sensitivity labels, membership, private channels, and sharing patterns.
2.  **Business Validation:** Contact owners. Ask if they need to share files with other departments and how they currently do it.
3.  **Apply Decision:** Use Figure 14 logic.
4.  **Shared Channel Requests:** Handle as separate Service Desk tickets.

**Implementation for Enabling Member Sharing:**
* Enable member sharing (no ticket needed).
* Add visual indicator.
* Communicate to owners: explaining the change, governance expectations, and that confidential docs must be moved to private channels.
* Provide training.

**Implementation for Shared Channel Requests:**
* Requires Service Desk ticket.
* Update MS Teams policies to allow specific groups to create them.
* Create channel, assign Owner, and configure with **member sharing disabled**.