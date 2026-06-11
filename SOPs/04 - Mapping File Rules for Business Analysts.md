# Mapping File Rules for Business Analysts

This document contains all the rules that must be followed when creating or updating the Migration Mapping File. Following these rules will ensure the file passes validation and the migration proceeds smoothly.

---

## Table of Contents

1. [Structure Sheet Rules](#structure-sheet-rules)
2. [File Share Sheet Rules](#file-share-sheet-rules)
3. [SPO (SharePoint On-Prem) Sheet Rules](#spo-sharepoint-on-prem-sheet-rules)
4. [Desktop & OneDrive Sheet Rules](#desktop--onedrive-sheet-rules)
5. [Container Type Selection Guide](#container-type-selection-guide)
6. [Member Sharing Rules](#member-sharing-rules)
7. [Quick Reference Tables](#quick-reference-tables)

---

## Structure Sheet Rules

### Naming Rules

| Rule | Severity | Description |
|------|----------|-------------|
| **Maximum Name Length** | ERROR | Team and Channel names must not exceed **50 characters** |
| **Recommended Channel Name Length** | WARNING | Channel names should be **28 characters or less** for better display in Teams |
| **No Ampersand Character** | WARNING | The `&` character is not supported in Teams names and will be replaced with "and" |
| **Unique Names Required** | ERROR | Each Team/Department name must be unique across the entire Structure sheet |

### Team Site Rules

| Rule | Severity | Description |
|------|----------|-------------|
| **No Team Association** | ERROR | Team Sites must NOT have a value in the "Team Association" column |
| **Best Practice: Few Owners** | RECOMMENDED | Teams should have no more than 3 Owners (ideally 1-2 primary owners) |

### Channel Rules (Private, Shared, Standard)

| Rule | Severity | Description |
|------|----------|-------------|
| **Team Association Required** | ERROR | All channels (Private, Shared, Standard) MUST have a Team Association value |
| **Valid Team Reference** | ERROR | The Team Association must reference a Team that exists in the Structure sheet AND appears BEFORE the channel row |
| **Private Channel Limit** | WARNING | Do not exceed **22 private channels** per Team (Microsoft limit is 30, but leave room for growth) |

### Member Sharing Rules

| Rule | Severity | Description |
|------|----------|-------------|
| **Standard Channel Sharing Inheritance** | ERROR | Standard Channels must have the same "Allow Member Sharing" value as their parent Team |
| **Private/Shared Channel Sharing** | WARNING | Private and Shared Channels should have "Allow Member Sharing" set to **No** |
| **Sensitive Content + Sharing** | WARNING | Teams containing Confidential or Restricted content should NOT have member sharing enabled |

---

## File Share Sheet Rules

### Required Fields

| Rule | Severity | Description |
|------|----------|-------------|
| **Migration Status Required** | ERROR | Every row with a SourceURL must have a Migration Status value |
| **Sensitivity Required** | ERROR | Sensitivity must have a value for all rows |
| **Destination Required for Migration** | ERROR | If Migration Status = "Yes", the Destination field must have a value |
| **Team/Department Recommended** | WARNING | Team/Department should be populated for tracking purposes |
| **Retention Recommended** | WARNING | Retention (Content-Type) should be populated when Migration Status = "Yes" |

### Source Path Rules

| Rule | Severity | Description |
|------|----------|-------------|
| **Valid UNC Path** | ERROR | SourceURL must be a valid UNC path starting with `\\` |
| **No Duplicate Paths** | ERROR | Each SourceURL must be unique - no duplicates allowed |
| **No Nested Paths** | ERROR | If two folders have a parent-child relationship (one contains the other), only ONE can have Migration Status = "Yes". Migrating both will cause duplicate data. |
| **Folder Must Exist** | ERROR | Migration Status = "Folder Missing" indicates the source folder cannot be found |
| **Empty Folders** | WARNING | Migration Status = "Empty Folder" indicates no files to migrate |

### Destination Rules

| Rule | Severity | Description |
|------|----------|-------------|
| **Destination Must Exist in Structure** | ERROR | The Destination value must match a Team/Department name in the Structure sheet |
| **Case Sensitivity** | WARNING | Destination names should match the exact case used in the Structure sheet |

### Content-Based Restrictions

| Rule | Severity | Description |
|------|----------|-------------|
| **Sensitive Content Destination** | ERROR | Folders with Sensitivity = "Confidential" or "Restricted" **cannot** be migrated to a Standard Channel. Use a Team Site or Private Channel instead. |
| **Large Folder Destination** | ERROR | Folders with more than **10,000 files** **cannot** be migrated to a Standard Channel. Use a Team Site or Private Channel instead. |

---

## SPO (SharePoint On-Prem) Sheet Rules

### Required Fields

| Rule | Severity | Description |
|------|----------|-------------|
| **Destination Required** | ERROR | Destination must be populated when Migration Status = "Yes" |
| **Sensitivity Required** | ERROR | Sensitivity must be populated |
| **Retention Required** | ERROR | Retention (Content-type) must be populated |
| **Set to Read Only Required** | ERROR | "Set to Read Only" must be populated |

### Source Rules

| Rule | Severity | Description |
|------|----------|-------------|
| **No Duplicate Sources** | ERROR | Each combination of SourceSite + SourceList must be unique |

### Destination Rules

| Rule | Severity | Description |
|------|----------|-------------|
| **Destination Must Exist in Structure** | ERROR | The Destination value must match a Team/Department name in the Structure sheet |

### Content Type Restrictions

| Rule | Severity | Description |
|------|----------|-------------|
| **Lists Cannot Go to Standard Channels** | ERROR | SharePoint Lists (CopyCommand = "List" or SourceSite contains "/Lists/") **cannot** be migrated to Standard Channels. Use a Team Site or Private Channel instead. |
| **Sensitive Content Destination** | ERROR | Content with Sensitivity = "Confidential" or "Restricted" **cannot** be migrated to a Standard Channel |
| **MicroFeed Not Supported** | WARNING | MicroFeed lists are not supported for migration |
| **Workflow Tasks Not Supported** | WARNING | Workflow Tasks lists cannot be migrated |
| **Pages in Separate File** | WARNING | Pages and Site Pages should be documented in a separate pages master file |

---

## Desktop & OneDrive Sheet Rules

| Rule | Severity | Description |
|------|----------|-------------|
| **Desktop Location Required** | ERROR | When Migrate = "Yes", DesktopLocation must have a value |
| **G Drive Location Required** | ERROR | When Migrate = "Yes", GDriveLocation must have a value |

---

## Container Type Selection Guide

Use this guide to determine the correct destination container type for your content.

### When to Use Team Site

Use a Team Site when:
- Content has a specific sensitivity label (Confidential/Restricted)
- Content has custom metadata
- Document library has more than 10,000 files
- Content includes SharePoint Lists
- Content includes Pages (Wiki, Webpart, Publishing)
- Content includes a Home Page (Default.aspx)

### When to Use Private Channel

Use a Private Channel when:
- Content has a specific sensitivity label (Confidential/Restricted)
- Content needs restricted access within a Team
- Content has custom metadata
- Document library has more than 10,000 files
- Content includes SharePoint Lists
- You need separate retention or sensitivity from the parent Team

**Limitation:** Maximum of 30 private channels per Team

### When to Use Standard Channel

Use a Standard Channel **only** when ALL of the following are true:
- Content is a regular document library or folder
- No specific sensitivity requirements (Internal only)
- Fewer than 10,000 files
- No custom content types or metadata required
- No Lists to migrate
- No Pages to migrate

**Limitations of Standard Channels:**
- Cannot house document libraries or lists
- Cannot house pages
- Cannot have separate retention or sensitivity labels
- All Standard Channels share the same sensitivity label
- All documents accessible to ALL Team members
- Combined limit of 100,000 documents across ALL standard channels in a Team

### When to Use Shared Channel

Use a Shared Channel when:
- Up to 3 specific teams need ALL documents for editing (not just read-only)
- Cross-team collaboration on the same documents is required

**Important:** Shared Channels must always have member sharing DISABLED.

---

## Member Sharing Rules

### Decision Tree for Member Sharing

```
Does the Team contain Confidential or Restricted documents?
├── YES → Disable Member Sharing for the entire Team
│         Move confidential content to Private Channels if possible
│
└── NO  → Is cross-team sharing needed?
          ├── YES → Enable Member Sharing
          └── NO  → Enable or Disable based on preference
```

### Key Principles

1. **Member sharing is all-or-nothing for Standard Channels** - If enabled on the Team, all Standard Channels allow sharing. If one Standard Channel has sensitive content, disable sharing for the entire Team.

2. **Private and Shared Channels must be locked down** - Always disable member sharing on Private and Shared Channels.

3. **Confidential content placement** - Whenever possible, place confidential and restricted documents in Private Channels to allow member sharing on the rest of the Team.

---

## Quick Reference Tables

### What Can Go Where?

| Source Content Type | Team Site | Private Channel | Standard Channel |
|---------------------|:---------:|:---------------:|:----------------:|
| Regular Document Library | Yes | Yes | Yes |
| Library with specific Sensitivity | Yes | Yes | **No** |
| Library with custom metadata | Yes | Yes | **No** |
| Library with 10,000+ files | Yes | Yes | **No** |
| Pages Library | Yes | Yes | **No** |
| Home Page | Yes | Yes | **No** |
| SharePoint List | Yes | Yes | **No** |
| Regular folder (File Share) | Yes | Yes | Yes |
| Folder with specific Sensitivity | Yes | Yes | **No** |
| Folder with 10,000+ files | Yes | Yes | **No** |

### Validation Error Quick Reference

| Error Message | How to Fix |
|---------------|------------|
| Name Length Exceeded | Shorten the Team/Channel name to 50 characters or less |
| Duplicate Name | Use a unique name for each Team and Channel |
| Team Site Association Rule | Remove the Team Association value from the Team Site row |
| Channel Association Required | Add the parent Team name to the Team Association column |
| Orphaned Channel | Ensure the Team Association references a Team that appears earlier in the sheet |
| Standard Channel Sharing Mismatch | Match the Standard Channel's sharing setting to its parent Team |
| Invalid UNC Path | Ensure SourceURL starts with `\\` |
| Duplicate SourceURL | Remove duplicate rows or mark one as "No" for migration |
| Nested Path - Duplicate Data | Mark only the parent OR child folder for migration, not both |
| Sensitivity Required | Add a Sensitivity value (Internal, Confidential, Restricted) |
| Destination Required for Migration | Add a Destination value from the Structure sheet |
| Destination Not in Structure | Verify the Destination matches a name in the Structure sheet exactly |
| Sensitivity vs Site Type Mismatch | Change Destination to a Team Site or Private Channel |
| Folder Too Large for Standard Channel | Change Destination to a Team Site or Private Channel |
| List to Standard Channel | Change Destination to a Team Site or Private Channel |

### Volume Limits Summary

| Container | Limit | Consequence |
|-----------|-------|-------------|
| Standard Channels (combined per Team) | 100,000 documents | Instability and breakage |
| Private Channels per Team | 30 maximum | Cannot create more channels |
| Single Document Library | 100,000 files | Performance issues |
| Lists/Libraries per Team or Channel | 15-20 recommended | Navigation difficulty |
| Single folder to Standard Channel | 10,000 files max | Use Team Site or Private Channel |

---

## Consistency Rules

### Cross-Sheet Validation

The validation script also checks for consistency across sheets:

1. **Destination Sensitivity Consistency** - All rows going to the same Destination should have the same Sensitivity value
2. **Destination Retention Consistency** - All rows going to the same Destination should have the same Retention value
3. **Team/Department Cross-Reference** - Values in File Share and SPO sheets must exist in the Structure sheet

---

## Before Submitting Your Mapping File

Run through this checklist:

- [ ] All Team and Channel names are 50 characters or less
- [ ] All Channel names are ideally 28 characters or less
- [ ] No duplicate Team/Department names exist
- [ ] All Channels have a valid Team Association
- [ ] Teams appear in the sheet BEFORE their associated Channels
- [ ] Private Channel count per Team is under 22
- [ ] Member sharing is disabled for Private and Shared Channels
- [ ] Sensitive content is NOT going to Standard Channels
- [ ] Large folders (10,000+ files) are NOT going to Standard Channels
- [ ] SharePoint Lists are NOT going to Standard Channels
- [ ] All SourceURLs are unique (no duplicates)
- [ ] No nested parent-child folders are both marked for migration
- [ ] All required fields are populated
- [ ] Destinations exist in the Structure sheet with exact case matching
