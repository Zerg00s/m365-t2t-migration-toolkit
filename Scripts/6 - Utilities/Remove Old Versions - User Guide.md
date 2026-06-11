# SharePoint Version Cleanup Tool - User Guide

## What Does This Tool Do?

This PowerShell script cleans up old versions of SharePoint files to free up storage space. It can preview what will be deleted before making any changes.

---

## Before You Start

**You Need:**
- Site Owner or Site Collection Admin permissions on SharePoint sites
- List of SharePoint site URLs you want to clean up
---

## How to Use

### Step 1: Prepare Your Site List

1. Open the file **Sites.csv** in Excel or Notepad
2. Replace the example URLs with your actual SharePoint site URLs
3. Save the file

**Example:**
```
SiteURL
https://yourcompany.sharepoint.com/sites/ProjectA
https://yourcompany.sharepoint.com/sites/HR
https://yourcompany.sharepoint.com/sites/Finance
```

### Step 2: Run the Script

1. Right-click **Remove-OldVersions.ps1** 
2. Select **Run with PowerShell**

### Step 3: Answer the Questions

The script will ask you 3 questions:

**Question 1: How many versions to keep per file?**
- **Default: 50** (recommended)
- Lower number = more cleanup, less history
- Higher number = less cleanup, more history

**Question 2: Delete versions older than how many days?**
- **Default: 180 days (6 months)** (recommended)
- Versions older than this will be deleted

**Question 3: What mode do you want?**
- **Option 1 - REPORTING MODE (Recommended first time)**
  - Shows what WOULD be deleted
  - Makes NO changes
  - Generates a report
  
- **Option 2 - DELETION MODE (Use after reviewing report)**
  - Actually deletes versions
  - Changes are PERMANENT

### Step 4: Confirm and Run

1. Review the summary of your choices
2. Review the list of sites
3. Type **Y** to proceed
4. Sign in to SharePoint when the browser opens
5. Wait for the script to finish

### Step 5: Review the Report

When complete, you'll get an Excel file with the results showing:
- How many versions were found
- How many versions were deleted (or would be deleted)
- Storage space freed up

---

## How It Works

A file version gets deleted if **EITHER** of these is true:
1. It's older than the number of days you specified (e.g., 180 days)
2. It's beyond the version count you specified (e.g., more than 50 versions old)

**What Gets Deleted:**
- Old versions of files and documents

**What NEVER Gets Deleted:**
- The current/latest version
- Folders
- The actual files themselves

---

## Important Safety Notes

⚠️ **ALWAYS run in REPORTING MODE first!**
- See what will be deleted before actually deleting anything
- Review the Excel report
- Share with your team if needed

⚠️ **Version deletions are PERMANENT**
- Once deleted, you cannot get them back
- Make sure you understand what will be deleted

✅ **The current version is always safe**
- The script never deletes the current version of a file
- Only old versions are removed

---

## Quick Reference Guide

### Recommended Settings for Different Scenarios

| Scenario | Max Versions | Age (Days) | When to Use |
|----------|--------------|------------|-------------|
| **Light cleanup** | 100 | 365 | First time, be conservative |
| **Normal cleanup** | 50 | 180 | Most common use case |
| **Aggressive cleanup** | 10 | 90 | High storage pressure |

### Common Questions

**Q: Will this delete my files?**  
A: No, only old versions. Your current files are safe.

**Q: Can I undo this?**  
A: No, deletions are permanent. That's why you run REPORTING MODE first.

**Q: How long does it take?**  
A: Usually 5-30 minutes per site, depending on size.

**Q: What if I make a mistake?**  
A: The script asks for confirmation before doing anything. You can press Ctrl+C to stop at any time.

---

## Troubleshooting

**Problem: "Access denied" error**  
Solution: You need Site Owner or Site Collection Admin permissions. 

**Problem: Script is taking a long time**  
Solution: Large sites take longer. Be patient or run during off-peak hours.

---

## Best Practices

1. ✅ **Test first** - Run REPORTING MODE before deletion
2. ✅ **Start small** - Try one site first to understand the process
---

