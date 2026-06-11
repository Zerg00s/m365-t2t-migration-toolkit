# Migration Banner v2

## Screenshot 1
![](Screenshot.png)

## Screenshot 2
![alt text](Screenshot2.png)

## Files

### PowerShell Scripts (in `/Scripts`)

| Script | Purpose |
|--------|---------|
| `1-Prepare-MigrationFolders.ps1` | Reads master CSV, creates site-specific CSVs in `/Output` folder |
| `2-Upload-MigrationCSVs.ps1` | Uploads each site's CSV to its SiteAssets library |
| `3-Add-MigrationBanner.ps1` | Adds JS ScriptLink to each site (first-time deployment) |
| `4-Update-MigrationBanner.ps1` | Re-uploads CSVs + updates JS link with new version (cache bust) |
| `5-Remove-MigrationBanner.ps1` | Removes ScriptLink from all sites (rollback) |

### JavaScript

`Banner-script.js` - The banner itself. Upload to a central location accessible by all sites.

**Config options at top of file:**
- `expirationYear/Month/Day` - When banner stops showing (default: 2099-12-31)
- `bannerTitle` - Header text
- `csvFileName` / `csvLibrary` - Where to look for site-specific CSV

## Deployment Steps

### First-Time Setup

1. **Update master CSV** (`ListsMigrationMapping.csv`) with all mappings

2. **Upload `Banner-script.js`** to central location (e.g., root site's SiteAssets)

3. **Update script variables:**
   - Script 1: `$MasterCSVPath` - path to your master CSV
   - Scripts 3 & 4: `$CentralJsUrl` - URL where you uploaded the JS file

4. **Run scripts in order:**
   ```
   1-Prepare-MigrationFolders.ps1  → Creates /Output with site-specific CSVs
   2-Upload-MigrationCSVs.ps1      → Uploads CSVs to SharePoint
   3-Add-MigrationBanner.ps1       → Enables banner on all sites
   ```

### Updating (after CSV or JS changes)

1. If CSV changed: Re-run `1-Prepare-MigrationFolders.ps1`
2. Increment `$Version` in `4-Update-MigrationBanner.ps1`
3. Run `4-Update-MigrationBanner.ps1`

### Rollback

Run `5-Remove-MigrationBanner.ps1`

## CSV Format

```
SourceSite,SourceList,SourceListURL,DestSite,DestList,DestListURL,DestPath
```

- `SourceSite` - Full URL of source subsite (used for grouping)
- `SourceList` - Display name shown in banner
- `SourceListURL` - Link for "Current Location"
- `DestList` - Display name shown in banner
- `DestListURL` - Link for "New Location"
- `DestPath` - Subfolder path (optional, shown as "/ subfolder")
