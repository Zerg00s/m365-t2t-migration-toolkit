# =================================================================# 
# Purpose: Get all SharePoint Online Sites with useful metadata
# =================================================================#
# Prerequisites:
if (!(Get-Module -ListAvailable -Name Microsoft.Online.SharePoint.PowerShell)) {
    Install-Module Microsoft.Online.SharePoint.PowerShell -Scope CurrentUser -AllowClobber
}
if (!(Get-Module -ListAvailable -Name ImportExcel)) {
    Install-Module ImportExcel -Scope CurrentUser -AllowClobber
}

# =================================================================#
# VARIABLES SECTION - CONFIGURE THESE VALUES
# =================================================================#
$AdminUrl = "https://contoso-admin.sharepoint.com/"  # SharePoint Admin Center URL
$ExportPath = ".\All SPO Sites Source.xlsx"    # Output Excel file path
$DeepAndSlowProcessing = $false  # works a LOT slower but gets accurate WebsCount
# =================================================================#

Connect-SPOService -Url $AdminUrl
$SPOSites = Get-SPOSite -Limit All 
Write-Host "Sites: $($SPOSites.Count)" -ForegroundColor Yellow
$Results = @()

$HubSites = Get-SPOHubSite
Write-Host "Hub sites: $($HubSites.Count)" -ForegroundColor Green


# Group by RelatedGroupId to get private channel stats
$GroupedByRelatedGroupId = $SPOSites | Group-Object -Property RelatedGroupId
$PrivateChannelStats = @{}

foreach ($group in $GroupedByRelatedGroupId) {
    if ($group.Name -ne "00000000-0000-0000-0000-000000000000") {
        $totalSize = ($group.Group | Measure-Object -Property StorageUsageCurrent -Sum).Sum / 1024 # Convert MB to GB
        $privateChannelCount = ($group.Group | Where-Object { $_.TeamsChannelType -eq "PrivateChannel" }).Count
        
        $PrivateChannelStats[$group.Name] = @{
            "TeamName" = ($group.Group | Where-Object { $_.RelatedGroupId -eq $group.Name } | Select-Object -First 1).Title
            "PrivateChannelCount" = $privateChannelCount
            "TotalSizeGB" = $totalSize
        }
    }
}

$i = 0
foreach($site in $SPOSites) {
    if($DeepAndSlowProcessing){
        $site = Get-SPOSite -Identity $site.Url -Detailed
        Write-Host "$($i + 1) / $($SPOSites.Count) | $($site.Url)" -ForegroundColor Cyan
        $i++
    }
    $Result = New-Object PSObject
    $Result | Add-Member -MemberType NoteProperty -Name "Title" -Value $site.Title
    $Result | Add-Member -MemberType NoteProperty -Name "GroupId" -Value $site.GroupId
    $Result | Add-Member -MemberType NoteProperty -Name "RelatedGroupId" -Value $site.RelatedGroupId
    $Result | Add-Member -MemberType NoteProperty -Name "Url" -Value $site.Url
    $Result | Add-Member -MemberType NoteProperty -Name "Template" -Value $site.Template
    $Result | Add-Member -MemberType NoteProperty -Name "TeamsChannelType" -Value $site.TeamsChannelType
    $Result | Add-Member -MemberType NoteProperty -Name "IsTeamsConnected" -Value $site.IsTeamsConnected 
    $Result | Add-Member -MemberType NoteProperty -Name "IsTeamsChannelConnected" -Value $site.IsTeamsChannelConnected 
    
    $Result | Add-Member -MemberType NoteProperty -Name "IsStandaloneSite" -Value $(if ($site.GroupId -eq "00000000-0000-0000-0000-000000000000" -and $site.RelatedGroupId -eq "00000000-0000-0000-0000-000000000000") { "Yes" } else { "No" })
    $Result | Add-Member -MemberType NoteProperty -Name "IsGroupConnected" -Value $(if ($site.GroupId -ne "00000000-0000-0000-0000-000000000000") { "Yes" } else { "No" })
    $Result | Add-Member -MemberType NoteProperty -Name "LockState" -Value $site.LockState
    $Result | Add-Member -MemberType NoteProperty -Name "Status" -Value $site.Status
    $Result | Add-Member -MemberType NoteProperty -Name "LocaleId" -Value $site.LocaleId
    $HubSite = $HubSites | Where-Object {$_.SiteUrl -eq $Site.Url}
    $AssociatedHubSite = $HubSites | Where-Object { $_.ID -eq $site.HubSiteId }
    $Result | Add-Member -MemberType NoteProperty -Name "IsHubSite" -Value $($null -ne $HubSite) # IsHubSite property is bugged and always returns false
    $Result | Add-Member -MemberType NoteProperty -Name "HubAssociation" -Value $($AssociatedHubSite.Title)
    $Result | Add-Member -MemberType NoteProperty -Name "WebsCount" -Value $site.WebsCount
    
    # Format storage to 2 decimal points
    $Result | Add-Member -MemberType NoteProperty -Name "StorageUsageCurrentGB" -Value ([math]::Round($site.StorageUsageCurrent / 1024, 2))
    $Result | Add-Member -MemberType NoteProperty -Name "StorageQuotaGB" -Value ([math]::Round($site.StorageQuota / 1024, 2))
    $Result | Add-Member -MemberType NoteProperty -Name "CreatedTime" -Value $site.CreatedTime
    $Result | Add-Member -MemberType NoteProperty -Name "SharingCapability" -Value $site.SharingCapability    
    $Result | Add-Member -MemberType NoteProperty -Name "DefaultSharingLinkType" -Value $site.DefaultSharingLinkType    
    $Results += $Result
}

# Create summary data for dashboard
$TotalSites = $SPOSites.Count
$TeamsConnectedSites = ($SPOSites | Where-Object { $_.IsTeamsConnected -eq $true }).Count
$SharedChannels = ($SPOSites | Where-Object { $_.TeamsChannelType -eq "SharedChannel" }).Count
$PrivateChannels = ($SPOSites | Where-Object { $_.TeamsChannelType -eq "PrivateChannel" }).Count
$StandaloneSites = ($SPOSites | Where-Object { $_.GroupId -eq "00000000-0000-0000-0000-000000000000" -and $_.RelatedGroupId -eq "00000000-0000-0000-0000-000000000000" -and $_.Template -ne "RedirectSite#0" -and $_.Template -ne "APPCATALOG#0" }).Count
$GroupConnectedSites = ($SPOSites | Where-Object { $_.IsTeamsConnected -eq $false -and ($_.GroupId -ne "00000000-0000-0000-0000-000000000000") }).Count

# Calculate total size in GB for each category
$TotalSizeGB = [math]::Round(($SPOSites | Measure-Object -Property StorageUsageCurrent -Sum).Sum / 1024, 2) # Convert KB to GB
$TeamsConnectedSizeGB = [math]::Round(($SPOSites | Where-Object { $_.IsTeamsConnected -eq $true } | Measure-Object -Property StorageUsageCurrent -Sum).Sum / 1024, 2)
$SharedChannelsSizeGB = [math]::Round(($SPOSites | Where-Object { $_.TeamsChannelType -eq "SharedChannel" } | Measure-Object -Property StorageUsageCurrent -Sum).Sum / 1024, 2)
$PrivateChannelsSizeGB = [math]::Round(($SPOSites | Where-Object { $_.TeamsChannelType -eq "PrivateChannel" } | Measure-Object -Property StorageUsageCurrent -Sum).Sum / 1024, 2)
$StandaloneSitesSizeGB = [math]::Round(($SPOSites | Where-Object { $_.GroupId -eq "00000000-0000-0000-0000-000000000000" -and $_.RelatedGroupId -eq "00000000-0000-0000-0000-000000000000" -and $_.Template -ne "RedirectSite#0" -and $_.Template -ne "APPCATALOG#0" } | Measure-Object -Property StorageUsageCurrent -Sum).Sum / 1024, 2)
$GroupConnectedSizeGB = [math]::Round(($SPOSites | Where-Object { $_.IsTeamsConnected -eq $false -and ($_.GroupId -ne "00000000-0000-0000-0000-000000000000") } | Measure-Object -Property StorageUsageCurrent -Sum).Sum / 1024, 2)

# Create summary objects with both GB and TB values
$SummaryData = [PSCustomObject]@{
    'Metric' = 'Total Sites'
    'Count' = $TotalSites
    'Total Size (GB)' = $TotalSizeGB
    'Total Size (TB)' = [math]::Round($TotalSizeGB / 1024, 2)
}

$SummaryData2 = [PSCustomObject]@{
    'Metric' = 'Teams Connected Sites'
    'Count' = $TeamsConnectedSites
    'Total Size (GB)' = $TeamsConnectedSizeGB
    'Total Size (TB)' = [math]::Round($TeamsConnectedSizeGB / 1024, 2)
}

$SummaryData3 = [PSCustomObject]@{
    'Metric' = 'Shared Channels'
    'Count' = $SharedChannels
    'Total Size (GB)' = $SharedChannelsSizeGB
    'Total Size (TB)' = [math]::Round($SharedChannelsSizeGB / 1024, 2)
}

$SummaryData4 = [PSCustomObject]@{
    'Metric' = 'Private Channels'
    'Count' = $PrivateChannels
    'Total Size (GB)' = $PrivateChannelsSizeGB
    'Total Size (TB)' = [math]::Round($PrivateChannelsSizeGB / 1024, 2)
}

$SummaryData5 = [PSCustomObject]@{
    'Metric' = 'Standalone Sites'
    'Count' = $StandaloneSites
    'Total Size (GB)' = $StandaloneSitesSizeGB
    'Total Size (TB)' = [math]::Round($StandaloneSitesSizeGB / 1024, 2)
}

$SummaryData6 = [PSCustomObject]@{
    'Metric' = 'M365 Group Connected Sites (non-Teams)'
    'Count' = $GroupConnectedSites
    'Total Size (GB)' = $GroupConnectedSizeGB
    'Total Size (TB)' = [math]::Round($GroupConnectedSizeGB / 1024, 2)
}

# Create MS Teams stats - Filter for Teams connected sites only
$TeamsData = $SPOSites | Where-Object { $_.IsTeamsConnected -eq $true -and $_.GroupId -ne "00000000-0000-0000-0000-000000000000" } | ForEach-Object {
    [PSCustomObject]@{
        'Title' = $_.Title
        'Url' = $_.Url
        'GroupId' = $_.GroupId
        'Template' = $_.Template
        'StorageUsageCurrentGB' = [math]::Round($_.StorageUsageCurrent / 1024, 2)
        'StorageUsageCurrentTB' = [math]::Round($_.StorageUsageCurrent / 1024 / 1024, 2)
        'CreatedTime' = $_.CreatedTime
        'Status' = $_.Status
        'LockState' = $_.LockState
        'WebsCount' = $_.WebsCount
        'SharingCapability' = $_.SharingCapability
    }
}

# Create M365 Groups data - Filter for non-Teams Group connected sites
$M365GroupsData = $SPOSites | Where-Object { $_.IsTeamsConnected -eq $false -and $_.GroupId -ne "00000000-0000-0000-0000-000000000000" } | ForEach-Object {
    [PSCustomObject]@{
        'Title' = $_.Title
        'Url' = $_.Url
        'GroupId' = $_.GroupId
        'Template' = $_.Template
        'StorageUsageCurrentGB' = [math]::Round($_.StorageUsageCurrent / 1024, 2)
        'StorageUsageCurrentTB' = [math]::Round($_.StorageUsageCurrent / 1024 / 1024, 2)
        'CreatedTime' = $_.CreatedTime
        'Status' = $_.Status
        'LockState' = $_.LockState
        'WebsCount' = $_.WebsCount
        'SharingCapability' = $_.SharingCapability
    }
}

# Create Private Channels data
$PrivateChannelsData = $SPOSites | Where-Object { $_.TeamsChannelType -eq "PrivateChannel" } | ForEach-Object {
    [PSCustomObject]@{
        'Title' = $_.Title
        'Url' = $_.Url
        'RelatedGroupId' = $_.RelatedGroupId
        'Template' = $_.Template
        'StorageUsageCurrentGB' = [math]::Round($_.StorageUsageCurrent / 1024, 2)
        'StorageUsageCurrentTB' = [math]::Round($_.StorageUsageCurrent / 1024 / 1024, 2)
        'CreatedTime' = $_.CreatedTime
        'Status' = $_.Status
        'LockState' = $_.LockState
        'SharingCapability' = $_.SharingCapability
    }
}

# Create Standalone Sites data - Exclude RedirectSite#0 and APPCATALOG#0
$StandaloneSitesData = $SPOSites | Where-Object { 
    $_.GroupId -eq "00000000-0000-0000-0000-000000000000" -and 
    $_.RelatedGroupId -eq "00000000-0000-0000-0000-000000000000" -and
    $_.Template -ne "RedirectSite#0" -and
    $_.Template -ne "APPCATALOG#0"
} | ForEach-Object {
    [PSCustomObject]@{
        'Title' = $_.Title
        'Url' = $_.Url
        'Template' = $_.Template
        'StorageUsageCurrentGB' = [math]::Round($_.StorageUsageCurrent / 1024, 2)
        'StorageUsageCurrentTB' = [math]::Round($_.StorageUsageCurrent / 1024 / 1024, 2)
        'CreatedTime' = $_.CreatedTime
        'Status' = $_.Status
        'LockState' = $_.LockState
        'WebsCount' = $_.WebsCount
        'SharingCapability' = $_.SharingCapability
    }
}

# Create a filtered dataset for Shared Channels
$SharedChannelsData = $SPOSites | Where-Object { $_.TeamsChannelType -eq "SharedChannel" } | ForEach-Object {
    [PSCustomObject]@{
        'Title' = $_.Title
        'Url' = $_.Url
        'RelatedGroupId' = $_.RelatedGroupId
        'StorageUsageCurrentGB' = [math]::Round($_.StorageUsageCurrent / 1024, 2)
        'StorageUsageCurrentTB' = [math]::Round($_.StorageUsageCurrent / 1024 / 1024, 2)
        'CreatedTime' = $_.CreatedTime
        'Status' = $_.Status
        'LockState' = $_.LockState
        'SharingCapability' = $_.SharingCapability
    }
}

# Group sites by template to count how many sites use each template
$SiteTemplates = $SPOSites | Group-Object -Property Template | ForEach-Object {
    # Lookup table for template descriptions 
    $TemplateDescriptions = @{
        'ACCSRV#0' = 'Access Services Site'
        'ACCSVC#0' = 'Access Services Site Internal'
        'ACCSVC#1' = 'Access Services Site'
        'APP#0' = 'App Template'
        'APPCATALOG#0' = 'App Catalog Site'
        'BDR#0' = 'Document Center'
        'BICenterSite#0' = 'Business Intelligence Center'
        'BLANKINTERNET#0' = 'Publishing Site'
        'BLANKINTERNET#1' = 'Press Releases Site'
        'BLANKINTERNET#2' = 'Publishing Site with Workflow'
        'BLANKINTERNETCONTAINER#0' = 'Publishing Portal'
        'BLOG#0' = 'Blog'
        'CENTRALADMIN#0' = 'Central Admin Site'
        'CMSPUBLISHING#0' = 'Publishing Site'
        'COMMUNITY#0' = 'Community Site'
        'COMMUNITYPORTAL#0' = 'Community Portal'
        'DEV#0' = 'Developer Site'
        'EHS#1' = 'Team Site – SharePoint Online configuration (Legacy)'
        'EDISC#0' = 'eDiscovery Center'
        'EDISC#1' = 'eDiscovery Case'
        'ENTERWIKI#0' = 'Enterprise Wiki'
        'GLOBAL#0' = 'Global template'
        'GROUP#0' = 'Team Site (Office 365 Group)'
        'MPS#0' = 'Basic Meeting Workspace'
        'MPS#1' = 'Blank Meeting Workspace'
        'MPS#2' = 'Decision Meeting Workspace'
        'MPS#3' = 'Social Meeting Workspace'
        'MPS#4' = 'Multipage Meeting Workspace'
        'OFFILE#0' = '(obsolete) Records Center'
        'OFFILE#1' = 'Records Center'
        'OSRV#0' = 'Shared Services Administration Site'
        'POINTPUBLISHINGHUB#0' = 'Point Publishing Hub'
        'POINTPUBLISHINGPERSONAL#0' = 'Point Publishing Personal'
        'POINTPUBLISHINGTOPIC#0' = 'Video Channel'
        'POLICYCTR#0' = 'Compliance Policy Center'
        'PPSMASite#0' = 'PerformancePoint'
        'PRODUCTCATALOG#0' = 'Product Catalog'
        'PROFILES#0' = 'Profiles'
        'PROJECTSITE#0' = 'Project Site'
        'PWA#0' = 'Project Web App Site'
        'PWS#0' = 'Microsoft Project Site'
        'RedirectSite#0' = 'Redirect Site'
        'RedirectSite#1' = 'Redirect Site'
        'REVIEWCTR#0#1' = 'Review Center for Retention'
        'SGS#0' = 'Group Work Site'
        'SPS#0' = 'SharePoint Portal Server Site'
        'SPSCOMMU#0' = 'Community area template'
        'SPSMSITE#0' = 'Personalization Site'
        'SPSMSITEHOST#0' = 'My Site Host'
        'SPSNEWS#0' = 'News Site'
        'SPSNHOME#0' = 'News Site'
        'SPSPERS#0' = 'SharePoint Portal Server Personal Space'
        'SPSPERS#10' = 'Storage And Social SharePoint Portal Server Personal Space'
        'SPSPERS#2' = 'Storage And Social SharePoint Portal Server Personal Space'
        'SPSPERS#3' = 'Storage Only SharePoint Portal Server Personal Space'
        'SPSPERS#4' = 'Social Only SharePoint Portal Server Personal Space'
        'SPSPERS#5' = 'Empty SharePoint Portal Server Personal Space'
        'SPSPERS#6' = 'Storage And Social SharePoint Portal Server Personal Space'
        'SPSPERS#7' = 'Storage And Social SharePoint Portal Server Personal Space'
        'SPSPERS#8' = 'Storage And Social SharePoint Portal Server Personal Space'
        'SPSPERS#9' = 'Storage And Social SharePoint Portal Server Personal Space'
        'SPSPORTAL#0' = 'Collaboration Portal'
        'SPSREPORTCENTER#0' = 'Report Center'
        'SPSSITES#0' = 'Site Directory'
        'SPSTOC#0' = 'Contents area Template'
        'SPSTOPIC#0' = 'Topic area template'
        'SRCHCEN#0' = 'Enterprise Search Center'
        'SRCHCENTERLITE#0' = 'Basic Search Center'
        'SRCHCENTERLITE#1' = 'Basic Search Center'
        'SITEPAGEPUBLISHING#0' = 'Communication Site'
        'STS#0' = 'Classic Team Site'
        'STS#1' = 'Blank Site'
        'STS#2' = 'Document Workspace'
        'STS#3' = 'Modern Team Site'
        'TBH#0' = 'In-Place Hold Policy Center'
        'TENANTADMIN#0' = 'Tenant Admin Site'
        'TEAMCHANNEL#0' = 'Team Channel site'
        'TEAMCHANNEL#1' = 'Team Channel site'
        'visprus#0' = 'Visio Process Repository'
        'WIKI#0' = 'Wiki Site'
    }

    # Get the description for this template or use "Unknown" if not found
    $description = $TemplateDescriptions[$_.Name]
    if (-not $description) {
        $description = "Unknown Template Type"
    }

    # Calculate total storage for this template
    $totalStorageGB = [math]::Round(($_.Group | Measure-Object -Property StorageUsageCurrent -Sum).Sum / 1024, 2)
    
    [PSCustomObject]@{
        'Template ID' = $_.Name
        'Template Description' = $description
        'Count' = $_.Count
        'Total Storage (GB)' = $totalStorageGB
        'Total Storage (TB)' = [math]::Round($totalStorageGB / 1024, 2)
    }
} | Sort-Object -Property Count -Descending

# Export to Excel with multiple sheets
$ExcelParams = @{
    Path = $ExportPath
    AutoSize = $true
    AutoFilter = $true
    FreezeTopRow = $true
    BoldTopRow = $true
}

# Export main data
$Results | Export-Excel @ExcelParams -WorksheetName "Sites"

# Export summary dashboard with both GB and TB values
$SummaryData, $SummaryData2, $SummaryData3, $SummaryData4, $SummaryData5, $SummaryData6 | 
    Export-Excel @ExcelParams -WorksheetName "Summary" -TableStyle Medium6

# Export MS Teams statistics
if ($TeamsData.Count -gt 0) {
    $TeamsData | 
        Export-Excel @ExcelParams -WorksheetName "MS Teams" -TableStyle Medium6
}

# Export M365 Groups data
if ($M365GroupsData.Count -gt 0) {
    $M365GroupsData |
        Export-Excel @ExcelParams -WorksheetName "M365 Groups" -TableStyle Medium6
}

# Export Private Channels data
if ($PrivateChannelsData.Count -gt 0) {
    $PrivateChannelsData |
        Export-Excel @ExcelParams -WorksheetName "Private Channels" -TableStyle Medium6
}

# Export Standalone Sites data
if ($StandaloneSitesData.Count -gt 0) {
    $StandaloneSitesData |
        Export-Excel @ExcelParams -WorksheetName "Standalone Sites" -TableStyle Medium6
}

# Export Shared Channels data
if ($SharedChannelsData.Count -gt 0) {
    $SharedChannelsData |
        Export-Excel @ExcelParams -WorksheetName "Shared Channels" -TableStyle Medium6
}

# Export Site Templates data
if ($SiteTemplates.Count -gt 0) {
    $SiteTemplates |
        Export-Excel @ExcelParams -WorksheetName "Site Templates" -TableStyle Medium6
}

# Open the file
Write-Host "Report exported to: $ExportPath" -ForegroundColor Green
Invoke-Item (Split-Path $ExportPath -Parent)