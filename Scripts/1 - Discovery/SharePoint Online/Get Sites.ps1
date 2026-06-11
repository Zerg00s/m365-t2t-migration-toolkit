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

Connect-SPOService -Url https://contoso-admin.sharepoint.com

$SPOSites = Get-SPOSite -Limit All 
Write-Host "Sites: $($SPOSites.Count)"

$Results = @()
foreach($site in $SPOSites ){
    $Result = New-Object PSObject
    $Result | Add-Member -MemberType NoteProperty -Name "Title" -Value $site.Title
    $Result | Add-Member -MemberType NoteProperty -Name "GroupId" -Value $site.GroupId
    $Result | Add-Member -MemberType NoteProperty -Name "RelatedGroupId" -Value $site.RelatedGroupId
    $Result | Add-Member -MemberType NoteProperty -Name "Url" -Value $site.Url
    $Result | Add-Member -MemberType NoteProperty -Name "Template" -Value $site.Template
    $Result | Add-Member -MemberType NoteProperty -Name "TeamsChannelType" -Value $site.TeamsChannelType
    $Result | Add-Member -MemberType NoteProperty -Name "IsTeamsConnected" -Value $site.IsTeamsConnected 
    $Result | Add-Member -MemberType NoteProperty -Name "IsTeamsChannelConnected" -Value $site.IsTeamsChannelConnected 
    $Result | Add-Member -MemberType NoteProperty -Name "IsStandaloneSite" -Value if($site.GroupId -eq "00000000-0000-0000-0000-000000000000" -and $site.RelatedGroupId -eq "00000000-0000-0000-0000-000000000000"){$site.IsStandaloneSite -eq $true} { "Yes" } else { "No" }
    $Result | Add-Member -MemberType NoteProperty -Name "IsGroupConnected" -Value if($site.GroupId -ne "00000000-0000-0000-0000-000000000000") { "Yes" } else { "No" }
    $Result | Add-Member -MemberType NoteProperty -Name "LockState" -Value $site.LockState
    $Result | Add-Member -MemberType NoteProperty -Name "Status" -Value $site.Status
    $Result | Add-Member -MemberType NoteProperty -Name "LocaleId" -Value $site.LocaleId
    $Result | Add-Member -MemberType NoteProperty -Name "IsHubSite" -Value $site.IsHubSite
    $Result | Add-Member -MemberType NoteProperty -Name "WebsCount" -Value $site.WebsCount
    # $Result | Add-Member -MemberType NoteProperty -Name "StorageUsageCurrent" -Value $site.StorageUsageCurrent
    $Result | Add-Member -MemberType NoteProperty -Name "StorageUsageCurrentGB" -Value ($site.StorageUsageCurrent / 1024)
    $Result | Add-Member -MemberType NoteProperty -Name "CreatedTime" -Value $site.CreatedTime
    $Result | Add-Member -MemberType NoteProperty -Name "SharingCapability" -Value $site.SharingCapability    

    $Results += $Result
}


# TODO: Set the output folder path
# Set-Location "C:\XXXX"

$Results | Export-Excel -Path ".\All SPO Sites Source.xlsx" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow





