Set-Location "C:\Migration\PowerShell Scripts\Post-migration validation"
# =================================================================#
# Purpose: Get list item counts from SOURCE sites (interactive auth)
# Auth:    Connect-PnPOnline -UseWebLogin
# =================================================================#
# Prerequisites:
if (!(Get-Module -ListAvailable -Name PnP.PowerShell)) {
    Install-Module PnP.PowerShell -Scope CurrentUser -AllowClobber
}
if (!(Get-Module -ListAvailable -Name ImportExcel)) {
    Install-Module ImportExcel -Scope CurrentUser -AllowClobber
}

# =================================================================#
# VARIABLES SECTION - CONFIGURE THESE VALUES
# =================================================================#
$MappingFile = ".\Mapping.xlsx"                          # Input mapping file
$OutputFile  = ".\SourceListCounts.xlsx"                 # Output report
# =================================================================#

# =================================================================#
# EXCLUDED LISTS - Matching SharePoint Manager exclusions
# =================================================================#
$ExcludedLists = @(
    "MicroFeed"
    "Style Library"
    "appdata"
    "TaxonomyHiddenList"
    "Composed Looks"
    "Master Page Gallery"
    "Solution Gallery"
    "Theme Gallery"
    "Web Part Gallery"
    "Workflow Tasks"
    "User Information List"
    "Converted Forms"
    "Customized Reports"
    "Form Templates"
    "Content type publishing error log"
    "Team Message History"
    "Channel Settings"
    "Site Assets"
)
# =================================================================#

# Read mapping file - get unique source URLs
$Mapping = Import-Excel -Path $MappingFile -WorksheetName "All Sites"
$SourceUrls = $Mapping | ForEach-Object { $_.URL } | Where-Object { $_ } | ForEach-Object { $_ -replace '^http://', 'https://' } | Select-Object -Unique
Write-Host "Found $($SourceUrls.Count) unique source sites to process" -ForegroundColor Cyan

$Results = @()
$i = 0

foreach ($siteUrl in $SourceUrls) {
    $i++
    Write-Host "`n[$i / $($SourceUrls.Count)] $siteUrl" -ForegroundColor Cyan

    try {
        Connect-PnPOnline -Url $siteUrl -UseWebLogin
        $web = Get-PnPWeb
        $lists = Get-PnPList | Where-Object {
            -not $_.Hidden -and
            $_.Title -notin $ExcludedLists
        }

        Write-Host "  $($lists.Count) lists found" -ForegroundColor Green

        foreach ($list in $lists) {
            $Result = New-Object PSObject
            $Result | Add-Member -MemberType NoteProperty -Name "SiteUrl"       -Value $siteUrl
            $Result | Add-Member -MemberType NoteProperty -Name "SiteTitle"     -Value $web.Title
            $Result | Add-Member -MemberType NoteProperty -Name "ListTitle"     -Value $list.Title
            $Result | Add-Member -MemberType NoteProperty -Name "ListUrl"       -Value $list.RootFolder.ServerRelativeUrl
            $Result | Add-Member -MemberType NoteProperty -Name "BaseTemplate"  -Value $list.BaseTemplate
            $Result | Add-Member -MemberType NoteProperty -Name "ItemCount"     -Value $list.ItemCount
            $Results += $Result

            Write-Host "    $($list.Title): $($list.ItemCount) items" -ForegroundColor Gray
        }

        Disconnect-PnPOnline
    }
    catch {
        Write-Host "  ERROR: $($_.Exception.Message)" -ForegroundColor Red
        $Result = New-Object PSObject
        $Result | Add-Member -MemberType NoteProperty -Name "SiteUrl"       -Value $siteUrl
        $Result | Add-Member -MemberType NoteProperty -Name "SiteTitle"     -Value ""
        $Result | Add-Member -MemberType NoteProperty -Name "ListTitle"     -Value "N/A"
        $Result | Add-Member -MemberType NoteProperty -Name "ListUrl"       -Value ""
        $Result | Add-Member -MemberType NoteProperty -Name "BaseTemplate"  -Value ""
        $Result | Add-Member -MemberType NoteProperty -Name "ItemCount"     -Value 0
        $Results += $Result
    }
}

# =================================================================#
# Export
# =================================================================#
$ExcelParams = @{
    Path         = $OutputFile
    AutoSize     = $true
    AutoFilter   = $true
    FreezeTopRow = $true
    BoldTopRow   = $true
}

$Results | Export-Excel @ExcelParams -WorksheetName "Source Lists" -TableStyle Medium6

Write-Host "`n========================================" -ForegroundColor Green
Write-Host "Source report exported to: $OutputFile" -ForegroundColor Green
Write-Host "Total rows: $($Results.Count)" -ForegroundColor Green
Write-Host "========================================" -ForegroundColor Green
