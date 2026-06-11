# ======================================================================================= #
#                                  VARIABLES
# ======================================================================================= #
$ErrorActionPreference = "Stop"
$ExcelFile = "C:\Migration\Scripts\1-PE\All Contoso SPO Sites Source.xlsx"

$SharePointAdminCenterURL = "https://Contoso-admin.sharepoint.com"
$AdministratorAccount = "svc-migration@contoso.onmicrosoft.com"

# $SharePointAdminCenterURL = "https://fabrikam-admin.sharepoint.com"
# $AdministratorAccount = "svc-migration@fabrikam.onmicrosoft.com"
# ======================================================================================= #

if (-not (Get-Module -Name ImportExcel -ListAvailable)) {
    Install-Module -Name ImportExcel -Scope CurrentUser -Force
}

if (-not (Get-Module -Name MicrosoftTeams -ListAvailable)) {
    Install-Module -Name MicrosoftTeams -Force -AllowClobber -Scope CurrentUser
}


Import-Module ImportExcel


$ErrorActionPreference = "Stop"


# Import data from Excel file
$rows = Import-Excel -Path $ExcelFile -WorksheetName "Sites"
$filteredRows = $rows | Where-Object {$_.IsGroupConnected -eq "YES" -and $_.Decision -ne "Do not migrate"}
# $filteredRows = $rows | Where-Object { $_.'URL' -ne "" -and $_.'URL' -ne $null -and $_.Decision -ne "Do not migrate"}

Write-Host "$($rows.Count) Total sites found" -ForegroundColor Cyan
Write-Host "$($filteredRows.Count) sites found" -ForegroundColor Yellow


Connect-MicrosoftTeams

Connect-SPOService -Url "https://Contoso-admin.sharepoint.com"
# Connect-SPOService -Url "https://fabrikam-admin.sharepoint.com"

for ($i = 0; $i -lt $filteredRows.Count; $i++) {
    $row = $filteredRows[$i]
    $SiteTitle = $row.'Title'
    $SourceSiteUrl = $row.URL
    # $TargetSiteUrl = $row.'Target URL Lookup'
    # $TargetSiteUrl = $row.'Target URL'
    $GroupId = $row.GroupId
   
    $TaskName = "$($i + 1) / $($FilteredRows.Count) | $TargetSiteUrl  | $($row.StorageUsageCurrentGB) GB " 
    $TaskNameTrimmed = $TaskName.Substring(0, [math]::Min($TaskName.Length, 200))
    Write-Host $TaskName -ForegroundColor Green

    try{    
        Add-TeamUser -GroupId $GroupId -User "svc-migration@contoso.onmicrosoft.com" -Role Owner 
        Add-TeamUser -GroupId $GroupId -User "svc-linkfixer.source1@contoso.onmicrosoft.com" -Role Owner 
        Add-TeamUser -GroupId $GroupId -User "svc-linkfixer.source2@contoso.onmicrosoft.com" -Role Owner 
        Add-TeamUser -GroupId $GroupId -User "svc-linkfixer.source3@contoso.onmicrosoft.com" -Role Owner 

        Set-SPOUser -site $SourceSiteUrl -LoginName 'svc-migration@contoso.onmicrosoft.com' -IsSiteCollectionAdmin $True
        Set-SPOUser -site $SourceSiteUrl -LoginName 'svc-linkfixer.source1@contoso.onmicrosoft.com' -IsSiteCollectionAdmin $True
        Set-SPOUser -site $SourceSiteUrl -LoginName 'svc-linkfixer.source2@contoso.onmicrosoft.com' -IsSiteCollectionAdmin $True
        Set-SPOUser -site $SourceSiteUrl -LoginName 'svc-linkfixer.source3@contoso.onmicrosoft.com' -IsSiteCollectionAdmin $True

        # Set-SPOUser -site $TargetSiteUrl -LoginName 'svc-migration@fabrikam.onmicrosoft.com'  -IsSiteCollectionAdmin $True
        # Set-SPOUser -site $TargetSiteUrl -LoginName 'svc-migration2@fabrikam.onmicrosoft.com' -IsSiteCollectionAdmin $True
        # Set-SPOUser -site $TargetSiteUrl -LoginName 'svc-migration3@fabrikam.onmicrosoft.com' -IsSiteCollectionAdmin $True
        # Set-SPOUser -site $TargetSiteUrl -LoginName 'svc-migration4@fabrikam.onmicrosoft.com' -IsSiteCollectionAdmin $True
        # Set-SPOUser -site $TargetSiteUrl -LoginName 'svc-migration5@fabrikam.onmicrosoft.com' -IsSiteCollectionAdmin $True
        
        # Set-SPOSite $TargetSiteUrl -DenyAddAndCustomizePages $True
        # Set-SPOSite $TargetSiteUrl -DenyAddAndCustomizePages $False
    }catch{
        Write-Host "Failed" -ForegroundColor Red
    }
   
}


