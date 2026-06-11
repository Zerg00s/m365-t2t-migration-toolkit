# ======================================================================================= #
#                                  VARIABLES
# ======================================================================================= #
$ErrorActionPreference = "Stop"
$ExcelFile = "C:\Migration\Scripts\1-PE\All Contoso SPO Sites Source.xlsx"

# ======================================================================================= #

if (-not (Get-Module -Name ImportExcel -ListAvailable)) {
    Install-Module -Name ImportExcel -Scope CurrentUser -Force
}

if (-not (Get-Module -Name MicrosoftTeams -ListAvailable)) {
    Install-Module -Name MicrosoftTeams -Force -AllowClobber -Scope CurrentUser
}

# Define service accounts array for easier management
$ServiceAccounts = @(
    "svc-migration@contoso.onmicrosoft.com",
    "svc-linkfixer.source1@contoso.onmicrosoft.com",
    "svc-linkfixer.source2@contoso.onmicrosoft.com",
    "svc-linkfixer.source3@contoso.onmicrosoft.com"
)
   

# ======================================================================================= #

Import-Module ImportExcel

# Import data from Excel file
$rows = Import-Excel -Path $ExcelFile -WorksheetName "Sites"
$filteredRows = $rows | Where-Object {$_.TeamsChannelType -eq "PrivateChannel" -and $_.Decision -ne "Do not migrate"}

Write-Host "$($rows.Count) Total sites found" -ForegroundColor Cyan
Write-Host "$($filteredRows.Count) sites found" -ForegroundColor Yellow

# Connect to services
Connect-MicrosoftTeams

Connect-SPOService -Url "https://Contoso-admin.sharepoint.com"
# Connect-SPOService -Url "https://fabrikam-admin.sharepoint.com"

# Cache for storing team members to avoid duplicate additions
$TeamMembersCache = @{}

for ($i = 0; $i -lt $filteredRows.Count; $i++) {
    $row = $filteredRows[$i]
    $SiteTitle = $row.'Title'
    $SourceSiteUrl = $row.URL
    $TargetSiteUrl = $row.'Target URL Lookup'
    # $TargetSiteUrl = $row.'Target URL'
    $GroupId = $row.RelatedGroupId
   
    $TaskName = "$($i + 1) / $($FilteredRows.Count) | $TargetSiteUrl | $($row.StorageUsageCurrentGB) GB" 
    Write-Host $TaskName -ForegroundColor Green

    # Add service accounts as team owners (only once per team)
    if (-not $TeamMembersCache.ContainsKey($GroupId)) {
        Write-Host "Adding service accounts to team..." -ForegroundColor Cyan
        
        foreach ($account in $ServiceAccounts) {
            try {
                Add-TeamUser -GroupId $GroupId -User $account -Role Owner -ErrorAction SilentlyContinue
                Write-Host "  Added $account as team owner" -ForegroundColor Gray
            }
            catch {
                # Account might already be added
                Write-Host "  $account may already be a team member" -ForegroundColor DarkGray
            }
        }
        
        # Mark this team as processed
        $TeamMembersCache[$GroupId] = $true
    }

    # Get private channels for this team
    $channels = Get-TeamChannel -GroupId $GroupId -MembershipType Private
    
    if ($channels.Count -eq 0) {
        Write-Host "  No private channels found" -ForegroundColor Yellow
        continue
    }

    Write-Host "  Processing $($channels.Count) private channels..." -ForegroundColor Cyan
    
    # Process each private channel
    for($j = 0; $j -lt $channels.Count; $j++) {
        $channelName = $channels[$j].DisplayName
        Write-Host "  $($j + 1) / $($channels.Count) | $channelName" -ForegroundColor White
        
        # Add all service accounts to the channel
        foreach ($account in $ServiceAccounts) {
            try {
                # Add as member first (required before owner)
                Add-TeamChannelUser -DisplayName $channelName -GroupId $GroupId -User $account -ErrorAction SilentlyContinue
                
                # Then promote to owner
                Add-TeamChannelUser -DisplayName $channelName -GroupId $GroupId -User $account -Role Owner -ErrorAction SilentlyContinue
                
                Write-Host "    Added $account to channel" -ForegroundColor Gray
            }
            catch {
                Write-Host "    Error adding $account to channel: $_" -ForegroundColor Red
            }
        }
    }
    
    Write-Host "  Completed processing for $TargetSiteUrl" -ForegroundColor Green
    Write-Host ""
}

Write-Host "Script completed successfully!" -ForegroundColor Green
Write-Host "Processed $($filteredRows.Count) sites" -ForegroundColor Cyan