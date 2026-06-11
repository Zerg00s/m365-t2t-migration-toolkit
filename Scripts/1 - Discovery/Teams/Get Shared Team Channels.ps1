# ======================================================================================= #
#                                  VARIABLES
# ======================================================================================= #
$excelPath = ".\fabrikam - Shared Channels Report.xlsx"

# ======================================================================================= #

if (-not (Get-Module -Name ImportExcel -ListAvailable)) {
    Install-Module -Name ImportExcel -Scope CurrentUser -Force
}

if (-not (Get-Module -Name MicrosoftTeams -ListAvailable)) {
    Install-Module -Name MicrosoftTeams -Force -AllowClobber -Scope CurrentUser
}

Connect-MicrosoftTeams

# Get All Teams
$scriptStart = Get-Date
$Teams = Get-Team 
$scriptEnd = Get-Date
Write-Host "Total Teams Found: $($Teams.Count)"  -ForegroundColor Green
Write-Host "Time to get all Teams: $($scriptEnd - $scriptStart)" -ForegroundColor Magenta


# ================================================== #
#           Get Shared Channels for each Team
# ================================================== #

$Teams.Channels
$allSharedChannels = @()
for($i=0; $i -lt $Teams.Count; $i++) {
    $teamId = $Teams[$i].GroupId
    Write-Host "$($i+1) / $($Teams.Count) Processing Team: $($Teams[$i].DisplayName)" -ForegroundColor Cyan
    # Get Shared Channels for each Team
    $sharedChannels = Get-TeamChannel -GroupId $teamId -MembershipType Shared
    Write-Host "Shared Channels Count: $($sharedChannels.Count)" -ForegroundColor Yellow
    if ($sharedChannels) {
        foreach ($channel in $sharedChannels) {
            $allSharedChannels += [PSCustomObject]@{
                TeamId             = $teamId
                TeamName           = $Teams[$i].DisplayName
                TeamMailNickName   = $Teams[$i].MailNickName
                TeamVisibility     = $Teams[$i].Visibility
                ChannelName        = $channel.DisplayName
                ChannelId          = $channel.Id
                Description        = $channel.Description
                MembershipType     = $channel.MembershipType
            }
        }
    }
}

# Export to Excel
$allSharedChannels | Export-Excel -Path $excelPath  -WorksheetName "Shared Channels" -AutoSize -AutoFilter -BoldTopRow -FreezeTopRow 
Write-Host "Shared Channels report exported to: $excelPath" -ForegroundColor Green

# ================================================== #
#            Group channels by Team
# ================================================== #

Write-Host "Total Shared Channels Found: $($allSharedChannels.Count)"  -ForegroundColor Green

$groupedByTeam = $allSharedChannels | Group-Object -Property TeamName
foreach ($group in $groupedByTeam) {
    Write-Host "Team: $($group.Name) - Shared Channels Count: $($group.Count)" -ForegroundColor Green
    foreach ($channel in $group.Group) {
        Write-Host "`tChannel: $($channel.ChannelName) - Created: $($channel.CreatedDate) - Description: $($channel.Description)" -ForegroundColor Yellow
    }
}

# Add a new sheet with the list of all teams that contain shared channels
# All teams will be listed in a single sheet
$allTeamsWithSharedChannels = $groupedByTeam | ForEach-Object {
    [PSCustomObject]@{
        GroupId           = ($_.Group | Select-Object -First 1).TeamId
        MailNickName     = ($_.Group | Select-Object -First 1).TeamMailNickName
        TeamName           = $_.Name
        SharedChannelCount = $_.Count
        Description        = ($_.Group | Select-Object -First 1).Description
    }
}   
$allTeamsWithSharedChannels | Export-Excel -Path $excelPath -WorksheetName "Teams with Shared Channels" -AutoSize -AutoFilter -BoldTopRow -FreezeTopRow -Append
Write-Host "Teams with Shared Channels report exported to: $excelPath"


