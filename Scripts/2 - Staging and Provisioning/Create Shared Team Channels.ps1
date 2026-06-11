# ====================================================================================== #
#  ⚠️⚠️⚠️⚠️⚠️⚠️⚠️⚠️⚠️           IMPORTANT                       ⚠️⚠️⚠️⚠️⚠️⚠️⚠️⚠️
# YOU MUST BE A TEAM OWNER for each Team Before you can create Shared Channels in that Team
# IF YOU ARE NOT A TEAM OWNER, you will create a BROKEN CHANNEL THAT WILL NOT FUNCTION PROPERLY
# INCORRECTLY CREATED SHARED CHANNELS WILL NOT SHOW UP IN TEAMS ADMIN CENTER AND WILL HAVE TO BE DELETED VIA POWERSHELL
# This is working as designed. They referred to this link https://learn.microsoft.com/en-us/microsoftteams/shared-channels 
# which indicates that only the Team owner can create Shared Channel. 
# Even though the Admin Center allows you to create a Shared Channel as a Teams Administrator, 
# that is not the correct process and the Admin account must be an owner of the Team it is creating the channel in. 

# TO DELETE BROKEN SHARED CHANNELS, you will need to use Powershell to remove them:
# Connect to SharePoint Online
# Connect-SPOService -url https://fabrikam-admin.sharepoint.com/
# Remove-SPOSite -Identity https://fabrikam.sharepoint.com/sites/Certificationcorporatif-ProjetpilotePFI -NoWait -Confirm:$false

# GOOD NEWS: 
# THE SCRIPT AUTOMATICALLY ADDS THE OWNER ($OwnerUPN) TO THE TEAM IF THEY ARE NOT ALREADY AN OWNER
# BUT YOU MUST ENSURE THE OWNER ACCOUNT IS THE SAME AS THE ONE YOU ARE LOGGED IN WITH (Connect-MicrosoftTeams)
# ======================================================================================= #
#                                  VARIABLES
# ======================================================================================= #
$excelPath = "C:\Migration\Scripts\Scripts\2-Contoso\Contoso - Shared Channels Report.xlsx"
$OwnerUPN = "svc-migration@fabrikam.onmicrosoft.com"
# ======================================================================================= #

if (-not (Get-Module -Name ImportExcel -ListAvailable)) {
    Install-Module -Name ImportExcel -Scope CurrentUser -Force
}

if (-not (Get-Module -Name MicrosoftTeams -ListAvailable)) {
    Install-Module -Name MicrosoftTeams -Force -AllowClobber -Scope CurrentUser
}

Connect-MicrosoftTeams

#read rows from excel file
$rows = Import-Excel -Path $excelPath -WorksheetName 'Shared Channels'
Write-Host "Total Shared Channels Found: $($rows.Count)"  -ForegroundColor Green

# Group channels by Team
$groupedChannels = $rows | Group-Object -Property TeamName

# Connect to SharePoint Online
# Connect-SPOService -url https://fabrikam-admin.sharepoint.com/
# Remove-SPOSite -Identity https://fabrikam.sharepoint.com/sites/PP020-DolbeauMill-RunningListDolbeau2 -NoWait -Confirm:$false
# Remove-SPOSite -Identity https://fabrikam.sharepoint.com/sites/Talent_ProduitsduboisetPteTissuBusinessunits-Gestiondetalents_Talentmanagement -NoWait -Confirm:$false


for($i=0; $i -lt $groupedChannels.Count; $i++) {
    $teamName = $groupedChannels[$i].Name
    $teamId = $groupedChannels[$i].Group[0].TargetTeamId
    $channels = $groupedChannels[$i].Group

    Write-Host "$($i+1) / $($groupedChannels.Count) Processing Team: $teamName with ID: $teamId" -ForegroundColor Cyan

    # Ensure you are an owner of the Team before creating Shared Channels
    $isOwner = Get-TeamUser -GroupId $teamId | Where-Object { ($_.User -eq $OwnerUPN) -and ($_.Role -eq "Owner") }
    if (-not $isOwner) {
        Write-Host "The user $OwnerUPN is not an owner of the Team '$teamName'. Skipping Shared Channel creation for this Team." -ForegroundColor Red
        # Add owner to the Team
        try {
            Add-TeamUser -GroupId $teamId -User $OwnerUPN -Role Owner
            Write-Host "Successfully added $OwnerUPN as an owner to the Team '$teamName'." -ForegroundColor Green
        } catch {
            Write-Host "Error adding $OwnerUPN as an owner to the Team '$teamName'. Error: $_" -ForegroundColor Red
            continue
        }
    }

    # Create Shared Channels for each Team
    for($j=0; $j -lt $channels.Count; $j++) {
        $channelName = $channels[$j].ChannelName
        $description = $channels[$j].Description
        Write-Host "Creating Shared Channel: '$channelName' in Team: '$teamName'" -ForegroundColor Yellow
        try {
            # Check if the channel already exists
            $existingChannel = Get-TeamChannel -GroupId $teamId | Where-Object {$_.DisplayName -eq $channelName}
            if ($existingChannel) { 
                Write-Host "Channel '$channelName' already exists in Team '$teamName'. Skipping creation." -ForegroundColor Magenta
                continue 
            }
            New-TeamChannel -GroupId $teamId -DisplayName $channelName -Description $description -MembershipType Shared -Owner $OwnerUPN
            Write-Host "Successfully created Shared Channel: '$channelName' in Team: '$teamName'" -ForegroundColor Green
        } catch {
            Write-Host "Error creating Shared Channel: '$channelName' in Team: '$teamName'. Error: $_" -ForegroundColor Red
        }
    }
}






