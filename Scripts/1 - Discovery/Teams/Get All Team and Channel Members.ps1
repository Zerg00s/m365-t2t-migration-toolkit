# Get All Team and Channel Members.ps1
# This script retrieves all owners and members from ALL TEAMS in the tenant
# Includes private channel membership
# Exports comprehensive data to Excel with multiple sheets for analysis

#Requires -Version 5

# ===== CONFIGURATION =====
# No configuration needed - gets ALL teams in tenant
# ===== END CONFIGURATION =====

# Set error action preference
$ErrorActionPreference = "Continue"

Write-Host "`n" ("*" * 60) -ForegroundColor Cyan
Write-Host "         GET ALL TEAM AND CHANNEL MEMBERS" -ForegroundColor Cyan
Write-Host ("*" * 60) -ForegroundColor Cyan

# Check if MicrosoftTeams module is installed
if (-not (Get-Module -ListAvailable -Name MicrosoftTeams)) {
    Write-Host "`nMicrosoftTeams module not found. Installing..." -ForegroundColor Yellow
    Install-Module -Name MicrosoftTeams -Force -AllowClobber -Scope CurrentUser
    Write-Host "MicrosoftTeams module installed successfully." -ForegroundColor Green
} else {
    Write-Host "`nMicrosoftTeams module is already installed." -ForegroundColor Green
}

# Check if ImportExcel module is installed
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Write-Host "ImportExcel module not found. Installing..." -ForegroundColor Yellow
    Install-Module -Name ImportExcel -Force -AllowClobber -Scope CurrentUser
    Write-Host "ImportExcel module installed successfully." -ForegroundColor Green
} else {
    Write-Host "ImportExcel module is already installed." -ForegroundColor Green
}

# Import required modules
Write-Host "`nImporting required modules..." -ForegroundColor Cyan
Import-Module MicrosoftTeams -ErrorAction Stop
Import-Module ImportExcel -ErrorAction Stop
Write-Host "Modules imported successfully." -ForegroundColor Green

# Connect to Microsoft Teams
Write-Host "`nConnecting to Microsoft Teams..." -ForegroundColor Cyan
try {
    $connection = Connect-MicrosoftTeams
    Write-Host "Successfully connected to Microsoft Teams as: $($connection.Account)" -ForegroundColor Green
} catch {
    Write-Host "Failed to connect to Microsoft Teams: $_" -ForegroundColor Red
    exit 1
}

# Get ALL teams in the tenant
Write-Host "`nFetching all teams in the tenant..." -ForegroundColor Cyan
try {
    $allTeams = Get-Team -ErrorAction Stop
    $totalTeams = @($allTeams).Count
    Write-Host "Found $totalTeams team(s) in the tenant." -ForegroundColor Green

    if ($totalTeams -eq 0) {
        Write-Host "`nNo teams found in the tenant!" -ForegroundColor Yellow
        exit 0
    }
} catch {
    Write-Host "Error getting teams: $_" -ForegroundColor Red
    exit 1
}

# Initialize collections
$allUsers = @()
$teamSummary = @()
$channelSummary = @()
$privateChannelUsers = @()
$errorLog = @()

# Process each team
Write-Host "`nProcessing Teams..." -ForegroundColor Cyan
Write-Host ("=" * 60) -ForegroundColor DarkGray

for ($i = 0; $i -lt $totalTeams; $i++) {
    $team = $allTeams[$i]
    $teamGuid = $team.GroupId
    $teamName = $team.DisplayName
    $currentNumber = $i + 1
    $percentComplete = [math]::Round(($currentNumber / $totalTeams) * 100, 1)

    Write-Progress -Activity "Processing Teams" `
                   -Status "Team $currentNumber of $totalTeams ($percentComplete%)" `
                   -CurrentOperation "Processing: $teamName" `
                   -PercentComplete $percentComplete

    Write-Host "`n[$currentNumber/$totalTeams] Processing: " -NoNewline -ForegroundColor Yellow
    Write-Host $teamName -ForegroundColor Cyan

    try {

        # Get owners
        Write-Host "  Getting owners..." -NoNewline -ForegroundColor Gray
        $owners = @(Get-TeamUser -GroupId $teamGuid -Role Owner -ErrorAction Stop)
        Write-Host " Found $($owners.Count)" -ForegroundColor Green

        # Get members
        Write-Host "  Getting members..." -NoNewline -ForegroundColor Gray
        $members = @(Get-TeamUser -GroupId $teamGuid -Role Member -ErrorAction Stop)
        Write-Host " Found $($members.Count)" -ForegroundColor Green

        # Process owners
        foreach ($owner in $owners) {
            $allUsers += [PSCustomObject]@{
                TeamGuid = $teamGuid
                TeamName = $teamName
                User = $owner.User
                Name = $owner.Name
                UserId = $owner.UserId
                Role = "Owner"
                UserType = if ($owner.User -like "*#EXT#*") { "Guest" } else { "Regular" }
                Location = "Team"
                ChannelName = "N/A"
            }
        }

        # Process members
        foreach ($member in $members) {
            $allUsers += [PSCustomObject]@{
                TeamGuid = $teamGuid
                TeamName = $teamName
                User = $member.User
                Name = $member.Name
                UserId = $member.UserId
                Role = "Member"
                UserType = if ($member.User -like "*#EXT#*") { "Guest" } else { "Regular" }
                Location = "Team"
                ChannelName = "N/A"
            }
        }

        # Get channels
        Write-Host "  Getting channels..." -NoNewline -ForegroundColor Gray
        $channels = @(Get-TeamChannel -GroupId $teamGuid -ErrorAction Stop)
        Write-Host " Found $($channels.Count)" -ForegroundColor Green

        $privateChannelCount = 0
        foreach ($channel in $channels) {
            # Add to channel summary
            $channelSummary += [PSCustomObject]@{
                TeamGuid = $teamGuid
                TeamName = $teamName
                ChannelName = $channel.DisplayName
                ChannelType = $channel.MembershipType
                Description = $channel.Description
            }

            # Process private channels
            if ($channel.MembershipType -eq "Private") {
                $privateChannelCount++
                Write-Host "    Processing private channel: '$($channel.DisplayName)'" -ForegroundColor DarkCyan

                try {
                    $channelUsers = @(Get-TeamChannelUser -GroupId $teamGuid -DisplayName $channel.DisplayName -ErrorAction Stop)
                    Write-Host "      Found $($channelUsers.Count) users" -ForegroundColor Gray

                    foreach ($channelUser in $channelUsers) {
                        $privateChannelUsers += [PSCustomObject]@{
                            TeamGuid = $teamGuid
                            TeamName = $teamName
                            ChannelName = $channel.DisplayName
                            User = $channelUser.User
                            Name = $channelUser.Name
                            UserId = $channelUser.UserId
                            Role = $channelUser.Role
                            UserType = if ($channelUser.User -like "*#EXT#*") { "Guest" } else { "Regular" }
                        }
                    }
                } catch {
                    Write-Host "      Error getting channel users: $_" -ForegroundColor Red
                    $errorLog += [PSCustomObject]@{
                        Team = $teamName
                        Channel = $channel.DisplayName
                        Error = $_.Exception.Message
                        Timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
                    }
                }
            }
        }

        # Add team summary
        $teamSummary += [PSCustomObject]@{
            TeamGuid = $teamGuid
            TeamName = $teamName
            Visibility = $team.Visibility
            Archived = $team.Archived
            TotalOwners = $owners.Count
            TotalMembers = $members.Count
            TotalUsers = $owners.Count + $members.Count
            TotalChannels = $channels.Count
            PrivateChannels = $privateChannelCount
            Status = "Success"
        }

        Write-Host "  Summary: $($owners.Count) owners, $($members.Count) members, $($channels.Count) channels ($privateChannelCount private)" -ForegroundColor Cyan

    } catch {
        Write-Host "  Error: $_" -ForegroundColor Red
        $errorLog += [PSCustomObject]@{
            Team = $teamGuid
            Channel = "N/A"
            Error = $_.Exception.Message
            Timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
        }

        $teamSummary += [PSCustomObject]@{
            TeamGuid = $teamGuid
            TeamName = "ERROR"
            Visibility = "N/A"
            Archived = "N/A"
            TotalOwners = 0
            TotalMembers = 0
            TotalUsers = 0
            TotalChannels = 0
            PrivateChannels = 0
            Status = "Failed"
        }
    }
}

Write-Progress -Activity "Processing Teams" -Completed
Write-Host "`n" ("=" * 60) -ForegroundColor DarkGray
Write-Host "Processing completed!" -ForegroundColor Green

# Generate statistics
$uniqueUsers = $allUsers | Select-Object -Property User -Unique
$guestUsers = $allUsers | Where-Object { $_.UserType -eq "Guest" } | Select-Object -Property User -Unique

# Create Excel file
$timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
$outputFile = ".\TeamMembership_$timestamp.xlsx"

Write-Host "`nExporting to Excel..." -ForegroundColor Cyan
try {
    # Sheet 1: Team Summary
    if ($teamSummary.Count -gt 0) {
        $teamSummary | Export-Excel -Path $outputFile `
                                    -WorksheetName "TeamSummary" `
                                    -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow `
                                    -TableName "Teams" -TableStyle Medium2
        Write-Host "  - TeamSummary: $($teamSummary.Count) teams" -ForegroundColor Green
    }

    # Sheet 2: All Users
    if ($allUsers.Count -gt 0) {
        $allUsers | Sort-Object TeamName, Role, User |
                   Export-Excel -Path $outputFile `
                               -WorksheetName "AllUsers" `
                               -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow `
                               -TableName "Users" -TableStyle Medium4
        Write-Host "  - AllUsers: $($allUsers.Count) entries" -ForegroundColor Green
    }

    # Sheet 3: Channel Summary
    if ($channelSummary.Count -gt 0) {
        $channelSummary | Export-Excel -Path $outputFile `
                                       -WorksheetName "Channels" `
                                       -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow `
                                       -TableName "ChannelList" -TableStyle Medium3
        Write-Host "  - Channels: $($channelSummary.Count) channels" -ForegroundColor Green
    }

    # Sheet 4: Private Channel Users
    if ($privateChannelUsers.Count -gt 0) {
        $privateChannelUsers | Sort-Object TeamName, ChannelName, Role, User |
                              Export-Excel -Path $outputFile `
                                          -WorksheetName "PrivateChannelUsers" `
                                          -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow `
                                          -TableName "PrivateUsers" -TableStyle Medium5
        Write-Host "  - PrivateChannelUsers: $($privateChannelUsers.Count) entries" -ForegroundColor Green
    }

    # Sheet 5: Errors
    if ($errorLog.Count -gt 0) {
        $errorLog | Export-Excel -Path $outputFile `
                                 -WorksheetName "Errors" `
                                 -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow `
                                 -TableName "ErrorLog" -TableStyle Light1
        Write-Host "  - Errors: $($errorLog.Count) errors" -ForegroundColor Yellow
    }

    Write-Host "`nExcel file created: " -NoNewline -ForegroundColor Green
    Write-Host $outputFile -ForegroundColor Cyan

} catch {
    Write-Host "`nError creating Excel file: $_" -ForegroundColor Red
}

# Display summary
Write-Host "`n" ("=" * 60) -ForegroundColor DarkGray
Write-Host "SUMMARY" -ForegroundColor Cyan
Write-Host ("=" * 60) -ForegroundColor DarkGray
Write-Host "Teams Processed: $($teamSummary | Where-Object {$_.Status -eq 'Success'}).Count of $totalTeams" -ForegroundColor Green
Write-Host "Total Users Found: $($allUsers.Count)" -ForegroundColor Green
Write-Host "Unique Users: $($uniqueUsers.Count)" -ForegroundColor Cyan
Write-Host "Guest Users: $($guestUsers.Count)" -ForegroundColor Yellow
Write-Host "Private Channels: $($channelSummary | Where-Object {$_.ChannelType -eq 'Private'}).Count" -ForegroundColor Yellow
Write-Host "Output File: $outputFile" -ForegroundColor Cyan
Write-Host ("=" * 60) -ForegroundColor DarkGray

# Disconnect
Write-Host "`nDisconnecting from Microsoft Teams..." -ForegroundColor Cyan
Disconnect-MicrosoftTeams -Confirm:$false
Write-Host "Script completed!" -ForegroundColor Green