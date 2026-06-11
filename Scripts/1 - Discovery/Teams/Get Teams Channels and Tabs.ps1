#Requires -Version 5.1
[CmdletBinding()]
param([string]$OutputDir)

$ErrorActionPreference = 'Stop'

if (-not $OutputDir) {
    $OutputDir = if ($PSScriptRoot) { $PSScriptRoot }
                 elseif ($MyInvocation.MyCommand.Path) { Split-Path -Parent $MyInvocation.MyCommand.Path }
                 else { $PWD.Path }
}

$ts           = Get-Date -Format 'yyyyMMdd_HHmmss'
$channelsFile = Join-Path $OutputDir "TeamsChannels_$ts.csv"
$tabsFile     = Join-Path $OutputDir "ChannelTabs_$ts.csv"

# ── Modules ──────────────────────────────────────────────────────────────────
foreach ($mod in @('MicrosoftTeams', 'MSAL.PS')) {
    if (-not (Get-Module -ListAvailable -Name $mod)) {
        Write-Host "Installing $mod ..." -ForegroundColor Yellow
        Install-Module -Name $mod -Scope CurrentUser -Force -AllowClobber
    }
    Import-Module $mod
}

# ── Connect ──────────────────────────────────────────────────────────────────
Write-Host "Connecting to Microsoft Teams ..." -ForegroundColor Cyan
Connect-MicrosoftTeams

Write-Host "Acquiring Graph token ..." -ForegroundColor Cyan
$graphToken = $null
try { $graphToken = (Get-CsAccessToken -AuthType Graph) 2>$null } catch {}
try { if (-not $graphToken) { $graphToken = (Get-CsAccessToken -Resource "https://graph.microsoft.com") 2>$null } } catch {}
if (-not $graphToken) {
    $msalToken  = Get-MsalToken -ClientId "1fec8e78-bce4-4aaf-ab1b-5451cc387264" `
                                 -Scopes "https://graph.microsoft.com/.default" -Interactive
    $graphToken = $msalToken.AccessToken
}

$graphHeaders = @{ Authorization = "Bearer $graphToken"; 'Content-Type' = 'application/json' }

# ── Collect ──────────────────────────────────────────────────────────────────
Write-Host "Retrieving teams ..." -ForegroundColor Cyan
$allTeams   = Get-Team
$totalTeams = $allTeams.Count
Write-Host "Found $totalTeams team(s)." -ForegroundColor Cyan

$channels = [System.Collections.Generic.List[PSCustomObject]]::new()
$tabs     = [System.Collections.Generic.List[PSCustomObject]]::new()
$i = 0

foreach ($team in $allTeams) {
    $i++
    Write-Progress -Activity "Processing teams" `
                   -Status "$i / $totalTeams - $($team.DisplayName)" `
                   -PercentComplete ([math]::Round($i / $totalTeams * 100))

    $teamChannels = try { Get-TeamChannel -GroupId $team.GroupId } catch { $null }
    if (-not $teamChannels) { continue }

    foreach ($ch in $teamChannels) {
        $channels.Add([PSCustomObject]@{
            TeamName        = $team.DisplayName
            TeamGroupId     = $team.GroupId
            Visibility      = $team.Visibility
            Archived        = $team.Archived
            TeamDescription = $team.Description
            ChannelName     = $ch.DisplayName
            ChannelId       = $ch.Id
            ChannelType     = $ch.MembershipType
            ChannelDesc     = $ch.Description
        })

        if (-not $graphToken) { continue }
        $uri = "https://graph.microsoft.com/v1.0/teams/$($team.GroupId)/channels/$($ch.Id)/tabs?`$expand=teamsApp"
        $chTabs = try { (Invoke-RestMethod -Uri $uri -Headers $graphHeaders).value } catch { $null }
        if (-not $chTabs) { continue }

        foreach ($t in $chTabs) {
            $tabs.Add([PSCustomObject]@{
                TeamName         = $team.DisplayName
                TeamGroupId      = $team.GroupId
                Visibility       = $team.Visibility
                Archived         = $team.Archived
                ChannelName      = $ch.DisplayName
                ChannelId        = $ch.Id
                ChannelType      = $ch.MembershipType
                TabName          = $t.displayName
                TabId            = $t.id
                TabAppName       = $t.teamsApp.displayName
                TabAppId         = $t.teamsApp.id
                TabDistMethod    = $t.teamsApp.distributionMethod
                TabWebUrl        = $t.webUrl
                TabContentUrl    = $t.configuration.contentUrl
                TabWebsiteUrl    = $t.configuration.websiteUrl
                TabRemoveUrl     = $t.configuration.removeUrl
                TabEntityId      = $t.configuration.entityId
                TabSortOrder     = $t.sortOrderIndex
            })
        }
    }
}

Write-Progress -Activity "Processing teams" -Completed

# ── Export ────────────────────────────────────────────────────────────────────
$channels | Export-Csv -Path $channelsFile -NoTypeInformation -Encoding UTF8
Write-Host "Channels: $channelsFile ($($channels.Count) rows)" -ForegroundColor Green

if ($tabs.Count -gt 0) {
    $tabs | Export-Csv -Path $tabsFile -NoTypeInformation -Encoding UTF8
    Write-Host "Tabs:     $tabsFile ($($tabs.Count) rows)" -ForegroundColor Green
}

Disconnect-MicrosoftTeams -Confirm:$false
Write-Host "Done." -ForegroundColor Cyan
