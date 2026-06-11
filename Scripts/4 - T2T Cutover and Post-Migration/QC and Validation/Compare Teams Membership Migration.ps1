# =================================================================#
# Teams Membership Migration Comparison Report
# Full roster comparison: every source member gets a row showing
# mapping status, target presence, and diagnostic columns.
# =================================================================#

# =================================================================#
# MODULE SETUP
# =================================================================#
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Install-Module ImportExcel -Scope CurrentUser -AllowClobber -Force
}
Import-Module ImportExcel

# =================================================================#
# PATHS
# =================================================================#
$ScriptRoot    = $PSScriptRoot
$ReportFolder  = Join-Path $ScriptRoot "Team Membership Reports"
$SourceExcel   = Join-Path $ReportFolder "Source Tenant - Team channel members.xlsx"
$TargetExcel   = Join-Path $ReportFolder "Target Tenant - Team channel members.xlsx"
$QuestCsv      = Join-Path $ScriptRoot "Quest Identity Mapping.csv"
$ShareGateXml  = Join-Path $ScriptRoot "Updated_ShareGate_Mapping_6_Feb.sgum"
$SourceEntraCsv = Join-Path $ScriptRoot "source_users.csv"
$TargetEntraCsv = Join-Path $ScriptRoot "target_users.csv"
$OutputPath    = Join-Path $ReportFolder "Migration Membership Comparison.xlsx"

# Validate all input files exist
$InputFiles = @($SourceExcel, $TargetExcel, $QuestCsv, $ShareGateXml, $SourceEntraCsv, $TargetEntraCsv)
foreach ($f in $InputFiles) {
    if (-not (Test-Path $f)) {
        Write-Host "Missing required file: $f" -ForegroundColor Red
        exit 1
    }
}

# =================================================================#
# PROMPT: INCLUDE EXTERNAL USERS?
# =================================================================#
Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  Teams Membership Migration Comparison" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

$GuestChoice = Read-Host "Include external/guest users (#EXT#) in the comparison? [y/N]"
$IncludeGuests = $GuestChoice -match "^[Yy]$"

if ($IncludeGuests) {
    Write-Host "Guest/external users will be INCLUDED." -ForegroundColor Green
} else {
    Write-Host "Guest/external users will be EXCLUDED." -ForegroundColor Yellow
}

# =================================================================#
# LOAD DATA
# =================================================================#
Write-Host ""
Write-Host "Loading data..." -ForegroundColor Yellow

# Copy Excel files to temp to avoid file-lock issues (e.g. if open in Excel)
$TempSource = Join-Path $env:TEMP "src_team_members_$(Get-Random).xlsx"
$TempTarget = Join-Path $env:TEMP "tgt_team_members_$(Get-Random).xlsx"
Copy-Item -Path $SourceExcel -Destination $TempSource -Force
Copy-Item -Path $TargetExcel -Destination $TempTarget -Force

# Source Excel
$SourceSummary        = Import-Excel -Path $TempSource -WorksheetName "Summary"
$SourceMembership     = Import-Excel -Path $TempSource -WorksheetName "Membership"
$SourceChannels       = Import-Excel -Path $TempSource -WorksheetName "Channels"
$SourceChannelMembers = Import-Excel -Path $TempSource -WorksheetName "Channel Members"

Write-Host "  Source Summary:         $($SourceSummary.Count) teams" -ForegroundColor DarkGray
Write-Host "  Source Membership:      $($SourceMembership.Count) rows" -ForegroundColor DarkGray
Write-Host "  Source Channels:        $($SourceChannels.Count) rows" -ForegroundColor DarkGray
Write-Host "  Source Channel Members: $($SourceChannelMembers.Count) rows" -ForegroundColor DarkGray

# Target Excel
$TargetSummary        = Import-Excel -Path $TempTarget -WorksheetName "Summary"
$TargetMembership     = Import-Excel -Path $TempTarget -WorksheetName "Membership"
$TargetChannels       = Import-Excel -Path $TempTarget -WorksheetName "Channels"
$TargetChannelMembers = Import-Excel -Path $TempTarget -WorksheetName "Channel Members"

Write-Host "  Target Summary:         $($TargetSummary.Count) teams" -ForegroundColor DarkGray
Write-Host "  Target Membership:      $($TargetMembership.Count) rows" -ForegroundColor DarkGray
Write-Host "  Target Channels:        $($TargetChannels.Count) rows" -ForegroundColor DarkGray
Write-Host "  Target Channel Members: $($TargetChannelMembers.Count) rows" -ForegroundColor DarkGray

# Clean up temp copies
Remove-Item $TempSource -Force -ErrorAction SilentlyContinue
Remove-Item $TempTarget -Force -ErrorAction SilentlyContinue

# Quest Identity Mapping
$QuestData = Import-Csv -Path $QuestCsv
Write-Host "  Quest Identity Mapping: $($QuestData.Count) rows" -ForegroundColor DarkGray

# ShareGate XML
[xml]$SGRaw = Get-Content -Path $ShareGateXml -Encoding UTF8
Write-Host "  ShareGate Mappings:     $($SGRaw.UserAndGroupMappings.Mappings.Mapping.Count) entries" -ForegroundColor DarkGray

# Entra ID exports
$SourceEntraUsers = Import-Csv -Path $SourceEntraCsv
$TargetEntraUsers = Import-Csv -Path $TargetEntraCsv
Write-Host "  Source Entra users:     $($SourceEntraUsers.Count) rows" -ForegroundColor DarkGray
Write-Host "  Target Entra users:     $($TargetEntraUsers.Count) rows" -ForegroundColor DarkGray

# =================================================================#
# HELPER: NORMALIZE SOURCE UPN
# =================================================================#
function Normalize-SourceUPN {
    param([string]$UPN)
    if ([string]::IsNullOrWhiteSpace($UPN)) { return $UPN }
    return $UPN -ireplace '@contoso\.onmicrosoft\.com$', '@contoso.ca'
}

# =================================================================#
# BUILD LOOKUP HASHTABLES (case-insensitive)
# =================================================================#
Write-Host ""
Write-Host "Building lookup tables..." -ForegroundColor Yellow

# --- Quest Map: source UPN (contoso.ca) -> target UPN ---
$QuestMap = @{}
$QuestDuplicates = 0
foreach ($row in $QuestData) {
    $srcUPN = $row.'Source UPN'
    $tgtUPN = $row.'Target UPN'
    if ([string]::IsNullOrWhiteSpace($srcUPN) -or [string]::IsNullOrWhiteSpace($tgtUPN)) { continue }
    $key = $srcUPN.Trim().ToLower()
    if ($QuestMap.ContainsKey($key)) {
        $QuestDuplicates++
    } else {
        $QuestMap[$key] = $tgtUPN.Trim()
    }
}
Write-Host "  QuestMap:              $($QuestMap.Count) entries ($QuestDuplicates duplicates skipped)" -ForegroundColor DarkGray

# --- ShareGate Map: source UPN (normalized) -> {DestUPN, IsSystemAccount} ---
$SGMap = @{}
$MembershipPrefix = "i:0#.f|membership|"
foreach ($mapping in $SGRaw.UserAndGroupMappings.Mappings.Mapping) {
    $srcAcct = $mapping.Source.AccountName
    $dstAcct = $mapping.Destination.AccountName

    if (-not $srcAcct -or -not $srcAcct.StartsWith($MembershipPrefix, [System.StringComparison]::OrdinalIgnoreCase)) {
        continue
    }

    $srcEmail = $srcAcct.Substring($MembershipPrefix.Length)
    if ([string]::IsNullOrWhiteSpace($srcEmail)) { continue }

    $srcKey = (Normalize-SourceUPN $srcEmail).ToLower()

    $isSystem = $dstAcct -eq 'SHAREPOINT\system'
    $destEmail = $null
    if (-not $isSystem -and $dstAcct.StartsWith($MembershipPrefix, [System.StringComparison]::OrdinalIgnoreCase)) {
        $destEmail = $dstAcct.Substring($MembershipPrefix.Length)
        if ([string]::IsNullOrWhiteSpace($destEmail)) { $destEmail = $null }
    }

    if (-not $SGMap.ContainsKey($srcKey)) {
        $SGMap[$srcKey] = @{ DestUPN = $destEmail; IsSystemAccount = $isSystem }
    }
}
Write-Host "  SGMap:                 $($SGMap.Count) user entries" -ForegroundColor DarkGray

# --- Source Entra Users: UPN -> { Blocked, Licensed } ---
# Source UPNs are @contoso.onmicrosoft.com (matches source membership directly)
$SourceEntraLookup = @{}
foreach ($u in $SourceEntraUsers) {
    $upn = $u.'User principal name'
    if (-not [string]::IsNullOrWhiteSpace($upn)) {
        $SourceEntraLookup[$upn.Trim().ToLower()] = @{
            Blocked  = ($u.'Block credential' -eq 'True')
            Licensed = ($u.'Licenses' -ne 'Unlicensed' -and -not [string]::IsNullOrWhiteSpace($u.'Licenses'))
        }
    }
}
Write-Host "  SourceEntraLookup:     $($SourceEntraLookup.Count) entries" -ForegroundColor DarkGray

# --- Target Entra Users: UPN -> { Blocked, Licensed } ---
$TargetEntraLookup = @{}
foreach ($u in $TargetEntraUsers) {
    $upn = $u.'User principal name'
    if (-not [string]::IsNullOrWhiteSpace($upn)) {
        $TargetEntraLookup[$upn.Trim().ToLower()] = @{
            Blocked  = ($u.'Block credential' -eq 'True')
            Licensed = ($u.'Licenses' -ne 'Unlicensed' -and -not [string]::IsNullOrWhiteSpace($u.'Licenses'))
        }
    }
}
Write-Host "  TargetEntraLookup:     $($TargetEntraLookup.Count) entries" -ForegroundColor DarkGray

# --- Target Team Members: "teamname|upn" -> Role ---
$TargetTeamMembers = @{}
foreach ($row in $TargetMembership) {
    $team = $row.TeamName
    $upn  = $row.UserPrincipalName
    $role = $row.Role
    if ([string]::IsNullOrWhiteSpace($team) -or [string]::IsNullOrWhiteSpace($upn)) { continue }
    $key = "$($team.Trim().ToLower())|$($upn.Trim().ToLower())"
    $TargetTeamMembers[$key] = $role
}
Write-Host "  TargetTeamMembers:     $($TargetTeamMembers.Count) entries" -ForegroundColor DarkGray

# --- Target Channel Members: "teamname|channelname|upn" -> Role ---
$TargetChanMemberMap = @{}
foreach ($row in $TargetChannelMembers) {
    $team = $row.TeamName
    $chan = $row.ChannelName
    $upn  = $row.UserPrincipalName
    $role = $row.Role
    if ([string]::IsNullOrWhiteSpace($team) -or [string]::IsNullOrWhiteSpace($chan) -or [string]::IsNullOrWhiteSpace($upn)) { continue }
    $key = "$($team.Trim().ToLower())|$($chan.Trim().ToLower())|$($upn.Trim().ToLower())"
    $TargetChanMemberMap[$key] = $role
}
Write-Host "  TargetChanMemberMap:   $($TargetChanMemberMap.Count) entries" -ForegroundColor DarkGray

# --- Target Team Names: lowercase name -> { Name, GroupId } ---
$TargetTeamNames = @{}
foreach ($row in $TargetSummary) {
    $name = $row.TeamName
    if (-not [string]::IsNullOrWhiteSpace($name)) {
        $TargetTeamNames[$name.Trim().ToLower()] = @{
            Name    = $name.Trim()
            GroupId = $row.GroupId
        }
    }
}
Write-Host "  TargetTeamNames:       $($TargetTeamNames.Count) teams" -ForegroundColor DarkGray

# =================================================================#
# PROCESS TEAM-LEVEL MEMBERSHIP (full roster)
# =================================================================#
Write-Host ""
Write-Host "Processing team-level membership..." -ForegroundColor Yellow

$AllTeamMembers  = [System.Collections.Generic.List[PSCustomObject]]::new()
$UnmatchedTeams  = [System.Collections.Generic.List[PSCustomObject]]::new()
$TeamSummaryRows = [System.Collections.Generic.List[PSCustomObject]]::new()

$SourceTeamGroups = $SourceMembership | Group-Object -Property TeamName

$processedTeams = 0
foreach ($group in $SourceTeamGroups) {
    $srcTeamName = $group.Name
    $srcMembers  = $group.Group
    $processedTeams++

    # Check if target has this team
    $tgtTeamKey = $srcTeamName.Trim().ToLower()
    $teamInTarget = $TargetTeamNames.ContainsKey($tgtTeamKey)
    $tgtGroupId = if ($teamInTarget) { $TargetTeamNames[$tgtTeamKey].GroupId } else { $null }

    if (-not $teamInTarget) {
        $UnmatchedTeams.Add([PSCustomObject]@{
            TeamName       = $srcTeamName
            SourceOwners   = ($srcMembers | Where-Object { $_.Role -eq "Owner" }).Count
            SourceMembers  = ($srcMembers | Where-Object { $_.Role -eq "Member" }).Count
            SourceGuests   = ($srcMembers | Where-Object { $_.Role -eq "Guest" }).Count
        })
    }

    $teamMissing = 0; $teamMatched = 0; $teamMismatches = 0

    foreach ($member in $srcMembers) {
        $upn  = $member.UserPrincipalName
        $role = $member.Role
        $displayName = $member.DisplayName

        if (-not $IncludeGuests -and $upn -like '*#EXT#*') { continue }

        $isGuest    = $upn -like '*#EXT#*'
        $normalized = Normalize-SourceUPN $upn
        $normKey    = $normalized.ToLower()

        # --- Mapping lookups ---
        $inQuest       = $QuestMap.ContainsKey($normKey)
        $questTargetUPN = if ($inQuest) { $QuestMap[$normKey] } else { $null }

        $inSG          = $SGMap.ContainsKey($normKey)
        $sgTargetUPN   = $null
        $sgIsSystem    = $false
        if ($inSG) {
            $sgEntry = $SGMap[$normKey]
            $sgIsSystem = $sgEntry.IsSystemAccount
            if ($sgIsSystem) {
                $sgTargetUPN = "SHAREPOINT\system"
            } elseif ($sgEntry.DestUPN) {
                $sgTargetUPN = $sgEntry.DestUPN
            }
        }

        # --- Resolve which target UPN to use ---
        $resolvedTargetUPN = $null
        $mappingSource     = "None"

        if ($inQuest) {
            $resolvedTargetUPN = $questTargetUPN
            $mappingSource = "Quest"
        } elseif ($inSG -and -not $sgIsSystem -and $sgTargetUPN) {
            $resolvedTargetUPN = $sgTargetUPN
            $mappingSource = "ShareGate"
        }

        # --- Source Entra status ---
        $srcUpnKey = $upn.Trim().ToLower()
        $existsInSourceEntra = $SourceEntraLookup.ContainsKey($srcUpnKey)
        $enabledAtSource  = $null
        $licensedAtSource = $null
        if ($existsInSourceEntra) {
            $srcEntra = $SourceEntraLookup[$srcUpnKey]
            $enabledAtSource  = if ($srcEntra.Blocked) { "No" } else { "Yes" }
            $licensedAtSource = if ($srcEntra.Licensed) { "Yes" } else { "No" }
        }

        # --- Check target team presence ---
        $missingInTarget = "N/A"
        $targetRole      = $null
        $roleMismatch    = "No"
        $reason          = $null

        # Target Entra status (check resolved UPN and normalized source UPN)
        $existsInTargetEntra = $false
        $enabledAtTarget  = $null
        $licensedAtTarget = $null
        $targetEntraKey = $null
        if ($resolvedTargetUPN) {
            $targetEntraKey = $resolvedTargetUPN.Trim().ToLower()
        }
        foreach ($ek in @($targetEntraKey, $normKey)) {
            if ($ek -and $TargetEntraLookup.ContainsKey($ek)) {
                $existsInTargetEntra = $true
                $tgtEntra = $TargetEntraLookup[$ek]
                $enabledAtTarget  = if ($tgtEntra.Blocked) { "No" } else { "Yes" }
                $licensedAtTarget = if ($tgtEntra.Licensed) { "Yes" } else { "No" }
                break
            }
        }

        if (-not $teamInTarget) {
            $missingInTarget = "Team not in target"
            $reason = "Source team not found in target tenant"
        } elseif ($resolvedTargetUPN) {
            # Check both the resolved target UPN and normalized source UPN (contoso.ca)
            $targetKey = $resolvedTargetUPN.Trim().ToLower()
            $teamLower = $tgtTeamKey
            $found = $false

            foreach ($tryKey in @($targetKey, $normKey)) {
                $lookupKey = "$teamLower|$tryKey"
                if ($TargetTeamMembers.ContainsKey($lookupKey)) {
                    $targetRole = $TargetTeamMembers[$lookupKey]
                    $found = $true
                    break
                }
            }

            if ($found) {
                $missingInTarget = "No"
                $teamMatched++
                if ($role -eq "Owner" -and $targetRole -eq "Member") {
                    $roleMismatch = "Yes"
                    $teamMismatches++
                }
            } else {
                $missingInTarget = "Yes"
                $teamMissing++
                if ($existsInTargetEntra) {
                    $reason = "Mapped user exists in target Entra but not in team"
                } else {
                    $reason = "Mapped user does not exist in target Entra"
                }
            }
        } else {
            # No usable mapping
            $missingInTarget = "Yes"
            $teamMissing++
            if ($inSG -and $sgIsSystem) {
                $reason = "No Quest mapping; ShareGate maps to system account"
            } elseif ($inSG) {
                $reason = "No Quest mapping; ShareGate has no usable destination"
            } else {
                $reason = "No Quest mapping; No ShareGate mapping"
            }
        }

        if ($isGuest -and $reason) { $reason = "Guest user - $reason" }

        $AllTeamMembers.Add([PSCustomObject]@{
            TeamName            = $srcTeamName
            SourceGroupId       = $member.GroupId
            TargetGroupId       = $tgtGroupId
            SourceDisplayName   = $displayName
            SourceUPN           = $upn
            SourceRole          = $role
            IsGuest             = if ($isGuest) { "Yes" } else { "No" }
            ExistsInSourceEntra = if ($existsInSourceEntra) { "Yes" } else { "No" }
            EnabledAtSource     = $enabledAtSource
            LicensedAtSource    = $licensedAtSource
            InQuest             = if ($inQuest) { "Yes" } else { "No" }
            QuestTargetUPN      = $questTargetUPN
            InShareGate         = if ($inSG) { "Yes" } else { "No" }
            SGTargetUPN         = $sgTargetUPN
            MappingSource       = $mappingSource
            ResolvedTargetUPN   = $resolvedTargetUPN
            ExistsInTargetEntra = if ($existsInTargetEntra) { "Yes" } else { "No" }
            EnabledAtTarget     = $enabledAtTarget
            LicensedAtTarget    = $licensedAtTarget
            MissingInTarget     = $missingInTarget
            TargetRole          = $targetRole
            RoleMismatch        = $roleMismatch
            Reason              = $reason
        })
    }

    # Build summary row
    if ($teamInTarget) {
        $srcOwners  = ($srcMembers | Where-Object { $_.Role -eq "Owner" }).Count
        $srcMems    = ($srcMembers | Where-Object { $_.Role -eq "Member" }).Count
        $srcGuests  = ($srcMembers | Where-Object { $_.Role -eq "Guest" }).Count

        $tgtTeamRows = $TargetMembership | Where-Object { $_.TeamName -eq $TargetTeamNames[$tgtTeamKey].Name }
        $tgtOwners  = ($tgtTeamRows | Where-Object { $_.Role -eq "Owner" }).Count
        $tgtMems    = ($tgtTeamRows | Where-Object { $_.Role -eq "Member" }).Count
        $tgtGuests  = ($tgtTeamRows | Where-Object { $_.Role -eq "Guest" }).Count

        $TeamSummaryRows.Add([PSCustomObject]@{
            TeamName       = $srcTeamName
            SourceOwners   = $srcOwners
            SourceMembers  = $srcMems
            SourceGuests   = $srcGuests
            TargetOwners   = $tgtOwners
            TargetMembers  = $tgtMems
            TargetGuests   = $tgtGuests
            MatchedCount   = $teamMatched
            MissingCount   = $teamMissing
            MismatchCount  = $teamMismatches
        })
    }

    if ($processedTeams % 50 -eq 0) {
        Write-Host "  Processed $processedTeams / $($SourceTeamGroups.Count) teams..." -ForegroundColor DarkGray
    }
}

$teamsMissing  = ($AllTeamMembers | Where-Object { $_.MissingInTarget -eq "Yes" }).Count
$teamsMatched  = ($AllTeamMembers | Where-Object { $_.MissingInTarget -eq "No" }).Count

Write-Host "  Teams processed:     $processedTeams" -ForegroundColor DarkGray
Write-Host "  Unmatched teams:     $($UnmatchedTeams.Count)" -ForegroundColor DarkGray
Write-Host "  Total rows:          $($AllTeamMembers.Count) (Matched: $teamsMatched, Missing: $teamsMissing)" -ForegroundColor DarkGray

# =================================================================#
# PROCESS CHANNEL-LEVEL MEMBERSHIP (full roster)
# =================================================================#
Write-Host ""
Write-Host "Processing channel-level membership..." -ForegroundColor Yellow

$AllChannelMembers = [System.Collections.Generic.List[PSCustomObject]]::new()

$SourceChanGroups = $SourceChannelMembers | Group-Object -Property { "$($_.TeamName)|$($_.ChannelName)" }

$processedChannels = 0
foreach ($group in $SourceChanGroups) {
    $chanMembers    = $group.Group
    $srcTeamName    = $chanMembers[0].TeamName
    $srcChanName    = $chanMembers[0].ChannelName
    $membershipType = $chanMembers[0].MembershipType
    $processedChannels++

    $tgtTeamKey   = $srcTeamName.Trim().ToLower()
    $teamInTarget = $TargetTeamNames.ContainsKey($tgtTeamKey)
    $tgtGroupId   = if ($teamInTarget) { $TargetTeamNames[$tgtTeamKey].GroupId } else { $null }

    foreach ($member in $chanMembers) {
        $upn  = $member.UserPrincipalName
        $role = $member.Role
        $displayName = $member.DisplayName

        if (-not $IncludeGuests -and $upn -like '*#EXT#*') { continue }

        $isGuest    = $upn -like '*#EXT#*'
        $normalized = Normalize-SourceUPN $upn
        $normKey    = $normalized.ToLower()

        # --- Mapping lookups ---
        $inQuest       = $QuestMap.ContainsKey($normKey)
        $questTargetUPN = if ($inQuest) { $QuestMap[$normKey] } else { $null }

        $inSG          = $SGMap.ContainsKey($normKey)
        $sgTargetUPN   = $null
        $sgIsSystem    = $false
        if ($inSG) {
            $sgEntry = $SGMap[$normKey]
            $sgIsSystem = $sgEntry.IsSystemAccount
            if ($sgIsSystem) {
                $sgTargetUPN = "SHAREPOINT\system"
            } elseif ($sgEntry.DestUPN) {
                $sgTargetUPN = $sgEntry.DestUPN
            }
        }

        # --- Resolve target UPN ---
        $resolvedTargetUPN = $null
        $mappingSource     = "None"

        if ($inQuest) {
            $resolvedTargetUPN = $questTargetUPN
            $mappingSource = "Quest"
        } elseif ($inSG -and -not $sgIsSystem -and $sgTargetUPN) {
            $resolvedTargetUPN = $sgTargetUPN
            $mappingSource = "ShareGate"
        }

        # --- Source Entra status ---
        $srcUpnKey = $upn.Trim().ToLower()
        $existsInSourceEntra = $SourceEntraLookup.ContainsKey($srcUpnKey)
        $enabledAtSource  = $null
        $licensedAtSource = $null
        if ($existsInSourceEntra) {
            $srcEntra = $SourceEntraLookup[$srcUpnKey]
            $enabledAtSource  = if ($srcEntra.Blocked) { "No" } else { "Yes" }
            $licensedAtSource = if ($srcEntra.Licensed) { "Yes" } else { "No" }
        }

        # --- Check target channel presence ---
        $missingInTarget = "N/A"
        $targetRole      = $null
        $roleMismatch    = "No"
        $reason          = $null

        # Target Entra status
        $existsInTargetEntra = $false
        $enabledAtTarget  = $null
        $licensedAtTarget = $null
        $targetEntraKey = $null
        if ($resolvedTargetUPN) {
            $targetEntraKey = $resolvedTargetUPN.Trim().ToLower()
        }
        foreach ($ek in @($targetEntraKey, $normKey)) {
            if ($ek -and $TargetEntraLookup.ContainsKey($ek)) {
                $existsInTargetEntra = $true
                $tgtEntra = $TargetEntraLookup[$ek]
                $enabledAtTarget  = if ($tgtEntra.Blocked) { "No" } else { "Yes" }
                $licensedAtTarget = if ($tgtEntra.Licensed) { "Yes" } else { "No" }
                break
            }
        }

        if (-not $teamInTarget) {
            $missingInTarget = "Team not in target"
            $reason = "Source team not found in target tenant"
        } elseif ($resolvedTargetUPN) {
            $targetKey = $resolvedTargetUPN.Trim().ToLower()
            $teamLower = $tgtTeamKey
            $chanLower = $srcChanName.Trim().ToLower()
            $found = $false

            foreach ($tryKey in @($targetKey, $normKey)) {
                $lookupKey = "$teamLower|$chanLower|$tryKey"
                if ($TargetChanMemberMap.ContainsKey($lookupKey)) {
                    $targetRole = $TargetChanMemberMap[$lookupKey]
                    $found = $true
                    break
                }
            }

            if ($found) {
                $missingInTarget = "No"
                if ($role -eq "Owner" -and $targetRole -eq "Member") {
                    $roleMismatch = "Yes"
                }
            } else {
                $missingInTarget = "Yes"
                if ($existsInTargetEntra) {
                    $reason = "Mapped user exists in target Entra but not in channel"
                } else {
                    $reason = "Mapped user does not exist in target Entra"
                }
            }
        } else {
            $missingInTarget = "Yes"
            if ($inSG -and $sgIsSystem) {
                $reason = "No Quest mapping; ShareGate maps to system account"
            } elseif ($inSG) {
                $reason = "No Quest mapping; ShareGate has no usable destination"
            } else {
                $reason = "No Quest mapping; No ShareGate mapping"
            }
        }

        if ($isGuest -and $reason) { $reason = "Guest user - $reason" }

        $AllChannelMembers.Add([PSCustomObject]@{
            TeamName            = $srcTeamName
            SourceGroupId       = $member.GroupId
            TargetGroupId       = $tgtGroupId
            ChannelName         = $srcChanName
            MembershipType      = $membershipType
            SourceDisplayName   = $displayName
            SourceUPN           = $upn
            SourceRole          = $role
            IsGuest             = if ($isGuest) { "Yes" } else { "No" }
            ExistsInSourceEntra = if ($existsInSourceEntra) { "Yes" } else { "No" }
            EnabledAtSource     = $enabledAtSource
            LicensedAtSource    = $licensedAtSource
            InQuest             = if ($inQuest) { "Yes" } else { "No" }
            QuestTargetUPN      = $questTargetUPN
            InShareGate         = if ($inSG) { "Yes" } else { "No" }
            SGTargetUPN         = $sgTargetUPN
            MappingSource       = $mappingSource
            ResolvedTargetUPN   = $resolvedTargetUPN
            ExistsInTargetEntra = if ($existsInTargetEntra) { "Yes" } else { "No" }
            EnabledAtTarget     = $enabledAtTarget
            LicensedAtTarget    = $licensedAtTarget
            MissingInTarget     = $missingInTarget
            TargetRole          = $targetRole
            RoleMismatch        = $roleMismatch
            Reason              = $reason
        })
    }
}

$chanMissing = ($AllChannelMembers | Where-Object { $_.MissingInTarget -eq "Yes" }).Count
$chanMatched = ($AllChannelMembers | Where-Object { $_.MissingInTarget -eq "No" }).Count

Write-Host "  Channels processed:  $processedChannels" -ForegroundColor DarkGray
Write-Host "  Total rows:          $($AllChannelMembers.Count) (Matched: $chanMatched, Missing: $chanMissing)" -ForegroundColor DarkGray

# =================================================================#
# FIND MISSING CHANNELS (source channels not in target)
# =================================================================#
Write-Host ""
Write-Host "Comparing channels..." -ForegroundColor Yellow

# Build target channel lookup: "teamname|channelname" -> MembershipType
$TargetChannelLookup = @{}
foreach ($row in $TargetChannels) {
    $team = $row.TeamName
    $chan = $row.ChannelName
    if ([string]::IsNullOrWhiteSpace($team) -or [string]::IsNullOrWhiteSpace($chan)) { continue }
    $key = "$($team.Trim().ToLower())|$($chan.Trim().ToLower())"
    $TargetChannelLookup[$key] = $row.MembershipType
}

$MissingChannels = [System.Collections.Generic.List[PSCustomObject]]::new()
foreach ($srcChan in $SourceChannels) {
    $srcTeamName = $srcChan.TeamName
    $srcChanName = $srcChan.ChannelName
    $tgtTeamKey  = $srcTeamName.Trim().ToLower()
    $teamInTarget = $TargetTeamNames.ContainsKey($tgtTeamKey)

    $reason = $null
    if (-not $teamInTarget) {
        $reason = "Parent team not in target"
    } else {
        $chanKey = "$tgtTeamKey|$($srcChanName.Trim().ToLower())"
        if ($TargetChannelLookup.ContainsKey($chanKey)) {
            continue  # channel exists in target, skip
        }
        $reason = "Channel not found in target team"
    }

    $tgtGroupId = if ($teamInTarget) { $TargetTeamNames[$tgtTeamKey].GroupId } else { $null }

    $MissingChannels.Add([PSCustomObject]@{
        TeamName       = $srcTeamName
        SourceGroupId  = $srcChan.GroupId
        TargetGroupId  = $tgtGroupId
        ChannelName    = $srcChanName
        Description    = $srcChan.Description
        MembershipType = $srcChan.MembershipType
        Reason         = $reason
    })
}

Write-Host "  Source channels:     $($SourceChannels.Count)" -ForegroundColor DarkGray
Write-Host "  Target channels:     $($TargetChannels.Count)" -ForegroundColor DarkGray
Write-Host "  Missing channels:    $($MissingChannels.Count)" -ForegroundColor DarkGray

# =================================================================#
# EXPORT TO EXCEL
# =================================================================#
Write-Host ""
Write-Host "Exporting report to: $OutputPath" -ForegroundColor Yellow

if (Test-Path $OutputPath) {
    try {
        Remove-Item $OutputPath -Force -ErrorAction Stop
    } catch {
        Write-Host "Cannot overwrite output file (it may be open in Excel). Saving with timestamp." -ForegroundColor DarkYellow
        $ts = Get-Date -Format 'yyyy-MM-dd_HHmmss'
        $OutputPath = Join-Path $ReportFolder "Migration Membership Comparison_$ts.xlsx"
        Write-Host "New output: $OutputPath" -ForegroundColor DarkYellow
    }
}

# Sheet 1: Team Summary
if ($TeamSummaryRows.Count -gt 0) {
    $TeamSummaryRows | Export-Excel -Path $OutputPath -WorksheetName "Team Summary" -AutoSize -TableName "TeamSummary"
} else {
    [PSCustomObject]@{ Note = "No matched teams to summarize" } |
        Export-Excel -Path $OutputPath -WorksheetName "Team Summary" -AutoSize
}

# Sheet 2: All Team Members (full roster)
if ($AllTeamMembers.Count -gt 0) {
    $AllTeamMembers | Export-Excel -Path $OutputPath -WorksheetName "Team Members" -AutoSize -TableName "TeamMembers"
}

# Sheet 3: All Channel Members (full roster)
if ($AllChannelMembers.Count -gt 0) {
    $AllChannelMembers | Export-Excel -Path $OutputPath -WorksheetName "Channel Members" -AutoSize -TableName "ChannelMembers"
}

# Sheet 4: Missing Channels
if ($MissingChannels.Count -gt 0) {
    $MissingChannels | Export-Excel -Path $OutputPath -WorksheetName "Missing Channels" -AutoSize -TableName "MissingChannels"
} else {
    [PSCustomObject]@{ Note = "All source channels have a target match" } |
        Export-Excel -Path $OutputPath -WorksheetName "Missing Channels" -AutoSize
}

# Sheet 5: Unmatched Teams
if ($UnmatchedTeams.Count -gt 0) {
    $UnmatchedTeams | Export-Excel -Path $OutputPath -WorksheetName "Unmatched Teams" -AutoSize -TableName "UnmatchedTeams"
} else {
    [PSCustomObject]@{ Note = "All source teams have a target match" } |
        Export-Excel -Path $OutputPath -WorksheetName "Unmatched Teams" -AutoSize
}

# =================================================================#
# FINAL SUMMARY
# =================================================================#
Write-Host ""
Write-Host "========================================" -ForegroundColor Green
Write-Host "  Report saved: $OutputPath"              -ForegroundColor Green
Write-Host "========================================" -ForegroundColor Green
Write-Host "  Source teams:              $($SourceTeamGroups.Count)" -ForegroundColor Green
Write-Host "  Matched teams:             $($TeamSummaryRows.Count)" -ForegroundColor Green
Write-Host "  Unmatched teams:           $($UnmatchedTeams.Count)" -ForegroundColor Green
Write-Host "  ---" -ForegroundColor Green
Write-Host "  Team members total:        $($AllTeamMembers.Count)" -ForegroundColor Green
Write-Host "    Matched in target:       $teamsMatched" -ForegroundColor Green
Write-Host "    Missing from target:     $teamsMissing" -ForegroundColor Green
Write-Host "    Role mismatches:         $(($AllTeamMembers | Where-Object { $_.RoleMismatch -eq 'Yes' }).Count)" -ForegroundColor Green
Write-Host "  Missing channels:          $($MissingChannels.Count)" -ForegroundColor Green
Write-Host "  ---" -ForegroundColor Green
Write-Host "  Channel members total:     $($AllChannelMembers.Count)" -ForegroundColor Green
Write-Host "    Matched in target:       $chanMatched" -ForegroundColor Green
Write-Host "    Missing from target:     $chanMissing" -ForegroundColor Green
Write-Host "    Role mismatches:         $(($AllChannelMembers | Where-Object { $_.RoleMismatch -eq 'Yes' }).Count)" -ForegroundColor Green
Write-Host "========================================" -ForegroundColor Green
