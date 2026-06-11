#Requires -Modules Microsoft.Graph.Authentication

<#
.SYNOPSIS
    Bulk Teams chat migration — two-phase orchestrator.

.DESCRIPTION
    FETCH phase : connects to source tenant ONCE, reads all channel messages,
                  saves everything to disk as JSON cache files.
    POST phase  : connects to destination tenant ONCE, posts all cached messages.

    Phases can be run together (default) or separately:
      -Mode All       run fetch then post (default)
      -Mode FetchOnly only read and cache from source
      -Mode PostOnly  only post from existing cache to destination

    The disk cache doubles as a resume checkpoint:
    already-cached channels are skipped on re-run.

.PARAMETER MappingCsv
    Path to CSV with columns: SourceTeamId, DestTeamId, TeamName

.PARAMETER CachePath
    Folder where fetched messages are stored as JSON. Default: .\MigrationCache

.PARAMETER ReportPath
    Folder for logs and HTML/CSV reports. Default: .\MigrationReport
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)][string]$MappingCsv,
    [string]$ReportPath  = ".\MigrationReport",
    [string]$CachePath   = ".\MigrationCache",

    [Parameter(Mandatory)][string]$SourceClientId,
    [Parameter(Mandatory)][string]$SourceTenantId,
    [Parameter(Mandatory)][string]$DestClientId,
    [Parameter(Mandatory)][string]$DestTenantId,
    [string]$SourceCertThumbprint,
    [string]$DestCertThumbprint,

    [switch]$IncludePrivateChannels,

    [ValidateSet('All','FetchOnly','PostOnly')]
    [string]$Mode = 'All',

    [int]$BatchSize     = 20,
    [int]$BatchDelaySec = 5,
    [int]$TeamLimit     = 0
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"
$startTime = Get-Date

#region ── Folders & Logging ──────────────────────────────────────────────────

foreach ($dir in @($ReportPath, $CachePath)) {
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir | Out-Null }
}

$logFile     = Join-Path $ReportPath "migration_$(Get-Date -Format 'yyyyMMdd_HHmmss').log"
$script:LogLock = [System.Object]::new()

function Write-Log {
    param([string]$Message, [string]$Level = "INFO", [switch]$NoFile)
    $ts    = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $color = switch ($Level) {
        "ERROR"   { "Red"     }
        "WARN"    { "Yellow"  }
        "SUCCESS" { "Green"   }
        "DRY"     { "Magenta" }
        "HEADER"  { "Cyan"    }
        default   { "White"   }
    }
    $line = "[$ts][$Level] $Message"
    [System.Threading.Monitor]::Enter($script:LogLock)
    try {
        Write-Host $line -ForegroundColor $color
        if (-not $NoFile) { Add-Content -Path $logFile -Value $line -Encoding UTF8 }
    } finally {
        [System.Threading.Monitor]::Exit($script:LogLock)
    }
}

#endregion

#region ── Graph Helpers ───────────────────────────────────────────────────────

function Connect-SourceGraph {
    Write-Log "Connecting to source tenant ($SourceTenantId)..." -Level "HEADER"
    $params = @{ TenantId = $SourceTenantId; ClientId = $SourceClientId }
    if ($SourceCertThumbprint) { $params["CertificateThumbprint"] = $SourceCertThumbprint }
    else { $params["Scopes"] = @("Team.ReadBasic.All","Channel.ReadBasic.All","ChannelMessage.Read.All","User.Read.All") }
    Connect-MgGraph @params -NoWelcome
    Write-Log "Connected to source tenant." -Level "SUCCESS"
}

function Connect-DestGraph {
    Write-Log "Connecting to destination tenant ($DestTenantId)..." -Level "HEADER"
    $params = @{ TenantId = $DestTenantId; ClientId = $DestClientId }
    if ($DestCertThumbprint) { $params["CertificateThumbprint"] = $DestCertThumbprint }
    else { $params["Scopes"] = @("Team.ReadBasic.All","Channel.ReadBasic.All","ChannelMessage.Send") }
    Connect-MgGraph @params -NoWelcome
    Write-Log "Connected to destination tenant." -Level "SUCCESS"
}

function Invoke-GraphSafe {
    param([string]$Uri, [string]$Method = "GET", [object]$Body = $null, [int]$MaxRetries = 5)
    $attempt = 0
    while ($true) {
        try {
            $p = @{ Uri = $Uri; Method = $Method }
            if ($Body) { $p["Body"] = ($Body | ConvertTo-Json -Depth 20); $p["ContentType"] = "application/json" }
            return Invoke-MgGraphRequest @p
        }
        catch {
            $attempt++
            $err = $_.Exception.Message
            if ($err -match "429|throttl|Too Many") {
                if ($attempt -ge $MaxRetries) { throw }
                $wait = [Math]::Min(120, 15 * $attempt)
                Write-Log "Throttled ($attempt/$MaxRetries). Waiting ${wait}s..." -Level "WARN"
                Start-Sleep -Seconds $wait
            }
            elseif ($err -match "503|502|500|timeout" -and $attempt -lt $MaxRetries) {
                Start-Sleep -Seconds (5 * $attempt)
            }
            else { throw }
        }
    }
}

function Get-AllPages {
    param([string]$Uri)
    $all      = [System.Collections.Generic.List[object]]::new()
    $nextLink = $Uri
    do {
        $r = Invoke-GraphSafe -Uri $nextLink
        if ($r.value) { $all.AddRange($r.value) }
        $nextLink = if ($r.PSObject.Properties['@odata.nextLink']) { $r.'@odata.nextLink' } else { $null }
    } while ($nextLink)
    return $all
}

#endregion

#region ── Message Formatting ─────────────────────────────────────────────────

function Format-MsgBody {
    param([object]$Msg)
    $sender  = try { $Msg.from.user.displayName }       catch { $null }
    if (-not $sender) { $sender = try { $Msg.from.application.displayName } catch { $null } }
    if (-not $sender) { $sender = "Unknown" }

    $ts      = try { ([datetime]$Msg.createdDateTime).ToLocalTime().ToString("yyyy-MM-dd hh:mm tt") } catch { "(unknown time)" }
    $header  = "[$sender | $ts]"
    $cType   = try { $Msg.body.contentType } catch { "text" }
    if (-not $cType) { $cType = "text" }
    $content = try { $Msg.body.content } catch { "" }
    if (-not $content) { $content = "" }
    $subject = try { $Msg.subject } catch { $null }

    $attachNote = ""
    $attachments = try { $Msg.attachments } catch { $null }
    if ($attachments -and @($attachments).Count -gt 0) {
        $names = (@($attachments) | ForEach-Object {
            $n = try { $_.name } catch { $null }
            if (-not $n) { $n = try { $_.contentType } catch { "(file)" } }
            if (-not $n) { $n = "(file)" }
            $n
        }) -join ", "
        $attachNote = if ($cType -eq "html") { "<br/><em>Attachment not migrated: $names</em>" } else { "`nAttachment not migrated: $names" }
    }

    $subjectLine = ""
    if ($subject) {
        $subjectLine = if ($cType -eq "html") { "<strong>Re: $subject</strong><br/>" } else { "Re: $subject`n" }
    }

    $body = if ($cType -eq "html") {
        "<p><strong>$header</strong></p>$subjectLine$content$attachNote"
    } else {
        "$header`n$subjectLine$content$attachNote"
    }

    return @{ contentType = $cType; content = $body }
}

#endregion

#region ── FETCH Phase ────────────────────────────────────────────────────────

function Invoke-FetchPhase {
    param([array]$Mappings)

    Write-Log ""
    Write-Log "══════════════════════════════════════════════════" -Level "HEADER"
    Write-Log "  FETCH PHASE — Reading from source tenant         " -Level "HEADER"
    Write-Log "══════════════════════════════════════════════════" -Level "HEADER"
    Write-Log ""

    Connect-SourceGraph

    $teamTotal = $Mappings.Count

    for ($ti = 0; $ti -lt $teamTotal; $ti++) {
        $mapping    = $Mappings[$ti]
        $srcTeamId  = $mapping.SourceTeamId
        $teamName   = $mapping.TeamName

        Write-Progress -Id 0 -Activity "FETCH  |  Team $($ti+1) of $teamTotal" `
            -Status $teamName `
            -PercentComplete ([int]($ti / $teamTotal * 100))

        $teamDir = Join-Path $CachePath $srcTeamId
        if (-not (Test-Path $teamDir)) { New-Item -ItemType Directory -Path $teamDir | Out-Null }

        # Save mapping meta alongside cache
        $mapping | ConvertTo-Json | Out-File (Join-Path $teamDir "_meta.json") -Encoding UTF8 -Force

        Write-Log "[$teamName] Fetching channel list..."
        $srcChannels = try {
            @(Get-AllPages -Uri "https://graph.microsoft.com/v1.0/teams/$srcTeamId/channels")
        } catch {
            Write-Log "[$teamName] Failed to read channels: $_" -Level "ERROR"
            continue
        }

        $chanTotal = $srcChannels.Count

        for ($ci = 0; $ci -lt $chanTotal; $ci++) {
            $chan      = $srcChannels[$ci]
            $chanName  = $chan.displayName
            $isPrivate = $chan.membershipType -eq "private"

            Write-Progress -Id 1 -ParentId 0 -Activity "Channel $($ci+1) of $chanTotal" `
                -Status $chanName `
                -PercentComplete ([int]($ci / $chanTotal * 100))

            if ($isPrivate -and -not $IncludePrivateChannels) {
                Write-Log "  [$teamName / $chanName] Skipped (private channel)." -Level "WARN"
                continue
            }

            $safeId    = $chan.id -replace '[\\/:*?"<>|]', '_'
            $cacheFile = Join-Path $teamDir "$safeId.json"
            if (Test-Path $cacheFile) {
                Write-Log "  [$teamName / $chanName] Already cached — skipping." -Level "WARN"
                continue
            }

            Write-Log "  [$teamName / $chanName] Fetching messages..."

            $rawMessages = try {
                Get-AllPages -Uri "https://graph.microsoft.com/v1.0/teams/$srcTeamId/channels/$($chan.id)/messages"
            } catch {
                Write-Log "  [$teamName / $chanName] Failed to read messages: $_" -Level "ERROR"
                continue
            }

            $messages = @(
                $rawMessages |
                Where-Object { $_.messageType -eq "message" -and -not $_.deletedDateTime } |
                Sort-Object   { try { [datetime]$_.createdDateTime } catch { [datetime]::MinValue } }
            )
            $msgTotal = $messages.Count
            $msgData  = [System.Collections.Generic.List[object]]::new()
            $mi       = 0

            foreach ($msg in $messages) {
                $mi++
                Write-Progress -Id 2 -ParentId 1 -Activity "Fetching messages" `
                    -Status "$mi / $msgTotal" `
                    -PercentComplete ([int]($mi / [Math]::Max($msgTotal,1) * 100))

                $rawReplies = try {
                    Get-AllPages -Uri "https://graph.microsoft.com/v1.0/teams/$srcTeamId/channels/$($chan.id)/messages/$($msg.id)/replies"
                } catch { [System.Collections.Generic.List[object]]::new() }

                $replies = @(
                    $rawReplies |
                    Where-Object { $_.messageType -eq "message" } |
                    Sort-Object   { try { [datetime]$_.createdDateTime } catch { [datetime]::MinValue } }
                )

                $msgData.Add([pscustomobject]@{ Message = $msg; Replies = $replies })
            }

            Write-Progress -Id 2 -Completed

            @{
                ChannelName = $chanName
                Messages    = $msgData
            } | ConvertTo-Json -Depth 20 | Out-File $cacheFile -Encoding UTF8

            Write-Log "  [$teamName / $chanName] Cached $msgTotal messages." -Level "SUCCESS"
        }

        Write-Progress -Id 1 -Completed
        Write-Log "[$teamName] Fetch complete." -Level "SUCCESS"
    }

    Write-Progress -Id 0 -Completed

    try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch {}
    Write-Log ""
    Write-Log "FETCH phase complete." -Level "SUCCESS"
}

#endregion

#region ── POST Phase ─────────────────────────────────────────────────────────

function Invoke-PostPhase {
    param([array]$Mappings)

    Write-Log ""
    Write-Log "══════════════════════════════════════════════════" -Level "HEADER"
    Write-Log "  POST PHASE — Writing to destination tenant       " -Level "HEADER"
    Write-Log "══════════════════════════════════════════════════" -Level "HEADER"
    Write-Log ""

    Connect-DestGraph

    $script:Results = [System.Collections.Concurrent.ConcurrentBag[hashtable]]::new()
    $teamSummaries  = [System.Collections.Generic.List[hashtable]]::new()
    $teamTotal      = $Mappings.Count

    for ($ti = 0; $ti -lt $teamTotal; $ti++) {
        $mapping    = $Mappings[$ti]
        $srcTeamId  = $mapping.SourceTeamId
        $destTeamId = $mapping.DestTeamId
        $teamName   = $mapping.TeamName
        $teamStart  = Get-Date

        Write-Progress -Id 0 -Activity "POST  |  Team $($ti+1) of $teamTotal" `
            -Status $teamName `
            -PercentComplete ([int]($ti / $teamTotal * 100))

        $teamDir = Join-Path $CachePath $srcTeamId

        if (-not (Test-Path $teamDir)) {
            Write-Log "[$teamName] No cache found — run FetchOnly first." -Level "WARN"
            $teamSummaries.Add(@{ TeamName = $teamName; Status = "NoCache"; Posted = 0; Failed = 0; Channels = 0; Duration = "0s" })
            continue
        }

        Write-Log ""
        Write-Log "══════════════════════════════════════" -Level "HEADER"
        Write-Log "Team: $teamName" -Level "HEADER"
        Write-Log "  Source : $srcTeamId" -Level "HEADER"
        Write-Log "  Dest   : $destTeamId" -Level "HEADER"
        Write-Log "══════════════════════════════════════" -Level "HEADER"

        # Build dest channel name→ID map
        $destChannelMap = @{}
        try {
            @(Get-AllPages -Uri "https://graph.microsoft.com/v1.0/teams/$destTeamId/channels") |
                ForEach-Object { $destChannelMap[$_.displayName.Trim().ToLower()] = $_.id }
        } catch {
            Write-Log "[$teamName] Failed to read dest channels: $_" -Level "ERROR"
            $teamSummaries.Add(@{ TeamName = $teamName; Status = "DestReadError"; Posted = 0; Failed = 0; Channels = 0; Duration = "0s" })
            continue
        }

        $chanFiles   = @(Get-ChildItem $teamDir -Filter "*.json" | Where-Object { $_.Name -ne "_meta.json" })
        $chanTotal   = $chanFiles.Count
        $totalPosted = 0
        $totalFailed = 0

        for ($ci = 0; $ci -lt $chanTotal; $ci++) {
            $chanData  = Get-Content $chanFiles[$ci].FullName -Raw | ConvertFrom-Json
            $chanName  = $chanData.ChannelName
            $destChanId = $destChannelMap[$chanName.Trim().ToLower()]

            Write-Progress -Id 1 -ParentId 0 -Activity "Channel $($ci+1) of $chanTotal" `
                -Status $chanName `
                -PercentComplete ([int]($ci / $chanTotal * 100))

            if (-not $destChanId) {
                Write-Log "  [$teamName / $chanName] No matching dest channel — skipped." -Level "WARN"
                $script:Results.Add(@{ TeamName = $teamName; ChannelName = $chanName; Status = "NoDestChannel"; Posted = 0; Failed = 0 })
                continue
            }

            $messages = @($chanData.Messages)
            $msgTotal = $messages.Count
            $posted   = 0
            $failed   = 0
            $batch    = 0

            Write-Log "  [$teamName / $chanName] Posting $msgTotal messages..."

            for ($mi = 0; $mi -lt $msgTotal; $mi++) {
                $entry   = $messages[$mi]
                $msg     = $entry.Message
                $replies = @($entry.Replies)

                Write-Progress -Id 2 -ParentId 1 -Activity "Posting messages" `
                    -Status "$($mi+1) / $msgTotal  |  Posted: $posted  Failed: $failed" `
                    -PercentComplete ([int](($mi+1) / [Math]::Max($msgTotal,1) * 100))

                if ($WhatIfPreference) { $posted++; continue }

                if ($null -eq $msg) {
                    Write-Log "    Skipping entry $mi — Message is null in cache (source message may have had no body)." -Level "WARN"
                    $failed++
                    continue
                }

                try {
                    $body    = Format-MsgBody -Msg $msg
                    $created = Invoke-GraphSafe `
                        -Uri    "https://graph.microsoft.com/v1.0/teams/$destTeamId/channels/$destChanId/messages" `
                        -Method POST -Body @{ messageType = "message"; body = $body }

                    # Safely extract the created message id (works for both Hashtable and PSCustomObject)
                    $createdId = if ($created -is [hashtable]) { $created['id'] }
                                 elseif ($created) { try { $created.id } catch { $null } }
                                 else { $null }

                    if (-not $createdId) {
                        Write-Log "    WARNING: POST returned no id for message index $mi — skipping replies." -Level "WARN"
                    }

                    foreach ($reply in $replies) {
                        if (-not $createdId) { break }
                        $replyBody = Format-MsgBody -Msg $reply
                        Invoke-GraphSafe `
                            -Uri    "https://graph.microsoft.com/v1.0/teams/$destTeamId/channels/$destChanId/messages/$createdId/replies" `
                            -Method POST -Body @{ messageType = "message"; body = $replyBody } | Out-Null
                        Start-Sleep -Milliseconds 250
                    }

                    $posted++
                    $batch++
                    if ($batch -ge $BatchSize) { Start-Sleep -Seconds $BatchDelaySec; $batch = 0 }
                }
                catch {
                    $msgId = try { if ($msg -is [hashtable]) { $msg['id'] } else { $msg.id } } catch { '(unknown)' }
                    $pos   = try { $_.InvocationInfo.PositionMessage } catch { '' }
                    Write-Log "    Failed msg ${msgId}: $_  $pos" -Level "WARN"
                    $failed++
                }
            }

            Write-Progress -Id 2 -Completed

            $totalPosted += $posted
            $totalFailed += $failed
            $script:Results.Add(@{ TeamName = $teamName; ChannelName = $chanName; Status = "Done"; Posted = $posted; Failed = $failed })
            Write-Log "  [$teamName / $chanName] Posted: $posted  Failed: $failed" -Level "SUCCESS"
        }

        Write-Progress -Id 1 -Completed

        $duration = [Math]::Round(((Get-Date) - $teamStart).TotalMinutes, 1)
        Write-Log "[$teamName] Complete — $chanTotal channels, $totalPosted posted, $totalFailed failed. (${duration}m)" -Level "SUCCESS"
        $teamSummaries.Add(@{
            TeamName = $teamName; SourceTeamId = $srcTeamId; DestTeamId = $destTeamId
            Status = "Done"; Posted = $totalPosted; Failed = $totalFailed; Channels = $chanTotal; Duration = "${duration}m"
        })
    }

    Write-Progress -Id 0 -Completed
    try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch {}

    Write-Log ""
    Write-Log "POST phase complete." -Level "SUCCESS"
    return ,$teamSummaries
}

#endregion

#region ── Report ─────────────────────────────────────────────────────────────

function New-MigrationReport {
    param([array]$TeamSummaries)

    $csvReport  = Join-Path $ReportPath "migration_results.csv"
    $htmlReport = Join-Path $ReportPath "migration_report.html"

    $script:Results | ForEach-Object {
        [PSCustomObject]@{ TeamName = $_.TeamName; ChannelName = $_.ChannelName; Status = $_.Status; Posted = $_.Posted; Failed = $_.Failed }
    } | Export-Csv -Path $csvReport -NoTypeInformation -Encoding UTF8

    $totalPosted   = ($TeamSummaries | Measure-Object -Property Posted   -Sum).Sum
    $totalFailed   = ($TeamSummaries | Measure-Object -Property Failed   -Sum).Sum
    $totalChannels = ($TeamSummaries | Measure-Object -Property Channels -Sum).Sum
    $elapsed       = [Math]::Round(((Get-Date) - $startTime).TotalMinutes, 1)
    $doneCount     = @($TeamSummaries | Where-Object { $_.Status -eq "Done"  }).Count
    $errorCount    = @($TeamSummaries | Where-Object { $_.Status -ne "Done"  }).Count

    $channelRows = ($script:Results | ForEach-Object {
        $bg = switch ($_.Status) { "Done" { "#d4edda" } "NoDestChannel" { "#fff3cd" } default { "#f8d7da" } }
        "<tr style='background:$bg'><td>$($_.TeamName)</td><td>$($_.ChannelName)</td><td>$($_.Status)</td><td>$($_.Posted)</td><td>$($_.Failed)</td></tr>"
    }) -join "`n"

    $teamRows = ($TeamSummaries | ForEach-Object {
        $bg = if ($_.Status -eq "Done") { "#d4edda" } else { "#f8d7da" }
        "<tr style='background:$bg'><td>$($_.TeamName)</td><td>$($_.Status)</td><td>$($_.Channels)</td><td>$($_.Posted)</td><td>$($_.Failed)</td><td>$($_.Duration)</td></tr>"
    }) -join "`n"

    $html = @"
<!DOCTYPE html><html lang="en"><head><meta charset="UTF-8"><title>Teams Migration Report</title>
<style>
body{font-family:Segoe UI,Arial,sans-serif;margin:30px;background:#f5f5f5;color:#333}
h1{color:#0078d4}h2{color:#444;margin-top:30px}
.grid{display:grid;grid-template-columns:repeat(4,1fr);gap:16px;margin:20px 0}
.card{background:#fff;border-radius:8px;padding:20px;box-shadow:0 1px 4px rgba(0,0,0,.1);text-align:center}
.num{font-size:2em;font-weight:bold;color:#0078d4}.lbl{font-size:.85em;color:#888;margin-top:4px}
table{border-collapse:collapse;width:100%;background:#fff;border-radius:8px;overflow:hidden;box-shadow:0 1px 4px rgba(0,0,0,.1);margin-bottom:30px}
th{background:#0078d4;color:#fff;padding:10px 14px;text-align:left;font-size:.85em}
td{padding:8px 14px;border-bottom:1px solid #eee;font-size:.85em}
</style></head><body>
<h1>Teams Bulk Migration Report</h1>
<p>Generated: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') &nbsp;|&nbsp; Duration: ${elapsed} min</p>
<div class="grid">
  <div class="card"><div class="num">$($TeamSummaries.Count)</div><div class="lbl">Teams</div></div>
  <div class="card"><div class="num" style="color:#28a745">$doneCount</div><div class="lbl">Completed</div></div>
  <div class="card"><div class="num" style="color:#dc3545">$errorCount</div><div class="lbl">Errors</div></div>
  <div class="card"><div class="num">$totalChannels</div><div class="lbl">Channels</div></div>
  <div class="card"><div class="num" style="color:#28a745">$totalPosted</div><div class="lbl">Messages Posted</div></div>
  <div class="card"><div class="num" style="color:#dc3545">$totalFailed</div><div class="lbl">Messages Failed</div></div>
</div>
<h2>Team Summary</h2>
<table><thead><tr><th>Team</th><th>Status</th><th>Channels</th><th>Posted</th><th>Failed</th><th>Duration</th></tr></thead>
<tbody>$teamRows</tbody></table>
<h2>Channel Detail</h2>
<table><thead><tr><th>Team</th><th>Channel</th><th>Status</th><th>Posted</th><th>Failed</th></tr></thead>
<tbody>$channelRows</tbody></table>
</body></html>
"@
    $html | Out-File $htmlReport -Encoding UTF8
    Write-Log "Reports saved:" -Level "SUCCESS"
    Write-Log "  HTML : $htmlReport" -Level "SUCCESS"
    Write-Log "  CSV  : $csvReport"  -Level "SUCCESS"
    Write-Log "  Log  : $logFile"    -Level "SUCCESS"
}

#endregion

#region ── MAIN ───────────────────────────────────────────────────────────────

Write-Log "══════════════════════════════════════════════════" -Level "HEADER"
Write-Log "  Bulk Teams Migration" -Level "HEADER"
Write-Log "  Mode          : $Mode" -Level "HEADER"
Write-Log "  Source Tenant : $SourceTenantId" -Level "HEADER"
Write-Log "  Dest Tenant   : $DestTenantId" -Level "HEADER"
Write-Log "  Mapping CSV   : $MappingCsv" -Level "HEADER"
Write-Log "  Cache Path    : $CachePath" -Level "HEADER"
if ($WhatIfPreference) { Write-Log "  *** DRY RUN — no messages will be posted ***" -Level "DRY" }
Write-Log "══════════════════════════════════════════════════" -Level "HEADER"

if (-not (Test-Path $MappingCsv)) {
    Write-Log "Mapping CSV not found: $MappingCsv" -Level "ERROR"
    exit 1
}

$mappings = @(Import-Csv $MappingCsv | ForEach-Object {
    @{
        SourceTeamId = $_.SourceTeamId.Trim()
        DestTeamId   = $_.DestTeamId.Trim()
        TeamName     = if ($_.PSObject.Properties['TeamName'] -and $_.TeamName) { $_.TeamName.Trim() } else { $_.SourceTeamId.Trim() }
    }
})

$valid   = @($mappings | Where-Object { $_.SourceTeamId -and $_.DestTeamId })
$invalid = @($mappings | Where-Object { -not $_.SourceTeamId -or -not $_.DestTeamId })

if ($invalid.Count -gt 0) {
    Write-Log "$($invalid.Count) CSV rows skipped (missing SourceTeamId or DestTeamId)." -Level "WARN"
}

if ($TeamLimit -gt 0) {
    $valid = $valid | Select-Object -First $TeamLimit
    Write-Log "TeamLimit: processing first $TeamLimit teams only." -Level "WARN"
}

Write-Log "Teams to process: $($valid.Count)"

if ($Mode -in @('All','FetchOnly')) {
    Invoke-FetchPhase -Mappings $valid
}

if ($Mode -in @('All','PostOnly')) {
    $teamSummaries = Invoke-PostPhase -Mappings $valid
    New-MigrationReport -TeamSummaries $teamSummaries
}

$elapsed = [Math]::Round(((Get-Date) - $startTime).TotalMinutes, 1)
Write-Log ""
Write-Log "══════════════════════════════════════════" -Level "HEADER"
Write-Log "  All done. Duration: ${elapsed} minutes" -Level "SUCCESS"
Write-Log "══════════════════════════════════════════" -Level "HEADER"

#endregion
