# Requires: Microsoft.Graph.Beta.Users.Actions
Import-Module Microsoft.Graph.Beta.Users.Actions

# Define paths
$basePath = "C:\PS-Scripts"
$timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
$convertedUsersPath = Join-Path $basePath "Exports\ConvertedUsers.csv"
$logPath = Join-Path $basePath ("Logs\log_Conversion_{0}.txt" -f $timestamp)
$transcriptPath = Join-Path $basePath ("Transcripts\transcript_Conversion_{0}.txt" -f $timestamp)

Start-Transcript -Path $transcriptPath -Append
Write-Host "`n--- Phase 2: Converting Guest Accounts to Members (Parallel) ---`n" -ForegroundColor Cyan
Connect-MgGraph -Scopes "User.ReadWrite.All","User-ConvertToInternal.ReadWrite.All"

$verifiedDomains = @("fabrikam.onmicrosoft.com", "fabrikam.com")
$convertedUsers = Import-Csv -Path $convertedUsersPath

# Create runspace pool
$maxRunspaces = 5
$runspacePool = [RunspaceFactory]::CreateRunspacePool(1, $maxRunspaces)
$runspacePool.Open()
$jobs = @()

# Script block for conversion
$conversionScriptBlock = {
    param ($objectID, $guestUPN, $newUPN, $verifiedDomains, $logPath)

    try {
        $newUPNDomain = $newUPN.Split("@")[-1].ToLower()
        if (-not ($verifiedDomains -contains $newUPNDomain)) {
            Add-Content -Path $logPath -Value "[$guestUPN] Skipped conversion. Domain '$newUPNDomain' is not verified."
            return
        }

        $mgUser = Get-MgBetaUser -UserId $guestUPN
        if (-not $mgUser) {
            Add-Content -Path $logPath -Value "[$guestUPN] Skipped conversion. User not found in Graph."
            return
        }

        $tempPassword = "R@nd0mN3wP@$$w0rd!"
        $conversionParams = @{
            userPrincipalName = $newUPN
            passwordProfile = @{
                password = $tempPassword
                forceChangePasswordNextSignIn = $true
            }
        }

        Convert-MgBetaUserExternalToInternalMemberUser -UserId $mgUser.Id -Body $conversionParams
        Add-Content -Path $logPath -Value "[$guestUPN] Successfully converted to member: $newUPN"
    } catch {
        Add-Content -Path $logPath -Value "[$guestUPN] Conversion failed: $($_.Exception.Message)"
    }
}

# Start parallel jobs
foreach ($user in $convertedUsers) {
    $ps = [PowerShell]::Create()
    $ps.RunspacePool = $runspacePool
    $ps.AddScript($conversionScriptBlock).AddArgument($user.objectID).AddArgument($user.GuestUPN).AddArgument($user.NewUPN).AddArgument($verifiedDomains).AddArgument($logPath)
    $job = @{
        PowerShell = $ps
        Result     = $ps.BeginInvoke()
        UPN        = $user.GuestUPN
    }
    $jobs += $job
    Start-Sleep -Milliseconds 100
}

# Monitor and collect results
$completed = 0
$total = $jobs.Count
while ($completed -lt $total) {
    foreach ($job in $jobs | Where-Object { $_.Result.IsCompleted }) {
        $job.PowerShell.EndInvoke($job.Result)
        $job.PowerShell.Dispose()
        $jobs = $jobs | Where-Object { $_.Result -ne $job.Result }
        $completed++
        Write-Host "Completed conversion $completed / $total : $($job.UPN)"
    }
    Write-Progress -Activity "Converting Guest Accounts" -Status "$completed / $total completed" -PercentComplete (($completed / $total) * 100)
    Start-Sleep -Milliseconds 500
}

# Cleanup
$runspacePool.Close()
$runspacePool.Dispose()
Stop-Transcript
