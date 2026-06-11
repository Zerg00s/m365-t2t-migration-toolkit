# Requires: Microsoft.Graph.Users, Microsoft.Graph.Authentication, RSAT-AD-PowerShell

Import-Module Microsoft.Graph.Users
Import-Module Microsoft.Graph.Authentication

# Ensure Active Directory module is available
if (-not (Get-Module -ListAvailable -Name ActiveDirectory)) {
    Write-Error "ActiveDirectory module is not available. Please install RSAT: Active Directory tools."
    exit 1
}
Import-Module ActiveDirectory

# Define paths
$basePath = "C:\PS-Scripts"
$timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
$importPath = Join-Path $basePath "Imports\guest_user_conversion.csv"
$logPath = Join-Path $basePath ("Logs\log_ImmutableID_{0}.txt" -f $timestamp)
$transcriptPath = Join-Path $basePath ("Transcripts\transcript_ImmutableID_{0}.txt" -f $timestamp)
$conversionExportPath = Join-Path $basePath "Exports\ConvertedUsers.csv"
$finalExportPath = Join-Path $basePath ("Exports\conversion_results_ImmutableID_{0}.csv" -f $timestamp)

Start-Transcript -Path $transcriptPath -Append

# Certificate-based Graph connection
$tenantId = "00000000-0000-0000-0000-000000000000"
$clientId = "aafb0b2f-bb52-4498-a011-fae13fd2f373"
$thumbprint = "15D03BD6BA7EADC08862A88649945EA5F202F64C"

Connect-MgGraph -ClientId $clientId -TenantId $tenantId -CertificateThumbprint $thumbprint

$users = Import-Csv -Path $importPath
$convertedUsers = @()
$results = @()

# Create runspace pool
$maxRunspaces = 5
$runspacePool = [RunspaceFactory]::CreateRunspacePool(1, $maxRunspaces)
$runspacePool.Open()
$jobs = @()

# Script block for parallel execution
$scriptBlock = {
    param ($guestUPN, $objectID, $newUPN, $adUPN, $logPath)

    $status = ""
    $oldImmutableID = ""
    $newImmutableID = ""

    Add-Content -Path $logPath -Value "Processing guestUPN: $guestUPN → newUPN: $newUPN → ADUPN: $adUPN → objectID: $objectID"

    try {
        $guest = Get-MgUser -UserId $objectID
        if (-not $guest) { throw "Guest user not found in Graph using objectID" }

        $oldImmutableID = $guest.OnPremisesImmutableId

        $adUser = Get-ADUser -Filter { UserPrincipalName -eq $adUPN } -Properties ObjectGUID, ms-DS-ConsistencyGuid
        if (-not $adUser) { throw "Local AD user not found" }

        $guid = if (-not $oldImmutableID) {
            $adUser.ObjectGUID
        } else {
            $guidBytes = [System.Convert]::FromBase64String($oldImmutableID)
            New-Object Guid (,$guidBytes)
        }

        $guidBytes = $guid.ToByteArray()

        if ($guid -and $guidBytes.Count -gt 0) {
            Set-ADUser -Identity $adUser.DistinguishedName -Replace @{ 'ms-DS-ConsistencyGuid' = $guidBytes }

            $body = @{ onPremisesImmutableId = [System.Convert]::ToBase64String($guidBytes) }
            Invoke-MgGraphRequest -Method PATCH -Uri "https://graph.microsoft.com/v1.0/users/$objectID" -Body $body

            $updatedGuest = Get-MgUser -UserId $objectID
            $newImmutableID = $updatedGuest.OnPremisesImmutableId

            $status = "ImmutableID Injected via Graph"
        } else {
            throw "GUID or byte array is null or invalid"
        }

    } catch {
        $status = "Failed: $($_.Exception.Message)"
    }

    return [PSCustomObject]@{
        guestUPN = $guestUPN
        newUPN = $newUPN
        ADUPN = $adUPN
        oldImmutableID = $oldImmutableID
        newImmutableID = $newImmutableID
        status = $status
    }
}

# Start parallel jobs
foreach ($user in $users) {
    $ps = [PowerShell]::Create()
    $ps.RunspacePool = $runspacePool
    $ps.AddScript($scriptBlock).AddArgument($user.guestUPN).AddArgument($user.objectID).AddArgument($user.newUPN).AddArgument($user.ADUPN).AddArgument($logPath)
    $job = @{
        PowerShell = $ps
        Result     = $ps.BeginInvoke()
        UPN        = $user.guestUPN
    }
    $jobs += $job
    Start-Sleep -Milliseconds 100
}

# Monitor and collect results
$completed = 0
$total = $jobs.Count
while ($completed -lt $total) {
    foreach ($job in $jobs | Where-Object { $_.Result.IsCompleted }) {
        $result = $job.PowerShell.EndInvoke($job.Result)
        $convertedUsers += [PSCustomObject]@{
            guestUPN = $result.guestUPN
            NewUPN = $result.newUPN
            Status = $result.status
        }
        $results += $result
        $job.PowerShell.Dispose()
        $jobs = $jobs | Where-Object { $_.Result -ne $job.Result }
        $completed++
        Write-Host "Completed $completed / $total : $($job.UPN) → $($result.status)"
    }
    Write-Progress -Activity "Injecting ImmutableID" -Status "$completed / $total completed" -PercentComplete (($completed / $total) * 100)
    Start-Sleep -Milliseconds 500
}

# Export results
$convertedUsers | Export-Csv -Path $conversionExportPath -NoTypeInformation
$results | Export-Csv -Path $finalExportPath -NoTypeInformation

Disconnect-MgGraph
Stop-Transcript
