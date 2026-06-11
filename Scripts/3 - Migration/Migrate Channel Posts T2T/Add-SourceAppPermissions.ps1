param([Parameter(Mandatory)][string]$ClientId)

$permNames = @(
    'Team.ReadBasic.All',
    'Channel.ReadBasic.All',
    'ChannelMessage.Read.All',
    'User.Read.All'
)

Write-Host "Resolving application (Role) permission GUIDs from Microsoft Graph service principal..."
$graphSp = az ad sp show --id 00000003-0000-0000-c000-000000000000 | ConvertFrom-Json

$resourceAccess = foreach ($name in $permNames) {
    $role = $graphSp.appRoles | Where-Object { $_.value -eq $name }
    if (-not $role) { throw "Application permission '$name' not found on Microsoft Graph" }
    Write-Host "  $name -> $($role.id)"
    [ordered]@{ id = [string]$role.id; type = "Role" }
}

# Merge with existing requiredResourceAccess (preserve delegated permissions already there)
$existingApp = az ad app show --id $ClientId | ConvertFrom-Json
$existing = @($existingApp.requiredResourceAccess | Where-Object { $_.resourceAppId -eq "00000003-0000-0000-c000-000000000000" })

$existingAccess = if ($existing.Count -gt 0) {
    @($existing[0].resourceAccess | Where-Object { $_.type -eq "Scope" })
} else { @() }

$merged = @($existingAccess) + @($resourceAccess)

$body = @{
    requiredResourceAccess = @(
        @{
            resourceAppId  = "00000003-0000-0000-c000-000000000000"
            resourceAccess = $merged
        }
    )
} | ConvertTo-Json -Depth 5

$tmpFile = [System.IO.Path]::GetTempFileName()
$body | Set-Content -Path $tmpFile -Encoding UTF8

$objectId = $existingApp.id
Write-Host "Applying permissions to app $objectId..."

az rest --method PATCH `
    --uri "https://graph.microsoft.com/v1.0/applications/$objectId" `
    --body "@$tmpFile" `
    --headers "Content-Type=application/json"

Remove-Item $tmpFile -Force

if ($LASTEXITCODE -ne 0) { throw "Failed to apply permissions." }
Write-Host "Done. Remember to grant admin consent in the source tenant portal."
