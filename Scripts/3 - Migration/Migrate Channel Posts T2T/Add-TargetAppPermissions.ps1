param([Parameter(Mandatory)][string]$ClientId)

$permNames = @(
    'Team.ReadBasic.All',
    'Channel.ReadBasic.All',
    'ChannelMessage.Read.All',
    'User.Read.All',
    'ChannelMessage.Send'
)

Write-Host "Resolving delegated permission GUIDs from Microsoft Graph service principal..."
$graphSp = az ad sp show --id 00000003-0000-0000-c000-000000000000 | ConvertFrom-Json

$resourceAccess = foreach ($name in $permNames) {
    $scope = $graphSp.oauth2PermissionScopes | Where-Object { $_.value -eq $name }
    if (-not $scope) { throw "Delegated permission '$name' not found on Microsoft Graph" }
    Write-Host "  $name -> $($scope.id)"
    [ordered]@{ id = [string]$scope.id; type = "Scope" }
}

$body = @{
    requiredResourceAccess = @(
        @{
            resourceAppId  = "00000003-0000-0000-c000-000000000000"
            resourceAccess = @($resourceAccess)
        }
    )
} | ConvertTo-Json -Depth 5

$tmpFile = [System.IO.Path]::GetTempFileName()
$body | Set-Content -Path $tmpFile -Encoding UTF8

$objectId = (az ad app show --id $ClientId | ConvertFrom-Json).id
Write-Host "Applying permissions to app $objectId..."

az rest --method PATCH `
    --uri "https://graph.microsoft.com/v1.0/applications/$objectId" `
    --body "@$tmpFile" `
    --headers "Content-Type=application/json"

Remove-Item $tmpFile -Force

if ($LASTEXITCODE -ne 0) { throw "Failed to apply permissions." }
Write-Host "Done. Remember to grant admin consent in the target tenant portal."
