#Requires -Modules MicrosoftTeams

<#
.SYNOPSIS
    Applies the Teams application access policy required for the migration
    app to post messages via ChannelMessage.Send.

.DESCRIPTION
    Creates a CsApplicationAccessPolicy scoped to the migration app and
    grants it globally. Must be run by a Teams Administrator or Global Admin.

    Policy propagation can take up to 30 minutes.

.EXAMPLE
    .\3-Setup-TeamsPolicy.ps1 -ClientId "45a8dcf0-..." -TenantId "872e58d1-..."
#>

param(
    [Parameter(Mandatory)][string]$ClientId,
    [Parameter(Mandatory)][string]$TenantId
)

$PolicyName = "MigrationPolicy"

Write-Host "Connecting to Microsoft Teams (target tenant)..." -ForegroundColor Cyan
Connect-MicrosoftTeams -TenantId $TenantId

Write-Host "Creating application access policy '$PolicyName'..." -ForegroundColor Cyan
New-CsApplicationAccessPolicy `
    -Identity    $PolicyName `
    -AppIds      $ClientId `
    -Description "Allow Teams migration app to post channel messages"

Write-Host "Granting policy globally (this can take up to 30 minutes to propagate)..." -ForegroundColor Cyan
Grant-CsApplicationAccessPolicy -PolicyName $PolicyName -Global

Write-Host "Done." -ForegroundColor Green
