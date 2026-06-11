
Connect-MicrosoftTeams

# Get all Teams for a specific user
$Teams = Get-Team -User Juan.Kabir@contoso.com

$Teams.DisplayName
Write-Host "Total Teams Found for user $($Teams.Count)"  -ForegroundColor Green





