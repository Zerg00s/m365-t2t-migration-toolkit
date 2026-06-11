Connect-MicrosoftTeams

$teams = @(Get-Team)
$total = $teams.Count
$errors = 0

Write-Host "Found $total teams to archive" -ForegroundColor Cyan
Write-Host ""

for ($i = 0; $i -lt $total; $i++) {
    $team = $teams[$i]
    $num = $i + 1
    Write-Host "[$num/$total] Archiving: $($team.DisplayName)" -ForegroundColor Yellow
    try {
        Set-TeamArchivedState -GroupId $team.GroupId -Archived $true -SetSPOSiteReadOnlyForMembers $true
        Write-Host "  Done" -ForegroundColor Green
    }
    catch {
        $errors++
        Write-Host "  FAILED: $_" -ForegroundColor Red
    }
}

Write-Host ""
Write-Host "Finished. $total processed, $errors errors." -ForegroundColor Cyan
