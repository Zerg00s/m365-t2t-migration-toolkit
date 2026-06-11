$csvPath = Join-Path $PSScriptRoot "9 - All Source Sites.csv"
$sites = Import-Csv -Path $csvPath

$total = $sites.Count
$current = 0
$errors = 0

Write-Host "Found $total sites to lock" -ForegroundColor Cyan
Write-Host ""

foreach ($site in $sites) {
    $current++
    $url = $site.Url.Trim()
    if ([string]::IsNullOrWhiteSpace($url)) { continue }

    Write-Host "[$current/$total] Locking: $url" -ForegroundColor Yellow
    try {
        Connect-PnPOnline -Url $url -UseWebLogin
        Set-PnPSite -Identity $url -LockState ReadOnly
        Write-Host "  Done" -ForegroundColor Green
    }
    catch {
        $errors++
        Write-Host "  FAILED: $_" -ForegroundColor Red
    }
}

Write-Host ""
Write-Host "Finished. $current processed, $errors errors." -ForegroundColor Cyan
