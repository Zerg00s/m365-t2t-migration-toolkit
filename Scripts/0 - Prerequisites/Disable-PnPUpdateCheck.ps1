$host.ui.RawUI.WindowTitle = "Disable PnP Update Check"

Write-Host ""
Write-Host "=== Disable PnP.PowerShell Update Check ===" -ForegroundColor "Cyan"
Write-Host ""

$current = [System.Environment]::GetEnvironmentVariable("PNPPOWERSHELL_UPDATECHECK", "User")

if ($current -eq "Off") {
    Write-Host "PNPPOWERSHELL_UPDATECHECK is already set to 'Off'." -ForegroundColor "Green"
} else {
    [System.Environment]::SetEnvironmentVariable("PNPPOWERSHELL_UPDATECHECK", "Off", "User")
    Write-Host "Set PNPPOWERSHELL_UPDATECHECK=Off for current user." -ForegroundColor "Green"
}
Write-Host ""
