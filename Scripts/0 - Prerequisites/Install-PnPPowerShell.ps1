$host.ui.RawUI.WindowTitle = "Install PnP.PowerShell"

$requiredVersion = "1.12.0"

Write-Host ""
Write-Host "=== Install PnP.PowerShell $requiredVersion ===" -ForegroundColor "Cyan"
Write-Host ""

# Check if already installed
$existing = Get-Module -Name PnP.PowerShell -ListAvailable | Where-Object { $_.Version -eq $requiredVersion }

if ($existing) {
    Write-Host "PnP.PowerShell $requiredVersion is already installed." -ForegroundColor "Green"
    Write-Host "  Location: $($existing.ModuleBase)" -ForegroundColor "White"
    Write-Host ""
    return
}

# Check for other versions
$otherVersions = Get-Module -Name PnP.PowerShell -ListAvailable
if ($otherVersions) {
    Write-Host "Other version(s) found:" -ForegroundColor "Yellow"
    foreach ($v in $otherVersions) {
        Write-Host "  $($v.Version) at $($v.ModuleBase)" -ForegroundColor "White"
    }
    Write-Host ""
}

# Install
Write-Host "Installing PnP.PowerShell $requiredVersion (current user scope)..." -ForegroundColor "Yellow"
Install-Module -Name PnP.PowerShell -RequiredVersion $requiredVersion -Scope CurrentUser -Force -AllowClobber

# Verify
$installed = Get-Module -Name PnP.PowerShell -ListAvailable | Where-Object { $_.Version -eq $requiredVersion }
if ($installed) {
    Write-Host ""
    Write-Host "PnP.PowerShell $requiredVersion installed successfully." -ForegroundColor "Green"
    Write-Host "  Location: $($installed.ModuleBase)" -ForegroundColor "White"
} else {
    Write-Host ""
    Write-Host "Installation may have failed. Please check for errors above." -ForegroundColor "Red"
}

# Disable PnP update check nag
Write-Host ""
Write-Host "Setting PNPPOWERSHELL_UPDATECHECK=Off (suppresses update nag)..." -ForegroundColor "Yellow"
[System.Environment]::SetEnvironmentVariable("PNPPOWERSHELL_UPDATECHECK", "Off", "User")
Write-Host "  Done. Environment variable set for current user." -ForegroundColor "Green"
Write-Host ""
