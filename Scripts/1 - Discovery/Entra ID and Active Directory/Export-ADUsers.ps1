<#
.SYNOPSIS
    Exports AD user accounts to a CSV file.

.DESCRIPTION
    Generates a CSV file with user account information including:
    - SamAccountName (ID)
    - DisplayName
    - Title
    - Department
    - Manager
    - Enabled status

.NOTES
    No parameters required - just run it.
    Requires: ActiveDirectory PowerShell module (RSAT)
#>

# Ensure Active Directory module is available
function Ensure-ADModule {
    # Try to import first
    if (Get-Module -ListAvailable -Name ActiveDirectory) {
        Import-Module ActiveDirectory -ErrorAction Stop
        return $true
    }

    Write-Host "ActiveDirectory module not found. Attempting to install..." -ForegroundColor Yellow

    # Check if running as admin (required for installation)
    $isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)

    if (-not $isAdmin) {
        Write-Host "Installation requires Administrator privileges." -ForegroundColor Red
        Write-Host "Please run PowerShell as Administrator and try again." -ForegroundColor Yellow
        return $false
    }

    # Detect OS type and install accordingly
    $os = Get-CimInstance -ClassName Win32_OperatingSystem
    $isServer = $os.ProductType -ne 1  # 1 = Workstation, 2 = DC, 3 = Server

    try {
        if ($isServer) {
            # Windows Server - use Install-WindowsFeature
            Write-Host "Detected Windows Server. Installing RSAT-AD-PowerShell..." -ForegroundColor Cyan
            $result = Install-WindowsFeature -Name RSAT-AD-PowerShell -ErrorAction Stop
            if ($result.Success) {
                Write-Host "Installation successful." -ForegroundColor Green
            }
        } else {
            # Windows 10/11 - use Add-WindowsCapability
            Write-Host "Detected Windows Client. Installing RSAT AD tools..." -ForegroundColor Cyan
            Add-WindowsCapability -Online -Name "Rsat.ActiveDirectory.DS-LDS.Tools~~~~0.0.1.0" -ErrorAction Stop
            Write-Host "Installation successful." -ForegroundColor Green
        }

        # Try importing again after install
        Import-Module ActiveDirectory -ErrorAction Stop
        return $true

    } catch {
        Write-Host "Failed to install: $_" -ForegroundColor Red
        Write-Host "`nManual installation options:" -ForegroundColor Yellow
        if ($isServer) {
            Write-Host "  Install-WindowsFeature RSAT-AD-PowerShell" -ForegroundColor Gray
        } else {
            Write-Host "  Settings > Apps > Optional Features > Add 'RSAT: Active Directory...'" -ForegroundColor Gray
            Write-Host "  Or: Add-WindowsCapability -Online -Name Rsat.ActiveDirectory.DS-LDS.Tools~~~~0.0.1.0" -ForegroundColor Gray
        }
        return $false
    }
}

if (-not (Ensure-ADModule)) {
    exit 1
}
Write-Host "Active Directory module loaded." -ForegroundColor Green

# Output directory = script location
$outputPath = Split-Path -Parent $MyInvocation.MyCommand.Definition
if ([string]::IsNullOrEmpty($outputPath)) { $outputPath = Get-Location }

$usersFile = Join-Path $outputPath "ADUsers.csv"

Write-Host "`nAD Users Export" -ForegroundColor Cyan
Write-Host "Output: $outputPath`n" -ForegroundColor Gray

# =============================================================================
# STEP 1: Get all user accounts
# =============================================================================
Write-Host "Loading user accounts..." -ForegroundColor Yellow
$users = @(Get-ADUser -Filter * -Properties DisplayName, Title, Department, Manager, Enabled, Mail, Created, Modified, LastLogonDate, EmployeeID, Description)
$totalUsers = $users.Count
Write-Host "Found $totalUsers user accounts.`n" -ForegroundColor Green

# =============================================================================
# STEP 2: Process each user and build output
# =============================================================================
Write-Host "Processing users..." -ForegroundColor Yellow

$userRows = [System.Collections.ArrayList]::new()

$processed = 0
$startTime = Get-Date

foreach ($user in $users) {
    $processed++
    $pct = [int](($processed / $totalUsers) * 100)

    # Progress display
    if ($processed % 100 -eq 0 -or $processed -eq $totalUsers) {
        $elapsed = (Get-Date) - $startTime
        $rate = if ($elapsed.TotalSeconds -gt 0) { [Math]::Round($processed / $elapsed.TotalSeconds, 1) } else { 0 }
        Write-Progress -Activity "Processing Users" -Status "$processed / $totalUsers ($pct%)" -PercentComplete $pct
        Write-Host "  $processed / $totalUsers [$rate users/sec]" -ForegroundColor Gray
    }

    # Resolve manager name
    $managerName = $null
    if ($user.Manager) {
        try {
            $mgr = Get-ADUser -Identity $user.Manager -Properties DisplayName -ErrorAction SilentlyContinue
            $managerName = $mgr.DisplayName
            if ([string]::IsNullOrEmpty($managerName)) {
                $managerName = $mgr.Name
            }
        } catch {
            $managerName = $user.Manager  # Fall back to DN if lookup fails
        }
    }

    [void]$userRows.Add([PSCustomObject]@{
        SamAccountName    = $user.SamAccountName
        DisplayName       = $user.DisplayName
        Title             = $user.Title
        Department        = $user.Department
        Manager           = $managerName
        ManagerDN         = $user.Manager
        Enabled           = $user.Enabled
        Email             = $user.Mail
        EmployeeID        = $user.EmployeeID
        Description       = $user.Description
        Created           = $user.Created
        Modified          = $user.Modified
        LastLogonDate     = $user.LastLogonDate
        DistinguishedName = $user.DistinguishedName
    })
}

Write-Progress -Activity "Processing Users" -Completed

# =============================================================================
# STEP 3: Export to CSV
# =============================================================================
Write-Host "`nExporting CSV file..." -ForegroundColor Yellow

$userRows | Export-Csv -Path $usersFile -NoTypeInformation -Encoding UTF8
Write-Host "  Users: $usersFile ($($userRows.Count) rows)" -ForegroundColor Green

# =============================================================================
# Summary
# =============================================================================
$totalTime = (Get-Date) - $startTime

$enabledCount = ($userRows | Where-Object { $_.Enabled -eq $true } | Measure-Object).Count
$disabledCount = ($userRows | Where-Object { $_.Enabled -eq $false } | Measure-Object).Count

Write-Host "`n--- Complete ---" -ForegroundColor Cyan
Write-Host "Total users exported: $($userRows.Count)" -ForegroundColor White
Write-Host "  Enabled:            $enabledCount" -ForegroundColor Green
Write-Host "  Disabled:           $disabledCount" -ForegroundColor DarkYellow
Write-Host "Time elapsed:         $($totalTime.ToString('mm\:ss'))" -ForegroundColor White
Write-Host ""
