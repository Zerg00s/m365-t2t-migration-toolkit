# ========================================================= #
# Simplified Script to find Ad Hoc Users
# Uses External user report.xlsx from ShareGate and Entra ID Users CSV
# ========================================================= #

param(
    [string]$EntraIDUsersPath = ".\Reports\Entra ID Users.csv",
    [string]$SharePointExternalUsersPath = ".\Reports\External user report.xlsx",
    [string]$OutputPath = ".\Reports\Ad Hoc Users Report.xlsx"
)

# Check for ImportExcel module
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Write-Host "Installing ImportExcel module..." -ForegroundColor Yellow
    Install-Module -Name ImportExcel -Force -Scope CurrentUser
}

Write-Host "`n========== AD HOC USER DETECTION SCRIPT ==========" -ForegroundColor Cyan
Write-Host "Start Time: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')" -ForegroundColor Gray

# ============================================================== #
# STEP 1: LOAD ENTRA ID EXTERNAL USERS
# ============================================================== #
Write-Host "`n[1/4] Loading Entra ID external users..." -ForegroundColor Green

$EntraIDUsers = Import-Csv -Path $EntraIDUsersPath
$EntraIDExternalUsers = $EntraIDUsers | Where-Object { $_.'User principal name' -like '*#EXT#*' }

# Convert Entra ID format to match SharePoint email format
# Example: ellen.allen_us.gt.com#EXT#@contoso.onmicrosoft.com -> ellen.allen@us.gt.com
$EntraIDEmails = @{}
foreach ($user in $EntraIDExternalUsers) {
    $upn = $user.'User principal name'

    # Extract the part before #EXT#
    if ($upn -match '^(.+?)#EXT#@') {
        $emailPart = $matches[1]

        # Find the last underscore and replace it with @
        $lastUnderscore = $emailPart.LastIndexOf('_')
        if ($lastUnderscore -gt 0) {
            $emailUser = $emailPart.Substring(0, $lastUnderscore)
            $emailDomain = $emailPart.Substring($lastUnderscore + 1)
            $originalEmail = "$emailUser@$emailDomain"

            # Store both formats for matching
            $EntraIDEmails[$originalEmail.ToLower()] = $user
        }
    }
}

Write-Host "  - Total Entra ID users: $($EntraIDUsers.Count)" -ForegroundColor White
Write-Host "  - External Entra ID users: $($EntraIDExternalUsers.Count)" -ForegroundColor White
Write-Host "  - Parsed email addresses: $($EntraIDEmails.Count)" -ForegroundColor White

# ============================================================== #
# STEP 2: LOAD SHAREPOINT EXTERNAL USERS
# ============================================================== #
Write-Host "`n[2/4] Loading SharePoint external users..." -ForegroundColor Green

# Load from Excel - External user report has clean email addresses
$SharePointExternalUsers = Import-Excel -Path $SharePointExternalUsersPath -WorksheetName 'Results'

# Filter to only external users (should already be filtered, but just in case)
$SharePointExternalUsers = $SharePointExternalUsers | Where-Object { $_.'Is external' -eq 'Yes' }

Write-Host "  - SharePoint external users: $($SharePointExternalUsers.Count)" -ForegroundColor White

# Get unique emails
$UniqueSharePointEmails = $SharePointExternalUsers |
    Select-Object -ExpandProperty Email -Unique |
    Where-Object { $_ -ne $null -and $_ -ne '' }

Write-Host "  - Unique email addresses: $($UniqueSharePointEmails.Count)" -ForegroundColor White

# ============================================================== #
# STEP 3: FIND AD HOC USERS
# ============================================================== #
Write-Host "`n[3/4] Identifying Ad Hoc users..." -ForegroundColor Green

$AdHocUsers = @()
$MatchedUsers = @()

foreach ($spUser in $SharePointExternalUsers) {
    $email = $spUser.Email

    # Skip if email is null, empty, or not a string
    if ($null -eq $email -or $email -isnot [string] -or [string]::IsNullOrWhiteSpace($email)) {
        continue
    }

    $emailLower = $email.ToLower()

    # Check if this email exists in Entra ID
    if ($EntraIDEmails.ContainsKey($emailLower)) {
        # User exists in both systems - matched
        $entraUser = $EntraIDEmails[$emailLower]
        $MatchedUsers += [PSCustomObject]@{
            'Name' = $spUser.Name
            'Email' = $email
            'Site' = $spUser.'Site address'
            'Entra ID UPN' = $entraUser.'User principal name'
            'Status' = 'Registered in Entra ID'
            'Domain' = ($email -split '@')[1]
        }
    } else {
        # User only in SharePoint - Ad Hoc
        $AdHocUsers += [PSCustomObject]@{
            'Name' = $spUser.Name
            'Email' = $email
            'Site' = $spUser.'Site address'
            'Status' = 'AD HOC - Not in Entra ID'
            'Domain' = ($email -split '@')[1]
        }
    }
}

Write-Host "  - Ad Hoc users found: $($AdHocUsers.Count)" -ForegroundColor $(if ($AdHocUsers.Count -gt 0) { 'Red' } else { 'Green' })
Write-Host "  - Matched users: $($MatchedUsers.Count)" -ForegroundColor Green

# ============================================================== #
# STEP 4: CREATE SUMMARY AND EXPORT
# ============================================================== #
Write-Host "`n[4/4] Creating Excel report..." -ForegroundColor Green

# Remove existing file if it exists
if (Test-Path $OutputPath) {
    Remove-Item $OutputPath -Force
}

# Create summary
$Summary = [PSCustomObject]@{
    'Report Date' = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    'Total Entra ID Users' = $EntraIDUsers.Count
    'External Entra ID Users' = $EntraIDExternalUsers.Count
    'SharePoint External Users' = $SharePointExternalUsers.Count
    'Unique SharePoint Emails' = $UniqueSharePointEmails.Count
    'Ad Hoc Users Found' = $AdHocUsers.Count
    'Matched Users' = $MatchedUsers.Count
    'Ad Hoc Percentage' = if ($SharePointExternalUsers.Count -gt 0) {
        [math]::Round(($AdHocUsers.Count / $SharePointExternalUsers.Count) * 100, 2).ToString() + '%'
    } else { '0%' }
}

# Domain analysis for Ad Hoc users
$AdHocDomainStats = $AdHocUsers |
    Group-Object -Property Domain |
    Sort-Object Count -Descending |
    Select-Object @{N='Domain';E={$_.Name}},
                  @{N='User Count';E={$_.Count}}

# Export to Excel with multiple sheets
$Summary | Export-Excel -Path $OutputPath -WorksheetName '1. Summary' -AutoSize -TableStyle Medium2

if ($AdHocUsers.Count -gt 0) {
    $AdHocUsers | Export-Excel -Path $OutputPath -WorksheetName '2. Ad Hoc Users' -AutoSize -AutoFilter -TableStyle Medium4
    $AdHocDomainStats | Export-Excel -Path $OutputPath -WorksheetName '3. Ad Hoc Domains' -AutoSize -TableStyle Medium7
} else {
    [PSCustomObject]@{
        Message = "No Ad Hoc users found!"
        Status = "All SharePoint external users are registered in Entra ID"
    } | Export-Excel -Path $OutputPath -WorksheetName '2. Ad Hoc Users' -AutoSize -TableStyle Medium4
}

$MatchedUsers | Export-Excel -Path $OutputPath -WorksheetName '4. Matched Users' -AutoSize -AutoFilter -TableStyle Medium6

# Site analysis for Ad Hoc users
if ($AdHocUsers.Count -gt 0) {
    $AdHocSiteStats = $AdHocUsers |
        Group-Object -Property Site |
        Sort-Object Count -Descending |
        Select-Object @{N='Site';E={$_.Name}},
                      @{N='Ad Hoc User Count';E={$_.Count}} |
        Select-Object -First 20

    $AdHocSiteStats | Export-Excel -Path $OutputPath -WorksheetName '5. Sites with Ad Hoc Users' -AutoSize -AutoFilter -TableStyle Medium8
}

# ============================================================== #
# FINAL OUTPUT
# ============================================================== #
Write-Host "`n==================== RESULTS ====================" -ForegroundColor Cyan

if ($AdHocUsers.Count -eq 0) {
    Write-Host "SUCCESS: No Ad Hoc users found!" -ForegroundColor Green
    Write-Host "All external SharePoint users are properly registered in Entra ID." -ForegroundColor Green
} else {
    Write-Host "WARNING: $($AdHocUsers.Count) Ad Hoc users detected!" -ForegroundColor Red
    Write-Host "These users have SharePoint access but are not registered in Entra ID." -ForegroundColor Yellow

    Write-Host "`nTop domains with Ad Hoc users:" -ForegroundColor Yellow
    $AdHocDomainStats | Select-Object -First 5 | ForEach-Object {
        Write-Host "  - $($_.Domain): $($_.'User Count') users" -ForegroundColor White
    }
}

Write-Host "`nReport saved to: $OutputPath" -ForegroundColor Green
Write-Host "==================================================" -ForegroundColor Cyan