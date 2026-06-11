# =================================================#
# This script adds a prefix to the primary mailbox address of 
# Microsoft 365 Groups.
# It reads group names from the GroupNames.txt file, checks if 
# their primary email already has the prefix,
# and updates the primary email address if it does not. The script 
# connects to Exchange Online using the ExchangeOnlineManagement module.
# Ensure the ExchangeOnlineManagement module is installed
# and the user has the necessary permissions to modify group email addresses.
# Ensure the ExchangeOnlineManagement module is installed.
# By Denis Molodtsov
# =================================================#

# Requires PowerShell Version 5.1

# ============================================================
# Variables
# ============================================================
$Prefix = "HI-"
$AdminAccountUPN = "admin@contoso.com"
$GroupNamesFilePath = "GroupNames.txt"
# ============================================================


if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
    Install-Module -Name ExchangeOnlineManagement -RequiredVersion 3.5.1 -Force -scope CurrentUser -AllowClobber
}

# Read all rows from GroupNames.txt
$GroupNames = Get-Content -Path $GroupNamesFilePath 
# Skip empty lines
$GroupNames = @($GroupNames | Where-Object { $_ -and $_.Trim() })

Write-Host "Found $($GroupNames.Count) groups to process."

Connect-ExchangeOnline -UserPrincipalName $AdminAccountUPN

for($i = 0; $i -lt $GroupNames.Count; $i++) {
    $GroupName = $GroupNames[$i]
    Write-Host "$($i+1) / $($GroupNames.Count) Processing group: $GroupName"

    # Get the group by its display name
    $Group = Get-UnifiedGroup -Identity $GroupName -ErrorAction SilentlyContinue

    if($Group.Count -gt 1) {
        Write-Host "Multiple groups found with the name '$GroupName'. Please specify rename these groups manually." -ForegroundColor Red
        continue
    }

    if ($null -ne $Group) {
        $CurrentPrimaryEmail = $Group.PrimarySmtpAddress
        $EmailParts = $CurrentPrimaryEmail -split "@"
        $LocalPart = $EmailParts[0]
        $Domain = $EmailParts[1]
        
        # Skip Groups that already have the prefix in their email
        if ($LocalPart -like "$Prefix*") {
            Write-Host "Group '$GroupName' primary email '$CurrentPrimaryEmail' already starts with the prefix '$Prefix'. Skipping."
            continue
        }

        # Create new primary email address with prefix
        $NewPrimaryEmail = "$Prefix$LocalPart@$Domain"
        
        try {
            # Update the primary email address
            Set-UnifiedGroup -Identity $Group.Identity -PrimarySmtpAddress $NewPrimaryEmail
            Write-Host "Updated group '$GroupName' primary email from '$CurrentPrimaryEmail' to '$NewPrimaryEmail'" -ForegroundColor Green
        }
        catch {
            Write-Host "Failed to update group '$GroupName' primary email: $($_.Exception.Message)" -ForegroundColor Red
        }
    } else {
        Write-Host "Group '$GroupName' not found." -ForegroundColor Yellow
    }
}

Write-Host "Script completed." -ForegroundColor Cyan