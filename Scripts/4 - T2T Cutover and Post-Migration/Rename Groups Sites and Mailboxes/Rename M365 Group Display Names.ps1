# =================================================#
# This script renames Microsoft 365 Groups by adding a prefix to 
# their display names.
# It reads group names from the GroupNames.txt file, checks if 
# they already have the prefix,
# and renames them if they do not. The script connects to Exchange Online 
# using the ExchangeOnlineManagement module.
# Ensure the ExchangeOnlineManagement module is installed
# and the user has the necessary permissions to rename groups.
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
$GroupNames = @(Get-Content -Path $GroupNamesFilePath)
# Skip empty lines
$GroupNames = @($GroupNames | Where-Object { $_ -and $_.Trim() })

Write-Host "Found $($GroupNames.Count) groups to process."

Connect-ExchangeOnline -UserPrincipalName $AdminAccountUPN

for($i = 0; $i -lt $GroupNames.Count; $i++) {
    $GroupName = $GroupNames[$i]
    Write-Host "$($i+1) / $($GroupNames.Count) Processing group: $GroupName"

    # Skip Groups that already start with the prefix
    if ($GroupName -like "$Prefix*") {
        Write-Host "Group '$GroupName' already starts with the prefix '$Prefix'. Skipping."
        continue
    }

    # Get the group by its display name
    $Group = Get-UnifiedGroup -Identity $GroupName -ErrorAction SilentlyContinue

    if($Group.Count -gt 1) {
        Write-Host "Multiple groups found with the name '$GroupName'. Please specify rename these groups manually." -ForegroundColor Red
        continue
    }

    if ($null -ne $Group) {
        # Rename the group
        $NewDisplayName = "$Prefix$($Group.DisplayName)"
        Set-UnifiedGroup -Identity $Group.Identity -DisplayName $NewDisplayName
        Write-Host "Renamed group '$GroupName' to '$NewDisplayName'" -ForegroundColor Green
    } else {
        Write-Host "Group '$GroupName' not found." -ForegroundColor Yellow
    }
}
