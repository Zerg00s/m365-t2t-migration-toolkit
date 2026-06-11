# This script requires a fresh PowerShell session without Exchange module loaded
# If you encounter module conflicts, please close PowerShell and start a new session

Write-Host "Initializing Graph PowerShell environment..." -ForegroundColor Cyan

# Clean up any previous module conflicts
$modulesToRemove = @('ExchangeOnlineManagement', 'Azure.Core')
foreach ($module in $modulesToRemove) {
    if (Get-Module -Name $module -ErrorAction SilentlyContinue) {
        Write-Host "Removing conflicting module: $module" -ForegroundColor Yellow
        Remove-Module $module -Force -ErrorAction SilentlyContinue
    }
}

# Reset the module path to exclude Exchange modules temporarily
$originalModulePath = $env:PSModulePath
$cleanModulePath = ($env:PSModulePath -split ';' | Where-Object { $_ -notlike "*ExchangeOnlineManagement*" }) -join ';'
$env:PSModulePath = $cleanModulePath

try {
    # Check and install Microsoft.Graph if needed
    if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Authentication)) {
        Write-Host "Installing Microsoft Graph modules..." -ForegroundColor Yellow
        Install-Module -Name Microsoft.Graph -Force -Scope CurrentUser -AllowClobber
    }

    # Import required Graph modules
    Write-Host "Loading Microsoft Graph modules..." -ForegroundColor Yellow
    Import-Module Microsoft.Graph.Authentication -Force -ErrorAction Stop
    Import-Module Microsoft.Graph.Groups -Force -ErrorAction Stop
    Import-Module Microsoft.Graph.Users -Force -ErrorAction Stop
    Import-Module Microsoft.Graph.Sites -Force -ErrorAction Stop
    
    Write-Host "Graph modules loaded successfully!" -ForegroundColor Green
}
catch {
    Write-Host "ERROR: Failed to load Graph modules" -ForegroundColor Red
    Write-Host $_.Exception.Message -ForegroundColor Red
    Write-Host "`nTROUBLESHOOTING STEPS:" -ForegroundColor Yellow
    Write-Host "1. Close this PowerShell window completely" -ForegroundColor White
    Write-Host "2. Open a NEW PowerShell window (as Administrator if possible)" -ForegroundColor White
    Write-Host "3. Run this script again WITHOUT importing Exchange modules first" -ForegroundColor White
    Write-Host "4. If the issue persists, run: Install-Module Microsoft.Graph -Force -AllowClobber" -ForegroundColor White
    
    # Restore original module path
    $env:PSModulePath = $originalModulePath
    exit 1
}

$ErrorActionPreference = "Stop"

# =================================================================#
# VARIABLES SECTION - CONFIGURE THESE VALUES
# =================================================================#
# Make sure to replace with your own user principal name:
$AdminAccount = "svc-migration@contoso.onmicrosoft.com"

# =================================================================#

Write-Host "`nConnecting to Microsoft Graph..." -ForegroundColor Cyan

# Connect to Microsoft Graph with required scopes
try {
    # First attempt with specific account
    Connect-MgGraph -Scopes "Group.Read.All", "User.Read.All", "Sites.Read.All", "Directory.Read.All" -NoWelcome
    Write-Host "Connected to Microsoft Graph successfully!" -ForegroundColor Green
}
catch {
    Write-Host "Please authenticate when prompted..." -ForegroundColor Yellow
    Connect-MgGraph -Scopes "Group.Read.All", "User.Read.All", "Sites.Read.All", "Directory.Read.All"
}

# Verify connection
$context = Get-MgContext
if ($context) {
    Write-Host "Connected as: $($context.Account)" -ForegroundColor Green
} else {
    Write-Host "ERROR: Not connected to Microsoft Graph" -ForegroundColor Red
    exit 1
}

Write-Host "`nRetrieving all Microsoft 365 Groups..." -ForegroundColor Cyan

# Get all Microsoft 365 Groups
$Groups = Get-MgGroup -Filter "groupTypes/any(c:c eq 'Unified')" -All -Property Id,DisplayName,Mail,GroupTypes,Visibility,CreatedDateTime,RenewedDateTime,SharePointSiteUrl,ResourceProvisioningOptions

Write-Host "Total Groups Found: $($Groups.Count)" -ForegroundColor Green

# Initialize array for storing group member objects
$GroupMemberObjects = @()

Write-Host "`nProcessing groups and their members..." -ForegroundColor Cyan

For($i=0; $i -lt $Groups.Count; $i++){
    $Group = $Groups[$i]
    Write-Host "Processing Group $($i+1) / $($Groups.Count): $($Group.DisplayName)" -ForegroundColor Yellow
    
    # Get group members
    $Members = @()
    try {
        $Members = Get-MgGroupMember -GroupId $Group.Id -All -ErrorAction Stop
    }
    catch {
        Write-Host "  Warning: Could not retrieve members for $($Group.DisplayName)" -ForegroundColor Yellow
    }
    
    # Get group owners
    $Owners = @()
    try {
        $Owners = Get-MgGroupOwner -GroupId $Group.Id -All -ErrorAction Stop
    }
    catch {
        Write-Host "  Warning: Could not retrieve owners for $($Group.DisplayName)" -ForegroundColor Yellow
    }
    
    # Create a hashtable to cache user details for this group to avoid repeated lookups
    $UserDetails = @{}
    
    # Get all unique user IDs from members and owners
    $AllUserIds = @($Members.Id) + @($Owners.Id) | Select-Object -Unique
    
    # Get user details for all users in this group
    foreach($UserId in $AllUserIds) {
        if (-not $UserId) { continue }
        
        try {
            $User = Get-MgUser -UserId $UserId -Property Id,DisplayName,UserPrincipalName,Mail,JobTitle -ErrorAction Stop
            $UserDetails[$UserId] = $User
        }
        catch {
            # If user details can't be retrieved, create a minimal object
            $UserDetails[$UserId] = [PSCustomObject]@{
                Id = $UserId
                DisplayName = "Unknown"
                UserPrincipalName = ""
                Mail = ""
                JobTitle = ""
            }
        }
    }
    
    # Process members
    foreach($Member in $Members) {
        if (-not $Member.Id) { continue }
        $UserInfo = $UserDetails[$Member.Id]
        
        # Skip if user info couldn't be retrieved
        if ($UserInfo) {
            $GroupMemberObjects += [PSCustomObject]@{
                GroupGuid = $Group.Id
                GroupName = $Group.DisplayName
                GroupEmail = $Group.Mail
                UserUPN = $UserInfo.UserPrincipalName
                UserID = $UserInfo.Id
                UserDisplayName = $UserInfo.DisplayName
                UserTitle = $UserInfo.JobTitle
                AccessType = "Member"
                UserGuid = $UserInfo.Id
                ResourceOptions = if($Group.ResourceProvisioningOptions) { $Group.ResourceProvisioningOptions -join "; " } else { "" }
                SharePointSiteUrl = if($Group.AdditionalProperties.sharePointSiteUrl) { $Group.AdditionalProperties.sharePointSiteUrl } else { "" }
                GroupType = if($Group.GroupTypes) { $Group.GroupTypes -join "; " } else { "" }
                GroupAccessType = $Group.Visibility
                WhenChanged = $Group.RenewedDateTime
                WhenCreated = $Group.CreatedDateTime
            }
        }
    }
    
    # Process owners
    foreach($Owner in $Owners) {
        if (-not $Owner.Id) { continue }
        $UserInfo = $UserDetails[$Owner.Id]
        
        # Skip if user info couldn't be retrieved
        if ($UserInfo) {
            $GroupMemberObjects += [PSCustomObject]@{
                GroupGuid = $Group.Id
                GroupName = $Group.DisplayName
                GroupEmail = $Group.Mail
                UserUPN = $UserInfo.UserPrincipalName
                UserID = $UserInfo.Id
                UserDisplayName = $UserInfo.DisplayName
                UserTitle = $UserInfo.JobTitle
                AccessType = "Owner"
                UserGuid = $UserInfo.Id
                ResourceOptions = if($Group.ResourceProvisioningOptions) { $Group.ResourceProvisioningOptions -join "; " } else { "" }
                SharePointSiteUrl = if($Group.AdditionalProperties.sharePointSiteUrl) { $Group.AdditionalProperties.sharePointSiteUrl } else { "" }
                GroupType = if($Group.GroupTypes) { $Group.GroupTypes -join "; " } else { "" }
                GroupAccessType = $Group.Visibility
                WhenChanged = $Group.RenewedDateTime
                WhenCreated = $Group.CreatedDateTime
            }
        }
    }
    
    # Show progress
    Write-Progress -Activity "Processing Groups" -Status "Processing $($Group.DisplayName)" -PercentComplete (($i / $Groups.Count) * 100)
}

Write-Host "`nExporting results to Excel..." -ForegroundColor Cyan

# Check if ImportExcel module is available
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Write-Host "Installing ImportExcel module..." -ForegroundColor Yellow
    Install-Module -Name ImportExcel -Force -Scope CurrentUser
}

# Export the results to Excel
try {
    $GroupMemberObjects | Export-Excel -Path ".\M365 Group Members and Owners Contoso - Graph.xlsx" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow
    Write-Host "Results exported successfully to: M365 Group Members and Owners Contoso - Graph.xlsx" -ForegroundColor Green
}
catch {
    Write-Host "Could not export to Excel. Exporting to CSV instead..." -ForegroundColor Yellow
    $GroupMemberObjects | Export-Csv -Path ".\M365 Group Members and Owners Contoso - Graph.csv" -NoTypeInformation
    Write-Host "Results exported to: M365 Group Members and Owners Contoso - Graph.csv" -ForegroundColor Green
}

# Restore original module path
$env:PSModulePath = $originalModulePath

# Disconnect from Microsoft Graph
Write-Host "`nDisconnecting from Microsoft Graph..." -ForegroundColor Cyan
Disconnect-MgGraph

Write-Host "`nScript completed successfully!" -ForegroundColor Green
Write-Host "Total members and owners processed: $($GroupMemberObjects.Count)" -ForegroundColor Green