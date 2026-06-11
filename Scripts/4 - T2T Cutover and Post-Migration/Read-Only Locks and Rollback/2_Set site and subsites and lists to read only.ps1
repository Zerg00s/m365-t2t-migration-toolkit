$ErrorActionPreference = "Stop"

# Read Sharegate's Permission Matrix report for the site

#=============================================================#
# TODO: BEFORE RUNNING THE SCRIPT, GENERATE
# a fresh ShareGate Permissions matrix report
#=============================================================#

$rows = Import-Excel "Permissions matrix report.xlsx"

#=============================================================#
# TODO: Make sure to skip the lists and libraries
# Selected by Elizabeth to be left alone
# ⚠️⚠️⚠️⚠️⚠️⚠️⚠️⚠️⚠️⚠️⚠️⚠️⚠️
# BEFORE RUNNING THE SCRIPT BELOW< BREAK INHERITANCE 
# FIRST
# ⚠️⚠️⚠️⚠️⚠️⚠️⚠️⚠️⚠️⚠️⚠️⚠️⚠️
#=============================================================#

# Save-Module -Name SharePointPnPPowerShell2016 -Path "C:\trash\"

# Import PnP PowerShell module
Import-Module (Get-ChildItem -Path "C:\trash\SharePointPnPPowerShell2016\3.29.2101.0\SharePointPnPPowerShell2016.psd1").FullName -DisableNameChecking

$Credentials = Get-Credential

Connect-PnPOnline -url http://sharepoint-server/ -CurrentCredentials

# Visual logging setup
Write-Host "`n===== SHAREPOINT 2016 READ-ONLY PERMISSIONS SCRIPT =====" -ForegroundColor Cyan
Write-Host "Processing permissions from: Permissions matrix report.xlsx" -ForegroundColor Yellow

# Filter out rows that have actual permissions (not inherited, errors, or children entries)
$permissionRows = $rows | Where-Object { 
    $_.Inheritance -ne "Inherited" -and 
    $_.Type -ne "Children" -and
    -not ($_.Inheritance -like "Error*") -and
    $_.'User/group' -ne $null -and
    $_.'User/group' -ne ""
}

Write-Host "Total permission entries to process: $($permissionRows.Count)" -ForegroundColor Yellow
Write-Host "========================================================`n" -ForegroundColor Cyan

# Group permissions by URL for efficient processing
$groupedPermissions = $permissionRows | Group-Object -Property 'URL'
Write-Host "Unique objects to process: $($groupedPermissions.Count)" -ForegroundColor Green

$currentSiteUrl = ""

# Process each unique object
for ($i = 0; $i -lt $groupedPermissions.Count; $i++) {
    $objectGroup = $groupedPermissions[$i]
    $objectUrl = $objectGroup.Name.TrimEnd('/')
    $permissions = $objectGroup.Group
    
    Write-Host "`n[$($i+1)/$($groupedPermissions.Count)] Processing: $objectUrl" -ForegroundColor Cyan
    Write-Host "  Object Type: $($permissions[0].Type)" -ForegroundColor Gray
    Write-Host "  Object Name: $($permissions[0].Name)" -ForegroundColor Gray
    Write-Host "  Permissions to modify: $($permissions.Count)" -ForegroundColor Gray
    
    # Determine the site URL based on object type
    $objectType = $permissions[0].Type
    
    Write-Host "  Determining site URL for object type: $objectType" -ForegroundColor DarkGray
    
    switch ($objectType) {
        "Site collection" {
            # Site collection IS the URL
            $siteUrl = $objectUrl
        }
        "Site" {
            # For subsites, we'll connect to the subsite itself when processing permissions
            # Don't connect here, just set siteUrl for tracking
            $siteUrl = $objectUrl
            Write-Host "  Site object - will connect directly when processing" -ForegroundColor DarkGray
        }
        { $_ -in @("Document library", "List") } {
            # For lists/libraries, connect to the site containing them
            $urlParts = $objectUrl.TrimEnd('/').Split('/')
            
            # Lists are under /Lists/ListName, so we need to remove 2 segments
            # Libraries are directly under the site, so remove 1 segment
            if ($objectType -eq "List" -and $urlParts[-2] -eq "Lists") {
                # It's a list under /Lists/ - remove last 2 segments
                $siteUrl = ($urlParts[0..($urlParts.Count-3)] -join '/')
                Write-Host "  List detected under /Lists/ - removing 2 segments" -ForegroundColor DarkGray
            } else {
                # It's a library - remove last segment only
                $siteUrl = ($urlParts[0..($urlParts.Count-2)] -join '/')
            }
        }
        { $_ -in @("Folder", "Document") } {
            # For folders/documents:
            # URL = http://sharepoint-server/hr/benefits/Shared Documents/ (this includes the library)
            # Item path = Procedures/Subfolder Account/ (path within the library)
            # So we need to remove the library name from the URL to get the site
            
            # The URL format is: http://server/site/subsite/LibraryName/
            # We need everything before LibraryName
            
            # Split and remove the last non-empty segment (which is the library name)
            $urlParts = $objectUrl.TrimEnd('/').Split('/')
            $siteUrl = ($urlParts[0..($urlParts.Count-2)] -join '/')
            
            Write-Host "  Folder/Document - Library URL: $objectUrl" -ForegroundColor DarkGray
            Write-Host "  Item path within library: $($permissions[0].'Item path')" -ForegroundColor DarkGray
            Write-Host "  Extracted site: $siteUrl" -ForegroundColor DarkGray
        }
        default {
            $siteUrl = $objectUrl
        }
    }
    
    # Connect to site only if different from current
    if ($siteUrl -ne $currentSiteUrl) {
        Write-Host "  Target site URL: $siteUrl" -ForegroundColor Cyan
        Write-Host "  Connecting to site..." -ForegroundColor DarkGray
        
        try {
            Connect-PnPOnline -Url $siteUrl -Credentials $Credentials
            $currentSiteUrl = $siteUrl
            $connectedWeb = Get-PnPWeb -Includes ServerRelativeUrl, Title
            Write-Host "  Connected to: '$($connectedWeb.Title)' at $($connectedWeb.ServerRelativeUrl)" -ForegroundColor Green
        } catch {
            Write-Host "  Failed to connect: $_" -ForegroundColor Red
            continue
        }
    } else {
        Write-Host "  Already connected to: $currentSiteUrl" -ForegroundColor DarkGray
    }
    
    # Process each permission for this object
    for ($j = 0; $j -lt $permissions.Count; $j++) {
        $perm = $permissions[$j]
        $progress = "    [$($j+1)/$($permissions.Count)]"
        
        Write-Host "`n$progress User/Group: $($perm.'User/group') [$($perm.'Principal type')]" -ForegroundColor Yellow -NoNewline
        
        # Determine current permission level - check all permission columns
        $currentPerms = @()
        if ($perm.'Full Control' -eq 'X') { $currentPerms += "Full Control" }
        if ($perm.'Design' -eq 'X') { $currentPerms += "Design" }
        if ($perm.'Contribute' -eq 'X') { $currentPerms += "Contribute" }
        if ($perm.'Edit' -eq 'X') { $currentPerms += "Edit" }
        if ($perm.'Read' -eq 'X') { $currentPerms += "Read" }
        
        # If they have multiple permissions, we need to remove all except Read
        $currentPermission = if ($currentPerms.Count -gt 0) { $currentPerms -join ", " } else { "None" }
        $hasOnlyRead = ($currentPerms.Count -eq 1 -and $currentPerms[0] -eq "Read")
        
        Write-Host " | Current: $currentPermission" -ForegroundColor DarkYellow -NoNewline
        
        # Skip if already has ONLY Read permission
        if ($hasOnlyRead) {
            Write-Host " | Action: SKIP (Already Read only)" -ForegroundColor Green
            continue
        }
        
        # Get the object based on type
        $objectType = $perm.Type
        
        # Use Account name for users and security groups, User/group for SharePoint groups
        $principalType = $perm.'Principal type'
        $principal = if ($principalType -in @('User', 'Security group') -and $perm.'Account name') {
            $perm.'Account name'
        } else {
            $perm.'User/group'
        }
        
        try {
            switch ($objectType) {
                "Site collection" {
                    # For site collection, we need to be at root
                    if ($objectUrl -ne $currentSiteUrl) {
                        Connect-PnPOnline -Url $objectUrl -Credentials $Credentials
                        $currentSiteUrl = $objectUrl
                    }
                    
                    if ($principalType -in @('User', 'Security group')) {
                        Set-PnPWebPermission -User $principal -RemoveRole $currentPermission -AddRole "Read"
                    } else {
                        Set-PnPGroupPermissions -Identity $principal -RemoveRole $currentPermission -AddRole "Read"
                    }
                    Write-Host " | Action: UPDATED to Read" -ForegroundColor Green
                }
                
                "Site" {
                    # For subsites, we need to connect to the subsite itself
                    if ($objectUrl -ne $currentSiteUrl) {
                        Write-Host " | Connecting to subsite: $objectUrl" -ForegroundColor DarkCyan
                        Connect-PnPOnline -Url $objectUrl -Credentials $Credentials
                        $currentSiteUrl = $objectUrl
                    }
                    
                    # Now modify permissions on the subsite
                    if ($principalType -in @('User', 'Security group')) {
                        Set-PnPWebPermission -User $principal -RemoveRole $currentPermission -AddRole "Read"
                    } else {
                        Set-PnPGroupPermissions -Identity $principal -RemoveRole $currentPermission -AddRole "Read"
                    }
                    Write-Host " | Action: UPDATED to Read" -ForegroundColor Green
                }
                
                { $_ -in @("Document library", "List") } {
                    # For lists and libraries
                    $list = Get-PnPList -Identity $perm.Name
                    
                    # Set permissions based on principal type
                    if ($principalType -eq 'SharePoint group') {
                        # For SharePoint groups, try with the group name directly
                        Set-PnPListPermission -Identity $list -Group $principal -RemoveRole $currentPermission -AddRole "Read"
                    } else {
                        # For users and security groups
                        Set-PnPListPermission -Identity $list -User $principal -RemoveRole $currentPermission -AddRole "Read"
                    }
                    Write-Host " | Action: UPDATED to Read" -ForegroundColor Green
                }
                
                "Folder" {
                    # For folders - use CSOM approach
                    $itemPath = $perm.'Item path'.TrimEnd('/')
                    
                    # Get library name from URL (last segment before the folder)
                    $urlParts = $objectUrl.TrimEnd('/').Split('/')
                    $libraryName = $urlParts[-1]
                    
                    Write-Host "`n    DEBUG - Folder Processing (CSOM):" -ForegroundColor Magenta
                    Write-Host "      Object URL: $objectUrl" -ForegroundColor DarkMagenta
                    Write-Host "      Library Name: $libraryName" -ForegroundColor DarkMagenta
                    Write-Host "      Item Path: $itemPath" -ForegroundColor DarkMagenta
                    
                    try {
                        # Get context and list
                        $ctx = Get-PnPContext
                        $list = Get-PnPList -Identity $libraryName
                        $folder = Get-PnPFolder -Url "$libraryName/$itemPath" -ErrorAction Stop
                        $listItem = Get-PnPProperty -ClientObject $folder -Property ListItemAllFields
                        
                        Write-Host "      List Item ID: $($listItem.Id)" -ForegroundColor DarkGreen
                        
                        # Get the Read role definition
                        $readRole = Get-PnPRoleDefinition -Identity "Read"
                        
                        # Load role assignments for this item
                        $ctx.Load($listItem.RoleAssignments)
                        $ctx.ExecuteQuery()
                        
                        # Find the role assignment for our principal
                        $found = $false
                        for($k = 0; $k -lt $listItem.RoleAssignments.Count; $k++){
                            $roleAssignment = $listItem.RoleAssignments[$k]
                            $ctx.Load($roleAssignment.Member)
                            $ctx.Load($roleAssignment.RoleDefinitionBindings)
                            $ctx.ExecuteQuery()
                            
                            # Check if this is our principal
                            if ($roleAssignment.Member.LoginName -eq $principal -or $roleAssignment.Member.Title -eq $principal) {
                                $found = $true
                                Write-Host "      Found role assignment for $principal" -ForegroundColor Green
                                Write-Host "      Current roles: $($roleAssignment.RoleDefinitionBindings.Name -join ', ')" -ForegroundColor Yellow
                                
                                # Remove all current roles
                                $roleBindings = @($roleAssignment.RoleDefinitionBindings)
                                foreach($roleBinding in $roleBindings){
                                    Write-Host "      Removing role: $($roleBinding.Name)" -ForegroundColor Yellow
                                    $roleAssignment.RoleDefinitionBindings.Remove($roleBinding)
                                }
                                
                                # Add Read permission
                                Write-Host "      Adding Read role..." -ForegroundColor Green
                                $roleAssignment.RoleDefinitionBindings.Add($readRole)
                                
                                # Update the role assignment
                                $roleAssignment.Update()
                                $ctx.ExecuteQuery()
                                
                                Write-Host " | Action: UPDATED to Read" -ForegroundColor Green
                                break
                            }
                        }
                        
                        if (-not $found) {
                            Write-Host " | Action: FAILED - Principal not found in role assignments" -ForegroundColor Red
                        }
                        
                    } catch {
                        Write-Host " | Action: FAILED - $($_.Exception.Message)" -ForegroundColor Red
                    }
                }
                
                "Document" {
                    # For documents - use CSOM approach
                    $itemPath = $perm.'Item path'
                    
                    # Get library name from URL (last segment)
                    $urlParts = $objectUrl.TrimEnd('/').Split('/')
                    $libraryName = $urlParts[-1]
                    
                    Write-Host "`n    DEBUG - Document Processing (CSOM):" -ForegroundColor Magenta
                    Write-Host "      Object URL: $objectUrl" -ForegroundColor DarkMagenta
                    Write-Host "      Library Name: $libraryName" -ForegroundColor DarkMagenta
                    Write-Host "      Item Path: $itemPath" -ForegroundColor DarkMagenta
                    
                    try {
                        # Get context and list
                        $ctx = Get-PnPContext
                        $list = Get-PnPList -Identity $libraryName
                        $file = Get-PnPFile -Url "$libraryName/$itemPath" -AsListItem -ErrorAction Stop
                        
                        Write-Host "      File Item ID: $($file.Id)" -ForegroundColor DarkGreen
                        
                        # Get the Read role definition
                        $readRole = Get-PnPRoleDefinition -Identity "Read"
                        
                        # Load role assignments for this item
                        $ctx.Load($file.RoleAssignments)
                        $ctx.ExecuteQuery()
                        
                        # Find the role assignment for our principal
                        $found = $false
                        for($k = 0; $k -lt $file.RoleAssignments.Count; $k++){
                            $roleAssignment = $file.RoleAssignments[$k]
                            $ctx.Load($roleAssignment.Member)
                            $ctx.Load($roleAssignment.RoleDefinitionBindings)
                            $ctx.ExecuteQuery()
                            
                            # Check if this is our principal
                            if ($roleAssignment.Member.LoginName -eq $principal -or $roleAssignment.Member.Title -eq $principal) {
                                $found = $true
                                Write-Host "      Found role assignment for $principal" -ForegroundColor Green
                                Write-Host "      Current roles: $($roleAssignment.RoleDefinitionBindings.Name -join ', ')" -ForegroundColor Yellow
                                
                                # Remove all current roles
                                $roleBindings = @($roleAssignment.RoleDefinitionBindings)
                                foreach($roleBinding in $roleBindings){
                                    Write-Host "      Removing role: $($roleBinding.Name)" -ForegroundColor Yellow
                                    $roleAssignment.RoleDefinitionBindings.Remove($roleBinding)
                                }
                                
                                # Add Read permission
                                Write-Host "      Adding Read role..." -ForegroundColor Green
                                $roleAssignment.RoleDefinitionBindings.Add($readRole)
                                
                                # Update the role assignment
                                $roleAssignment.Update()
                                $ctx.ExecuteQuery()
                                
                                Write-Host " | Action: UPDATED to Read" -ForegroundColor Green
                                break
                            }
                        }
                        
                        if (-not $found) {
                            Write-Host " | Action: FAILED - Principal not found in role assignments" -ForegroundColor Red
                        }
                        
                    } catch {
                        Write-Host " | Action: FAILED - $($_.Exception.Message)" -ForegroundColor Red
                    }
                }
                
                default {
                    Write-Host " | Action: SKIPPED (Unknown type: $objectType)" -ForegroundColor Yellow
                }
            }
        }
        catch {
            Write-Host " | Action: FAILED - $_" -ForegroundColor Red
        }
    }
    
    Write-Host "  Completed processing $($permissions[0].Name)" -ForegroundColor DarkGreen
    Write-Host "  Processed $($permissions.Count) permissions for this object" -ForegroundColor DarkGreen
}

Write-Host "`n========================================================" -ForegroundColor Cyan
Write-Host "COMPLETED: All permissions have been processed!" -ForegroundColor Green
Write-Host "========================================================`n" -ForegroundColor Cyan

# Summary statistics based on current permissions
$onlyRead = $permissionRows | Where-Object { 
    $_.Read -eq 'X' -and 
    $_.'Full Control' -ne 'X' -and 
    $_.'Design' -ne 'X' -and 
    $_.'Contribute' -ne 'X' -and 
    $_.'Edit' -ne 'X' 
} | Measure-Object

$hasOtherPermissions = $permissionRows | Where-Object { 
    $_.'Full Control' -eq 'X' -or 
    $_.'Design' -eq 'X' -or 
    $_.'Contribute' -eq 'X' -or 
    $_.'Edit' -eq 'X' 
} | Measure-Object

Write-Host "SUMMARY:" -ForegroundColor Yellow
Write-Host "  Total permission entries analyzed: $($permissionRows.Count)" -ForegroundColor White
Write-Host "  Entries with ONLY Read permission: $($onlyRead.Count)" -ForegroundColor Green
Write-Host "  Entries with other permissions: $($hasOtherPermissions.Count)" -ForegroundColor Yellow

# If all are already Read-only
if ($onlyRead.Count -eq $permissionRows.Count) {
    Write-Host "`nALL PERMISSIONS ARE ALREADY SET TO READ-ONLY!" -ForegroundColor Green
    Write-Host "No modifications needed." -ForegroundColor Green
}

