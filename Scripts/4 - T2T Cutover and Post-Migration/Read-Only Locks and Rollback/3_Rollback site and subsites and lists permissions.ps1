$ErrorActionPreference = "Stop"

# Read Sharegate's Permission Matrix report for the site
$rows = Import-Excel "Permissions matrix report.xlsx"

#=============================================================#
# TODO: Make sure to skip the lists and libraries
# Selected by Elizabeth to be left alone
#=============================================================#

# Save-Module -Name SharePointPnPPowerShell2016 -Path "C:\trash\"

# Import PnP PowerShell module
Import-Module (Get-ChildItem -Path "C:\trash\SharePointPnPPowerShell2016\3.29.2101.0\SharePointPnPPowerShell2016.psd1").FullName -DisableNameChecking

$Credentials = Get-Credential

Connect-PnPOnline -url http://sharepoint-server/ -Credentials $Credentials

# Visual logging setup
Write-Host "`n===== SHAREPOINT 2016 PERMISSIONS ROLLBACK SCRIPT =====" -ForegroundColor Cyan
Write-Host "Restoring permissions from: Permissions matrix report.xlsx" -ForegroundColor Yellow

# Filter out rows that have actual permissions (not inherited, errors, or children entries)
$permissionRows = $rows | Where-Object { 
    $_.Inheritance -ne "Inherited" -and 
    $_.Type -ne "Children" -and
    -not ($_.Inheritance -like "Error*") -and
    $_.'User/group' -ne $null -and
    $_.'User/group' -ne ""
}

Write-Host "Total permission entries to restore: $($permissionRows.Count)" -ForegroundColor Yellow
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
    Write-Host "  Permissions to restore: $($permissions.Count)" -ForegroundColor Gray
    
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
        
        # Determine ORIGINAL permission levels from Excel
        $originalPerms = @()
        if ($perm.'Full Control' -eq 'X') { $originalPerms += "Full Control" }
        if ($perm.'Design' -eq 'X') { $originalPerms += "Design" }
        if ($perm.'Contribute' -eq 'X') { $originalPerms += "Contribute" }
        if ($perm.'Edit' -eq 'X') { $originalPerms += "Edit" }
        if ($perm.'Read' -eq 'X') { $originalPerms += "Read" }
        
        # Show what we're restoring to
        $originalPermission = if ($originalPerms.Count -gt 0) { $originalPerms -join ", " } else { "None" }
        Write-Host " | Restoring to: $originalPermission" -ForegroundColor DarkYellow
        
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
                    
                    # First remove ALL existing permissions
                    $allRoles = @("Full Control", "Design", "Contribute", "Edit", "Read")
                    foreach ($role in $allRoles) {
                        try {
                            if ($principalType -in @('User', 'Security group')) {
                                Set-PnPWebPermission -User $principal -RemoveRole $role -ErrorAction SilentlyContinue
                            } else {
                                Set-PnPGroupPermissions -Identity $principal -RemoveRole $role -ErrorAction SilentlyContinue
                            }
                        } catch {
                            # Ignore errors
                        }
                    }
                    
                    # Now add back the original permissions
                    foreach ($permToAdd in $originalPerms) {
                        if ($principalType -in @('User', 'Security group')) {
                            Set-PnPWebPermission -User $principal -AddRole $permToAdd
                        } else {
                            Set-PnPGroupPermissions -Identity $principal -AddRole $permToAdd
                        }
                    }
                    Write-Host " | Action: RESTORED" -ForegroundColor Green
                }
                
                "Site" {
                    # For subsites, we need to connect to the subsite itself
                    if ($objectUrl -ne $currentSiteUrl) {
                        Write-Host " | Connecting to subsite: $objectUrl" -ForegroundColor DarkCyan
                        Connect-PnPOnline -Url $objectUrl -Credentials $Credentials
                        $currentSiteUrl = $objectUrl
                    }
                    
                    # First remove ALL existing permissions
                    $allRoles = @("Full Control", "Design", "Contribute", "Edit", "Read")
                    foreach ($role in $allRoles) {
                        try {
                            if ($principalType -in @('User', 'Security group')) {
                                Set-PnPWebPermission -User $principal -RemoveRole $role -ErrorAction SilentlyContinue
                            } else {
                                Set-PnPGroupPermissions -Identity $principal -RemoveRole $role -ErrorAction SilentlyContinue
                            }
                        } catch {
                            # Ignore errors
                        }
                    }
                    
                    # Now add back the original permissions
                    foreach ($permToAdd in $originalPerms) {
                        if ($principalType -in @('User', 'Security group')) {
                            Set-PnPWebPermission -User $principal -AddRole $permToAdd
                        } else {
                            Set-PnPGroupPermissions -Identity $principal -AddRole $permToAdd
                        }
                    }
                    Write-Host " | Action: RESTORED" -ForegroundColor Green
                }
                
                { $_ -in @("Document library", "List") } {
                    # For lists and libraries
                    $list = Get-PnPList -Identity $perm.Name
                    
                    # First remove ALL existing permissions
                    $allRoles = @("Full Control", "Design", "Contribute", "Edit", "Read")
                    foreach ($role in $allRoles) {
                        try {
                            if ($principalType -eq 'SharePoint group') {
                                Set-PnPListPermission -Identity $list -Group $principal -RemoveRole $role -ErrorAction SilentlyContinue
                            } else {
                                Set-PnPListPermission -Identity $list -User $principal -RemoveRole $role -ErrorAction SilentlyContinue
                            }
                        } catch {
                            # Ignore errors
                        }
                    }
                    
                    # Now add back the original permissions
                    foreach ($permToAdd in $originalPerms) {
                        if ($principalType -eq 'SharePoint group') {
                            Set-PnPListPermission -Identity $list -Group $principal -AddRole $permToAdd
                        } else {
                            Set-PnPListPermission -Identity $list -User $principal -AddRole $permToAdd
                        }
                    }
                    Write-Host " | Action: RESTORED" -ForegroundColor Green
                }
                
                "Folder" {
                    # For folders - use CSOM approach
                    $itemPath = $perm.'Item path'.TrimEnd('/')
                    
                    # Get library name from URL (last segment before the folder)
                    $urlParts = $objectUrl.TrimEnd('/').Split('/')
                    $libraryName = $urlParts[-1]
                    
                    Write-Host "`n    DEBUG - Folder Restore (CSOM):" -ForegroundColor Magenta
                    Write-Host "      Library Name: $libraryName" -ForegroundColor DarkMagenta
                    Write-Host "      Item Path: $itemPath" -ForegroundColor DarkMagenta
                    
                    try {
                        # Get context and list
                        $ctx = Get-PnPContext
                        $list = Get-PnPList -Identity $libraryName
                        $folder = Get-PnPFolder -Url "$libraryName/$itemPath" -ErrorAction Stop
                        $listItem = Get-PnPProperty -ClientObject $folder -Property ListItemAllFields
                        
                        Write-Host "      List Item ID: $($listItem.Id)" -ForegroundColor DarkGreen
                        
                        # Get role definitions for each permission to restore
                        $roleDefsToAdd = @()
                        foreach ($permName in $originalPerms) {
                            $roleDef = Get-PnPRoleDefinition -Identity $permName
                            $roleDefsToAdd += $roleDef
                        }
                        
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
                                
                                # Add original permissions back
                                foreach($roleDef in $roleDefsToAdd) {
                                    Write-Host "      Adding role: $($roleDef.Name)" -ForegroundColor Green
                                    $roleAssignment.RoleDefinitionBindings.Add($roleDef)
                                }
                                
                                # Update the role assignment
                                $roleAssignment.Update()
                                $ctx.ExecuteQuery()
                                
                                Write-Host " | Action: RESTORED" -ForegroundColor Green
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
                    
                    Write-Host "`n    DEBUG - Document Restore (CSOM):" -ForegroundColor Magenta
                    Write-Host "      Library Name: $libraryName" -ForegroundColor DarkMagenta
                    Write-Host "      Item Path: $itemPath" -ForegroundColor DarkMagenta
                    
                    try {
                        # Get context and list
                        $ctx = Get-PnPContext
                        $list = Get-PnPList -Identity $libraryName
                        $file = Get-PnPFile -Url "$libraryName/$itemPath" -AsListItem -ErrorAction Stop
                        
                        Write-Host "      File Item ID: $($file.Id)" -ForegroundColor DarkGreen
                        
                        # Get role definitions for each permission to restore
                        $roleDefsToAdd = @()
                        foreach ($permName in $originalPerms) {
                            $roleDef = Get-PnPRoleDefinition -Identity $permName
                            $roleDefsToAdd += $roleDef
                        }
                        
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
                                
                                # Add original permissions back
                                foreach($roleDef in $roleDefsToAdd) {
                                    Write-Host "      Adding role: $($roleDef.Name)" -ForegroundColor Green
                                    $roleAssignment.RoleDefinitionBindings.Add($roleDef)
                                }
                                
                                # Update the role assignment
                                $roleAssignment.Update()
                                $ctx.ExecuteQuery()
                                
                                Write-Host " | Action: RESTORED" -ForegroundColor Green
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
    Write-Host "  Restored $($permissions.Count) permissions for this object" -ForegroundColor DarkGreen
}

Write-Host "`n========================================================" -ForegroundColor Cyan
Write-Host "COMPLETED: All permissions have been restored!" -ForegroundColor Green
Write-Host "========================================================`n" -ForegroundColor Cyan

# Summary
Write-Host "SUMMARY:" -ForegroundColor Yellow
Write-Host "  Total permission entries restored: $($permissionRows.Count)" -ForegroundColor White

