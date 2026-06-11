Import-Module ShareGate
$ErrorActionPreference = "Stop"

# Establish connection using the browser. This connection will be used later to re-use credentials
$connection = Connect-Site -Url https://contoso.sharepoint.com -Browser

$FullMigration = $false
If ($FullMigration){
    $copysettings = New-CopySettings -OnContentItemExists Overwrite 
}else{    
    $copysettings = New-CopySettings -OnContentItemExists IncrementalUpdate
}

# ============================================= #
#              Load mapping file 
# ============================================= #
$mappings = New-MappingSettings
$mappings = Import-UserAndGroupMapping -MappingSettings $mappings -Path "C:\Migration\MappingFile-UnresolvedUsers.sgum"

$Folders = Import-Excel "C:\Migration\Migration Mapping.xlsx"
$SimpleMigrationFolders = $Folders | Where-Object {$_.'Simple Migration' -eq "Yes"}
$ComplexMigrationFolders = $Folders | Where-Object {$_.'Simple Migration' -eq "No"}

# Import-PropertyTemplate -Path "C:\Migration\Preserve only Authors.sgt" -List $dstList  -Overwrite

# ============================================= #
#              Run Simple Migrations
# ============================================= #
# 
# for($i = 0; $i -lt $SimpleMigrationFolders.Count; $i++){
#     # $i = 3
#     # $row = $SimpleMigrationFolders[$i]
#     $row = $SimpleMigrationFolders[$i]
# 
#     if( $row.'Decision' -match "Do Not Migrate"){
#         continue
#     }
# 
#     $Name = $row.Name
#     $SourcePath = $row.Path
#     $TargetSite = $row.'Target Site'
#     $TaskName = "$Name  | $SourcePath | $($row.'Files') files | $($row.'Size on Disk, GB') GB $(if($FullMigration){"Full"}else{"Delta"})"
#     $TargetLibrary = "Documents"
#     Write-Output "$($i+1) / $($SimpleMigrationFolders.Count ) $TaskName"
# 
#     $dstSite = Connect-Site -Url $TargetSite -UseCredentialsFrom $connection 
#     $dstList = Get-List -Name $TargetLibrary -Site $dstSite
#     Import-PropertyTemplate -Path "C:\Migration\Preserve only Authors.sgt" -List $dstList  -Overwrite
# 
#     Import-Document -SourceFolder $SourcePath -DestinationList $dstList `
#     -TemplateName "Preserve only Authors" -CopySettings $copysettings -MappingSettings $mappings `
#     -TaskName $TaskName -Verbose -InsaneMode # -WhatIf # -NormalMode 
# }

# ============================================= #
#              Run Complex Migrations
# ============================================= #

$AllSheets = Get-ExcelSheetInfo "C:\Migration\Migration Mapping.xlsx"




# Start from the second sheet: the first sheet is not used for these migrations
for($j = 27; $j -lt $AllSheets.Count; $j++){
    # $j = 7
    Write-Host $AllSheets[$j].Name -ForegroundColor Yellow $("$($j+1) / $($AllSheets.Count)")
    $Rows  = Import-Excel $AllSheets[$j].Path -WorksheetName $AllSheets[$j].Name

    $SimpleMigration = $SimpleMigrationFolders | where-Object {$_.Name -eq $AllSheets[$j].Name}
    if($SimpleMigration){
        Write-host "Skipping $($AllSheets[$j].Name) since it's a simple migration" -ForegroundColor Green
        Continue
    }

    # Find all $Rows that folders (have no file extensions)
    $FolderRows = $Rows | Where-Object { $_.Path -notmatch "\.[a-zA-Z0-9]+$"  -and $_.'Decision' -ne  "Do Not Migrate"}
    

    # check if all these paths exist. If they don't - write to output and exclude from the array.
    $FolderRows = $FolderRows | Where-Object { Test-Path $_.Path }
    
    # Group the FolderRows by 'Target Library'
    $GroupedFolderRows = $FolderRows | Group-Object 'Target Library'

    $GroupedFolderRows = @($GroupedFolderRows | Where-Object {$_.Name -ne ""})

   
    # Migrate all folders that have the same Destination Document Library:
    # TODO; set K to 0
    for ($k=0; $k -lt $GroupedFolderRows.Count; $k++) {
        $group = $GroupedFolderRows[$k]
        $TargetLibrary = $group.Name
        $FolderPathsArray = $group.Group | Select-Object -ExpandProperty Path            
       
        $TargetSite = $group.Group[0].'Target Site'
        $SourcePath = $group.Group[0].Path
        $TrimmedPath = (Split-Path $SourcePath -Parent); Write-Output $TrimmedPath

        $totalSizeGB = ($group.Group | Measure-Object -Property 'Size (GB)' -Sum).Sum
        $totalFiles = ($group.Group | Measure-Object -Property Files -Sum).Sum
        
        
        $TaskName = "$TrimmedPath | $($FolderPathsArray.Count) folders | $totalFiles Files | $totalSizeGB GB > $TargetLibrary  $(if($FullMigration) {"(Full)"}else{"(Delta)"})"
        Write-Output "$($k+1) / $($GroupedFolderRows.Count) $TaskName"

        $dstSite = Connect-Site -Url $TargetSite -UseCredentialsFrom $connection 
        $dstList = Get-List -Name $TargetLibrary -Site $dstSite

        Import-PropertyTemplate -Path "C:\Migration\Preserve only Authors.sgt" -List $dstList  -Overwrite

        Import-Document -SourceFilePath $FolderPathsArray -DestinationList $dstList `
        -TemplateName "Preserve only Authors" -CopySettings $copysettings -MappingSettings $mappings `
        -TaskName $TaskName -Verbose -InsaneMode # -WhatIf # -NormalMode 
      
    }

    # ================================================ #
    #    Migrate Individual Files in the Root folder   #
    # ================================================ #
    # Find all $Rows that are files (have file extensions)
    $FileRows = $Rows | Where-Object { $_.Path -match "\.[a-zA-Z0-9]+$" }
    $FilePathsArray = $FileRows | Select-Object -ExpandProperty Path
   
    $TaskName = "$($FilePathsArray.Count) files | $TargetSite |  $(if($FullMigration){"(Full)"}else{"Delta"})"

    if ($FilePathsArray.Count -gt 0) {
        Write-Output "Migrating individual files in the root folder for $($AllSheets[$j].Name)"

        # Each Excel sheet has the same Target Site SharePoint site. So no need to connect again
        $dstSite = Connect-Site -Url $TargetSite -UseCredentialsFrom $connection 
        $dstList = Get-List -Name "Documents" -Site $dstSite

        Import-Document -SourceFilePath $FilePathsArray -DestinationList $dstList `
        -TemplateName "Preserve only Authors" -CopySettings $copysettings -MappingSettings $mappings `
        -TaskName $TaskName -Verbose -InsaneMode # -WhatIf # -NormalMode 
    } else {
        Write-Output "No individual files found to migrate in the root folder for $($AllSheets[$j].Name)"
    }
}
