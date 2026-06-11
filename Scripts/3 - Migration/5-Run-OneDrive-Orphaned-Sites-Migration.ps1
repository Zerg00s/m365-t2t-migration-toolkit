$ErrorActionPreference = "Stop"

$SourceTenant = Connect-Site -Url "https://fabrikamshipping-admin.sharepoint.com/" -Browser

$TargetOneDriveSite = Connect-Site -Url "https://gestioncontoso-my.sharepoint.com/personal/sharegatemigration_contoso_ca" -Browser
$targetList = Get-List -Name "Documents" -Site $TargetOneDriveSite

$CSV = Import-csv "C:\Migration\PowerShell Scripts\Blocked-Users-OneDrive-Sites-fabrikam.csv"   

$MasterFolderName = "Orphaned OneDrive Sites"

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
$mappings = Import-UserAndGroupMapping -MappingSettings $mappings -Path "C:\Migration\MappingFile.sgum"


foreach($row in $CSV){
    $sourceSite = Connect-Site -Url $row.'Source Site URL' -UseCredentialsFrom $SourceTenant
    $sourceList =  Get-List -Name "Documents" -Site $sourceSite

        
    $userFolderName = ($row.'Source Site URL' -split "/personal/")[1] -replace "/",""
    $targtFolder = $MasterFolderName +"/"+ $userFolderName
    
    try{
        $TaskName = "$userFolderName | $($row.Title) | $($row.'Size (MB)') MB"
        Copy-Content -SourceList $sourceList -DestinationList $targetList -DestinationFolder $targtFolder -TaskName $TaskName -Verbose -CopySettings $copysettings -MappingSettings $mappings -NormalMode # -WhatIf 
        Write-Output $row.'Source Site URL'
    }catch{
         Write-Output "Failed: $($row.'Source Site URL')"
    }
}
