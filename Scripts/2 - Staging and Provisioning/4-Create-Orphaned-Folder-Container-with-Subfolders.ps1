# Install-Module SharePointPnPPowerShellOnline -SCope CurrentUser
Import-Module SharePointPnPPowerShellOnline 

$ErrorActionPreference = 'Stop'

$CSV = Import-csv "C:\Migration\PowerShell Scripts\Blocked-Users-OneDrive-Sites-fabrikam.csv"   
$OneDriveSiteUrl = 'https://gestioncontoso-my.sharepoint.com/personal/sharegatemigration_contoso_ca'

Connect-PnPOnline -Url $OneDriveSiteUrl -UseWebLogin
$documentsList = Get-pnplist Documents

# Add a new folder to the Documents library at the root level
$MasterFolderName = "Orphaned OneDrive Sites"
try{
    Add-PnPFolder -Name  $MasterFolderName -Folder "$OneDriveSiteUrl/Documents"
}catch{
     Write-Output "could not created $MasterFolderName folder. It might already exists"
}

foreach($row in $CSV){
    $userFolderName = ($row.'Source Site URL' -split "/personal/")[1] -replace "/",""
    try{
        Add-PnPFolder -Name $userFolderName -Folder "$OneDriveSiteUrla/Documents/$MasterFolderName"
    }catch{
        Write-Output "could not created $userFolderName folder. It might already exists"
    }
}
 