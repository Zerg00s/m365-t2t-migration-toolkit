$ErrorActionPreference = "Stop"
$FilePath = "C:\Migration\Scripts\PowerShell Scripts\SharePoint-OneDrive-Teams-Migration Mapping.xlsx"
$SheetName = "Source OneDrive Sites"

$rows = Import-Excel -Path $FilePath -WorksheetName $SheetName

$filteredRows = $rows | Where-Object {$_.Subfolder -ne "" -and $_.Subfolder -ne $null}
$filteredRows.Count

for($i=5; $i -lt $filteredRows.Count;$i++){
    $row = $filteredRows[$i]
    $TargetSiteUrl = $row.'Target Site'
    $folderName = $row.Subfolder
    Write-host "$($i+1) / $($filteredRows.Count) | $($row.'Target Site') | $($row.Subfolder)"
    Connect-PnPOnline -Url $TargetSiteUrl -UseWebLogin
    Add-PnPFolder -Name $folderName -Folder "Documents"
}