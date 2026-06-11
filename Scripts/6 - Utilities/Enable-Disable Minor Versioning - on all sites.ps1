$ErrorActionPreference = 'Stop'

# ========================================= #

# $rows = Import-Excel -path "C:\Migration\Scripts\PowerShell\Migration Mapping.xlsx"
$rows = Get-Content "C:\Migration\Scripts\PowerShell\uConnect-Page Migration\All-Sites.txt"

for($i = 0; $i -lt $rows.Count; $i++){
    $row = $rows[$i]
    $SiteURL = $row
  
    Connect-PnPOnline -Url $SiteURL -UseWebLogin
    Write-Host "$($i+1) / $($Rows.Count) - $($Row.Title) | $SiteURL " -Foreground Cyan


    # Enable minor versioning for Site Pages
    $list = Get-PnPList -Identity "Site Pages"
    $list.EnableMinorVersions = $true
    $list.Update()
    Invoke-PnPQuery
    
 
   
    Write-Host  $SiteURL Tags field ensured -ForegroundColor Green

}


