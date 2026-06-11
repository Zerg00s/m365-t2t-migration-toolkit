# ============================================================ #
#   Part 1: Lock OneDrives
# ============================================================ #
Connect-SPOService -url https://contoso-admin.sharepoint.com

$rows = Import-Excel "C:\Migration\T2T Migration Waves\PV T2T migrations list.xlsx" 

# Filter rows before the for loop
$filteredRows = $rows | Where-Object {
    $_.'Source URL' -ne ""  -and $_.'Source URL' -ne $null -and
    $_.'Target URL' -ne ""  -and $_.'Target URL' -ne $null -and  $_.'Target URL' -ne "N/A"    
}

$rows.'Source URL'

foreach($row in $rows){
    $SiteURL = $row.'Source URL'
    # Set-SPOUser -Site $SiteURL -LoginName "admin@fabrikam.com" -IsSiteCollectionAdmin $true
    Set-SPOSite $SiteURL -LockState ReadOnly
    # Set-SPOSite $SiteURL -LockState Unlock
}

Disconnect-SPOService