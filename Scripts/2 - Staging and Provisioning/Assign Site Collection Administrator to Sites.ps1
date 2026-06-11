# Connect-sposervice -url https://contoso-admin.sharepoint.com


# $URLs = Get-Clipboard
Write-Host $URLS.Count


for ($i = 0; $i -lt $URLs.Count; $i++) {
    $url = $URLs[$i]
    # $URL = Get-Clipboard
    Write-Host "$($i + 1) / $($URLs.Count) $url"    
    Set-SPOUser -site $url -LoginName admin@fabrikam.com -IsSiteCollectionAdmin $True   
}


# $TargetURls = Get-Clipboard
Write-Host $TargetURls.Count
Connect-sposervice -url https://fabrikam-admin.sharepoint.com

for ($i = 0; $i -lt $TargetURls.Count; $i++) {
    $url = $TargetURls[$i]
    Write-Host "$($i + 1) / $($TargetURls.Count) $url"    
    Set-SPOUser -site $url -LoginName admin@fabrikam.com  -IsSiteCollectionAdmin $True   
}


