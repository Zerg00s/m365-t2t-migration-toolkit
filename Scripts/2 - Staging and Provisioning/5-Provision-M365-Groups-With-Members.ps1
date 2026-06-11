if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
    Install-Module -Name ExchangeOnlineManagement -RequiredVersion 3.5.1 -Force -scope CurrentUser -AllowClobber
}
Import-Module ExchangeOnlineManagement

Connect-ExchangeOnline -UserPrincipalName admin@fabrikam.onmicrosoft.com


$rows = Import-Excel "C:\Migration\Scripts\G2T Groups Maping.xlsx"

$rows = $rows | Where-Object {$_.'Google Group' -ne "" -and $_.'Google Group' -ne $null}

Write-Host $rows.Count "rows to process" -ForegroundColor Yellow

for($i=1; $i -lt $rows.Count; $i++){
    $row = $rows[$i]
    Write-Host "$($i+1) / $($rows.Count) | $($row.'Google Group' ) >  $($row.'Target M365 Group Mail' )"


    $Email = $row.'Target M365 Group Mail'
    $Alias = ($Email -split "@")[0]
    $DisplayName = $row.'Target M365 Group Name'
    $Owners = $row.'Group Owners'
    
    if($Owners.Count -gt 1){
       $FirstOwner = $Owners | select -First 
    }else{
       $FirstOwner = $Owners
    }
    $FirstOwner = $FirstOwner -replace "@contoso.com","@fabrikam.onmicrosoft.com"

    $Members = $row.'Group Members' -split "`r?`n"
    $Members = $Members | ForEach-Object {$_ -replace "@contoso.com","@fabrikam.onmicrosoft.com" -replace " ","" -replace "	",""}
    $ValidMemberUsers = @()
    foreach($Member in $Members){
       try{ 
        $user = Get-user -Identity $Member 
        if ($user){
            $ValidMemberUsers += $Member 
        }
        
       }catch{
        Write-Host $Member does not exist -ForegroundColor Yellow
       }    
    } 
    Write-host $ValidMemberUsers.Count valid users found
     
    $Owners = $row.'Group Owners' -split "`r?`n"
    $Owners = $Owners | ForEach-Object {$_ -replace "@contoso.com","@fabrikam.onmicrosoft.com" -replace " ","" -replace "	",""}


    $ValidOwnerUsers = @()
    foreach($OwnerUser in $Owners){
       try{ 
        $user = Get-user -Identity $OwnerUser 
        if ($user){
            $ValidOwnerUsers += $OwnerUser 
        }
        
       }catch{
        Write-Host $OwnerUser does not exist -ForegroundColor Yellow
       }    
    } 
    Write-host $ValidOwnerUsers.Count valid owners found
    
    $Group = New-UnifiedGroup -DisplayName $DisplayName -AccessType Private -EmailAddresses $Email -Owner $FirstOwner -Alias $Alias
   

    Add-UnifiedGroupLinks -Identity $Email -LinkType "Members" -Links $ValidMemberUsers

    Add-UnifiedGroupLinks -Identity $Email -LinkType "Owners" -Links $ValidOwnerUsers

}


# Google Group              
# G Group Name              
# Source M365 Group Exists  
# Target M365 Group Name    
# Target M365 Group Mail    
# Target Name Type. If exits
# Group Owners              
# Group Members             