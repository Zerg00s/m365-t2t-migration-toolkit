# Connect-PnPOnline -Url https://fabrikam.sharepoint.com -ClientId 0a430419-8fef-4ccc-be9d-6add9b3bf2c8 -ClientSecret 93ad8939-5502-4c1f-9163-ff04d404044c


# Get-Module *pnp* -ListAvailable

Install-Module -Name ExchangeOnlineManagement -Scope CurrentUser
Import-Module ExchangeOnlineManagement

Connect-ExchangeOnline -UserPrincipalName admin@fabrikam.onmicrosoft.com  # [-ExchangeEnvironmentName <Value>] [-ShowBanner:$false] [-DelegatedOrganization <String>] [-SkipLoadingFormatData]


# Install-Module MicrosoftTeamsPowerShell -Scope CurrentUser

Install-Module -Name MicrosoftTeams  -Scope CurrentUser -AllowClobber 

Connect-MicrosoftTeams

$Teams = Get-Team


$Rows = Import-Excel "C:\Migration\Downloads\Teams Migration Mapping - 2025.xlsx"

$Rows.Count

$FilteredRows = $Rows | Where-Object {$_.Batch -match "Batch"}
$FilteredRows = $FilteredRows | Where-Object {$_.'Target Group ID'.trim() -ne "" -and $_.'Target Group ID' -ne $null }
$FilteredRows.Count

for($i = 0; $i -lt $FilteredRows.Count; $i++){

    $row = $FilteredRows[$i]
    $GroupID = $row.'Target Group ID'

    $TeamUsers = @(Get-TeamUser -GroupId $GroupID)

    $Team = Get-team -GroupId $GroupID 

    Write-Host "$($i + 1) / $($FilteredRows.Count) | Group: $($row.'Source Group') | $($Team.MailNickName)@... $($TeamUsers[0].Name) " -ForegroundColor Yellow -NoNewline

    If($TeamUsers.Count -ne 1){
        Write-Host " " Multiple owners! -ForegroundColor Red
    }else{
        Write-Host ""
    }  

    Remove-Team -GroupId $GroupID 


}




