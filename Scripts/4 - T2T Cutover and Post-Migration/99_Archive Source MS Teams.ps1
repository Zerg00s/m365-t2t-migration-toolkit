# Get-Module -ListAvailable -Name MicrosoftTeams
# Install-Module MicrosoftTeams -Scope CurrentUser -AllowClobber

Connect-MicrosoftTeams
$Teams =  Get-Team # -Archived:$false 

Write-host $Teams.Count Teams found


$TeamRows = Import-Excel "C:\Migration\T2T Migration Waves\2025 T2T Waves\MappingsCompleted\Teams Mapping with Priorities.xlsx"
Write-Host $TeamRows.Count rows in the spreadsheet

$FilteredTeams = $TeamRows | Where-Object {$_.'Migration Priority' -eq "1"}
Write-Host $FilteredTeams.Count filtered rows in the spreadsheet -ForegroundColor Gray

for($i = 0;$i -lt $FilteredTeams.Count; $i++ ){
    $FilteredTeam = $FilteredTeams[$i]
    Write-Host "$($i+1) / $($FilteredTeams.Count) - $($FilteredTeam.'Team Name' )" -ForegroundColor Green
    
    $Team = $Teams | Where-Object {$_.GroupId -eq $FilteredTeam.'Team Id'}
    if($Team){

        if($Team.Archived){
            Write-Host $($FilteredTeam.'Team Name' ) Team was already archived ID $( $FilteredTeam.'Team Id') -ForegroundColor Gray
        }else{
            Set-TeamArchivedState -GroupId $FilteredTeam.'Team Id' -Archived $True
            Write-Host $($FilteredTeam.'Team Name' ) Team is now archived ID $( $FilteredTeam.'Team Id') -ForegroundColor Cyan
        }        
        
        
    }else{
        Write-Host $($FilteredTeam.'Team Name' ) Team with ID $( $FilteredTeam.'Team Id') is not fond -ForegroundColor Red
        continue
    }
    
}




# Restore Archived Team
