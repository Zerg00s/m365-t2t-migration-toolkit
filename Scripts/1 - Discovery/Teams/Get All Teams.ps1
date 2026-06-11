# ======================================================================================= #
#                                  VARIABLES
# ======================================================================================= #
$excelPath = ".\fabrikam - Teams Report.xlsx"

# ======================================================================================= #

if (-not (Get-Module -Name ImportExcel -ListAvailable)) {
    Install-Module -Name ImportExcel -Scope CurrentUser -Force
}

if (-not (Get-Module -Name MicrosoftTeams -ListAvailable)) {
    Install-Module -Name MicrosoftTeams -Force -AllowClobber -Scope CurrentUser
}

Connect-MicrosoftTeams

# Get All Teams
$scriptStart = Get-Date
$Teams = Get-Team 
$scriptEnd = Get-Date
Write-Host "Total Teams Found: $($Teams.Count)"  -ForegroundColor Green
Write-Host "Time to get all Teams: $($scriptEnd - $scriptStart)" -ForegroundColor Magenta


# ================================================== #
#           Export All Teams to Excel
# ================================================== #
$Teams | Select-Object GroupId, DisplayName, Description, MailNickName, Visibility, CreatedDateTime | Export-Excel -Path $excelPath -WorksheetName "All Teams" -AutoSize -AutoFilter -BoldTopRow -FreezeTopRow
Write-Host "All Teams report exported to: $excelPath" -ForegroundColor Green
