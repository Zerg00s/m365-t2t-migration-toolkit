if (-not (Get-Module -ListAvailable -Name MicrosoftPowerBIMgmt)) {
    Install-Module -Name MicrosoftPowerBIMgmt -Scope CurrentUser -Force
}
Connect-PowerBIServiceAccount 

# Get all workspaces
$Workspaces = Get-PowerBIWorkspace -Scope Organization -All
$Workspaces | ft
$Workspaces | Export-CSV  -Path '.\Workspaces.csv'

$reports = Get-PowerBIReport -Scope Organization
$reports | ft
$reports | Export-CSV -Path '.\Reports.csv'

$dashboards = Get-PowerBIDashboard -Scope Organization
$dashboards | ft
$dashboards | Export-CSV -Path '.\Dashboards.csv'


$datasets = Get-PowerBIDataset
$datasets | ft
$datasets | Export-CSV -Path '.\Datasets.csv'