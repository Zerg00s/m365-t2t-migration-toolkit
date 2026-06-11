# Enable concealed user groups and site names

REMOVE THE CHECKBOX FROM HERE:

![alt text](img/image.png)

# PowerShell Modules

## ImportExcel module

```powershell
Install-Module ImportExcel -scope CurrentUser 
```

## Microsoft Graph PowerShell Module

```powershell
Install-Module -Name Microsoft.Graph -scope CurrentUser -AllowClobber
Import-Module Microsoft.Graph
Connect-MgGraph -Scopes "Group.Read.All", "User.Read.All", "Directory.Read.All", "Sites.Read.All", "Sites.ReadWrite.All"```

## Azure AD Module (Deprecated in favor of Microsoft Graph)

```powershell

Used to get the list of users and their UPNs

```powershell
Install-Module AzureAD -scope CurrentUser 
Import-Module AzureAD -scope CurrentUser
Connect-AzureAD -AccountId svc-migration@contoso.com
```

## Power Apps PowerShell Administration Module

```powershell
# Install prerequisites
Install-Module -Name Microsoft.PowerApps.Administration.PowerShell -Scope CurrentUser
Install-Module -Name Microsoft.PowerApps.PowerShell -AllowClobber -Scope CurrentUser

# Sign in
Add-PowerAppsAccount

$Environments = Get-AdminPowerAppEnvironment
$Environments | ft
$Environments |  Export-Csv -Path '.\Environments.csv'


$PowerApps = Get-PowerApp
$PowerApps | ft
$PowerApps |  Export-Csv -Path '.\Environments.csv'

$Flows = Get-AdminFlow
Write-host $($Flows.count) Flows found

# Export all flows to the CSV file
$Flows  | Export-Csv -Path '.\FlowExport.csv'

# Export a list of assigned user licenses
Get-AdminPowerAppLicenses -OutputFilePath 'PowerApps Licenses.csv'

```

## Power BI PowerShell Module

```powershell
Install-Module -Name MicrosoftPowerBIMgmt -scope CurrentUser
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

```
