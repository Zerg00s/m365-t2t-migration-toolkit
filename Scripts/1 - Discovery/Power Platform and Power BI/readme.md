
# Tenant-level analytics

https://learn.microsoft.com/en-us/power-platform/admin/tenant-level-analytics?tabs=new#how-do-i-enable-tenant-level-analytics

# Power Platform Admin Center

https://admin.powerplatform.microsoft.com/billing/licenses/PowerApps/overview

![Power Platform Licensing - very useful ](image-1.png)

![Sample](image-2.png)

## View and Download the Reports

https://learn.microsoft.com/en-us/power-platform/admin/powerapps-analytics-reports

[Download reports](https://learn.microsoft.com/en-us/power-platform/admin/analytics-common-data-service?WT.mc_id=ppac_inproduct_analytics#download-reports)

---------------------------------------

# Using PowerShell to list all Power Automate Flows and the Connectors they are using

```powershell

# Install prerequisites
# Check if the modules are installed, and install them if they are not
if (-not (Get-Module -ListAvailable -Name Microsoft.PowerApps.Administration.PowerShell)) {
    Install-Module -Name Microsoft.PowerApps.Administration.PowerShell -Scope CurrentUser -Force
}

$FilePath = "D:\FlowsExport.csv"
$Flows = Get-AdminFlow
"Name" + "," + "Enabled" + "," + "Connectors" | Out-File $FilePath
ForEach ($Flow in $Flows)
{
    $FlowInfo = Get-AdminFlow -FlowName $Flow.FlowName -EnvironmentName $Flow.EnvironmentName
    $Connectors = $FlowInfo.Internal.properties.connectionReferences
    $ConnectorDetails = ""
    $Connectors.PSObject.Properties | ForEach-Object {
         $ConnectorDetails += $_.Value.DisplayName + " | "
    }
    ($Flow.DisplayName.Replace(","," ")) + "," + $Flow.Enabled + "," + $ConnectorDetails | Out-File $FilePath -Append
}
```

![alt text](image.png)
