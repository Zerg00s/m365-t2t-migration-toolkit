#Migration Partner - Contoso/Fabrikam
#Script to extract dataflows

Import-Module MicrosoftPowerBIMgmt.Profile
Connect-PowerBIServiceAccount 
$connectedAt = Get-Date
Write-Host "Token Refreshed on : $($connectedAt) "
#Get-PowerBIAccessToken


Import-Module MicrosoftPowerBIMgmt
Import-Module -Name MicrosoftPowerBIMgmt.Workspaces

Import-Module -Name MicrosoftPowerBIMgmt.Reports
Import-Module -Name MicrosoftPowerBIMgmt.Data

#region File Configuration
# Define output CSV file name and path.
$staticFileNamePart = "PowerBI-Dataflow_Inventory"
$currentDateTime = Get-Date -Format "yyyyMMdd_HHmmss" # Timestamp for unique filenames.
$fileName = "$($staticFileNamePart)_$($currentDateTime).csv"
$directoryPath = ".\" # Current directory. Change if needed (e.g., "C:\Your\Folder").
$FilePath = Join-Path -Path $directoryPath -ChildPath $fileName
#endregion

$WorkplaceID_Header = "WorkspaceID"
$WorkplaceName_Header = "WorkspaceName"
$IsReadOnly_Header = "IsReadOnly"
$IsOrphaned_Header = "IsOrphaned"
$WS_Users_Header = "WorkspaceUsers"
$Dataflow_Header = "DataflowList"
$DataflowUsers_Header = "DataflowUsers"

$WorkplaceID_TEMP = ""
$WorkplaceName_TEMP = ""
$IsReadOnly_TEMP = ""
$IsOrphaned_TEMP = ""
$WS_Users_TEMP = ""
$Dataflows_TEMP = ""

$WorkplaceID = ""
		
$NewExcelRow = ""
$NewExcelRowHeader = "$WorkplaceID_Header,$WorkplaceName_Header,$IsReadOnly_Header,$IsOrphaned_Header,$WS_Users_Header,$Dataflow_Header,$DataflowUsers_Header"
$NewExcelRowHeader | Add-Content -Path $FilePath	
	

# Initialize
$top = 900  # Max allowed per call
$skip = 0
$workspacesJSON = Invoke-PowerBIRestMethod -Url "/admin/groups?%24top=$top&%24skip=$skip&%24expand=dataflows" -Method Get 
$workspaceObjectAll =	($workspacesJSON | ConvertFrom-Json).value | Select-Object *   #All workspaces
$workspaceObject =	($workspacesJSON | ConvertFrom-Json).value | Where-Object { $_.type -eq "Workspace" }

Write-Host "All Workspaces count :  $($workspaceObjectAll.value.Count)"
Write-Host "Shared Workspaces count :  $($workspaceObject.value.Count)"


$totalReportsCount = 0
$totalDataflowsCount = 0
foreach ($workspaceRow in $workspaceObject) {
	
    $WorkplaceID = $workspaceRow.id
    $WorkplaceName = $workspaceRow.Name
    $IsReadOnly = $workspaceRow.isReadOnly
    $IsOrphaned = $workspaceRow.state
    $WS_Users = ""
    $Dashboards_List = ""
    $dataflows_List = ""
        

    foreach ($dataflow in $workspaceRow.dataflows) {
        Write-Host "WorkplaceID:  $($WorkplaceID)"
        $dataflowDetailsJSON = Invoke-PowerBIRestMethod -Url "admin/groups/$($WorkplaceID)/dataflows" -TimeoutSec 5 -Method Get 
        $dataflowDetailsList = ($dataflowDetailsJSON | ConvertFrom-Json).value | Select-Object *  
            
        $NewExcelRow = "$WorkplaceID_TEMP,$WorkplaceName_TEMP,$IsReadOnly_TEMP,$IsOrphaned_TEMP,$WS_Users_TEMP,$Dashboards_TEMP,$ReportId_TEMP,$ReportName_TEMP,$ReportUsers_TEMP,$DatasetId_TEMP,$DatasetName_TEMP,$ConfiguredBy_TEMP,$IsRefreshable_TEMP,$DatasourceType_TEMP,$ConnectionDetails_TEMP"
        $NewExcelRow | Add-Content -Path $FilePath	
		
        $NewWorkpaceRow = "$WorkplaceID,$WorkplaceName,$IsReadOnly,$IsOrphaned,$WS_Users,$Dashboards_List"
        $NewWorkpaceRow | Add-Content -Path $FilePath	

        foreach ($dataflowDetail in $dataflowDetailsList) {
            $dataflowDetail_List = $dataflows_List + " DataflowName:" + $dataflowDetail.name + " DETAILS- " + $dataflowDetail
            Write-Host "dataflowDetail_List:  $($dataflowDetail_List)"

            $dataflowName = $dataflow.name
            $dataflowId = $dataflow.objectId

            Write-Host "DataflowId:  $($dataflowId)"
            $dataflowUsers = ""

            $dataflowJSON = Invoke-PowerBIRestMethod -Url "admin/dataflows/$($dataflowId)/users" -TimeoutSec 5 -Method Get 
            $dataflowUsersList = ($dataflowJSON | ConvertFrom-Json).value | Select-Object *  


            $NewExcelRow = "$WorkplaceID_TEMP,$WorkplaceName_TEMP,$IsReadOnly_TEMP,$IsOrphaned_TEMP,$WS_Users_TEMP,$dataflowDetail_List,$dataflowUsersList "
            $NewExcelRow | Add-Content -Path $FilePath
        }            

    }    

}

