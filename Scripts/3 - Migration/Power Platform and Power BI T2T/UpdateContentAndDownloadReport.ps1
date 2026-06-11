#Install-Module -Name MicrosoftPowerBIMgmt -Force
Login-PowerBI

$blankReportName="BlankReport"
$newReportName=$blankReportName

# Define the new folder path
$folderPath = "C:\PowerBI\DownloadedReports"

# Create the folder if it doesn't exist
if (-Not (Test-Path -Path $folderPath)) {
    New-Item -Path $folderPath -ItemType Directory
    Write-Host "Folder created at $folderPath"
} else {
    Write-Host "Folder already exists at $folderPath"
}



# Get workspace by name
$wsname = Read-Host "Enter your Shared Workspace name"
$workspace = Get-PowerBIWorkspace -Name "$wsname"#nkWorkspace
#$workspace.Id

# Step 3: List datasets in the workspace
$datasets = Get-PowerBIDataset -WorkspaceId $workspace.Id
#$datasets | Select-Object Id, Name, WebUrl
$sampleDataSet="nk-companies-dashboard"

$reportsSet = Get-PowerBIReport -WorkspaceId $workspace.Id
$reportsSet = $reports | Where-Object { $_.DatasetId -ne $null }


$reports =@()
$datasets =@()
foreach ($reportsfilter in $reportsSet)
{
    $reportId = $reportsfilter.Id
    $linkedReports = $reports | Where-Object { $_.Id -eq $reportId }

    if (-not $linkedReports) {
        $reports += $reportsfilter

    }

    $datasetId = $reportsfilter.DatasetId
    $linkedDatasets = $datasets | Where-Object { $_.Id -eq $datasetId }

    if (-not $linkedDatasets) {

        $apiUrl="datasets/$($datasetId)"
        $apiContentResponse = Invoke-PowerBIRestMethod -Url $apiUrl -Method GET -ContentType "application/json"
        $updateJSON = $apiContentResponse | ConvertFrom-Json

        $datasets += $updateJSON
    }

}



foreach($datasetsRow in $datasets)
{
    #if($datasetsRow.Name -eq $sampleDataSet)
    #{
            #$datasetsRow.Id ="9007832e-a90e-4bc9-87f2-69b41b6ffbc6"
            $linkedReports = $reports | Where-Object { $_.DatasetId -eq $datasetsRow.Id  -and $_.Name -ne $newReportName}
            $sampleBlankReport = $reports | Where-Object { $_.DatasetId -eq $datasetsRow.Id -and $_.Name -eq $newReportName }
            #$sampleBlankReport
            if($null -ne $sampleBlankReport -and $sampleBlankReport -ne "")
            {

                    foreach($report in $linkedReports)
                    {
                      # $sampleReportId="feb46a36-f056-488e-a52b-5ed74d9d3401"
               
                       #if($report.Id -eq $sampleReportId)
                       #{
                           $reportNewReportId= $sampleBlankReport.Id
           
                           $reportOldReportId= $report.Id

                           #$sampleBlankReport
                           #$reportOldReportId
                           #$reportNewReportId

                           # Create request body
                            $body = @{
                                sourceReport = @{
                                    sourceReportId = $reportOldReportId
                                    sourceWorkspaceId = $workspace.Id
                                }
                                sourceType = "ExistingReport"
                            } | ConvertTo-Json -Depth 3

                            try
                            {
                                $apiUrl="groups/$($workspace.Id)/reports/$($reportNewReportId)/UpdateReportContent"
                                $updateContentResponse = Invoke-PowerBIRestMethod -Url $apiUrl -Method POST -Body $body -ContentType "application/json"
                                $updateContentJSON = ($updateContentResponse | ConvertFrom-Json).value | Select-Object *
                                Write-Host "Report Content Updated Successfully."

                                # Rename the report
                                $newReportName=$workspace.Name + "_" + $datasetsRow.Name + "_" +$report.Name

                                #Set-PowerBIReport -Id $reportNewReportId -WorkspaceId $workspace.Id -Name $newReportName   
                                Export-PowerBIReport -Id $report.Id -WorkspaceId $workspace.Id -OutFile "C:\PowerBI\DownloadedReports\$newReportName.pbix"
                                Write-Host "Downloabale Report Downloaded Successfully : "  $newReportName 


                            }
                            catch {
                                $_.Exception | Format-List -Force
                                Write-Host "Error updating or Exporting Report Content."
                            }
                            
                            $newReportName=$blankReportName
                        #}
                    }
            }
            else
            {
                Write-Host "Blank Template was not found for dataset named : " $datasetsRow.Name
            }

    #}

}
