<#
.SYNOPSIS
    This script automates Process of Uploading PBIX files based on Semantic Model and Workspace.This script allows to ocnnect reports to semantic model in other workspaces too.
 
.DESCRIPTION
    Connects to PowerBI service with User Credentials with admin access, upload all reports inside the folder based on Workspace, Semantic Model and Local folder location
 
.NOTES
    PBIX should be downloaded in the selected folder and proper naming of semantic model and workspaces need to be entered
#>


Install-Module -Name MicrosoftPowerBIMgmt -Scope CurrentUser -Force -AllowClobber
Install-Module -Name MicrosoftPowerBIMgmt.Workspaces
Install-Module -Name MicrosoftPowerBIMgmt.Reports


Write-Host "*****Script Execution Started******"
Login-PowerBI

$pbixFolderPath  = ""

#Logging in Text file
function Write-ErrorLog {
    param (
        [string]$Message,
        [string]$LogFile = "$pbixFolderPath\Logs.txt"
    )

    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $logEntry = "$timestamp - $Message"

    # Ensure directory exists
    $logDir = Split-Path $LogFile
    if (-not (Test-Path $logDir)) {
        New-Item -Path $logDir -ItemType Directory -Force | Out-Null
    }

    # Append log entry to the file
    Add-Content -Path $LogFile -Value $logEntry
}

# Get workspace by name
$workspaceName  = Read-Host "Enter your Target Shared Workspace name to upload reports "
###$workspaceName  = "ZTS_T2T_TEST_MIGRATION_LSS_UPLOAD" #"ZTS_T2T_TEST_MIGRATION_LSS"
$workspace = Get-PowerBIWorkspace -Name $workspaceName

#Verify if workspace exists
if ($null -eq $workspace) {
    Write-Error "Workspace '$workspaceName' not found."
    Write-ErrorLog -Message "Workspace '$workspaceName' not found."
}
else
{
    $pbixFolderPath  = Read-Host "Enter local folder to pick up pbix files from . E.g. C:\PowerBI\UploadReports"
    ###$pbixFolderPath="C:\PowerBI\DownloadedReports\ZTS_T2T_TEST_MIGRATION_LSS" #"C:\PowerBI\DownloadedReports\ZTS_T2T_TEST_MIGRATION_LSS"

    #Verify if folder location exists
    if (-not (Test-Path $pbixFolderPath )) 
    {
        Write-Host "Folder does not exists." $pbixFolderPath
        Write-ErrorLog -Message "Folder does not exists." $pbixFolderPath
    }
    else
    {
            #Verify if pbix files exists at folder location
            $filesInFolder=Get-ChildItem -Path $($pbixFolderPath) -Filter "*.pbix"
            $filesCount = $filesInFolder.Count

            if($filesCount = 0)
            {
                Write-Error "No PBIX files where found at the location " $pbixFolderPath
                Write-ErrorLog -Message "No PBIX files where found at the location " $pbixFolderPath
            }
            else
            { 
                $datasetName  = Read-Host "Enter Target semantic Model to connect the .pbix files"
                ###$datasetName="LSS-Expedition-Shipments-DS" #"LSS-Production-DS" LSS-Expedition-Shipments-DS , LSS-Production-DS
                $datasetId=$null


                 # List datasets in the workspace
                 $apiDtaasetUrl="/admin/datasets?%24filter=name%20eq%20'$datasetName'"
                 $apiDatasetContentResponse = Invoke-PowerBIRestMethod -Url $apiDtaasetUrl -Method GET -ContentType "application/json"
                 $dataset = ($apiDatasetContentResponse | ConvertFrom-Json).value | Select-Object *
                 #$dataset.Id


                 if( $dataset -ne $null -and $dataset -ne "")
                 {
                        $datasetId = $dataset.Id
                        #$datasetId

                                    foreach($reportFile in $filesInFolder)
                                    {
                                            $reportName=$reportFile.BaseName
                                            $reportDirectoryPath=$reportFile.FullName
                                            $reportNewReportId=""

                                            # Publish the PBIX file
                                            $uploadResponse = New-PowerBIReport -Path $reportDirectoryPath -Name $reportName -WorkspaceId $workspace.Id -ConflictAction CreateOrOverwrite

                                            # Output result
                                            if ($uploadResponse) 
                                            {

                                                $reportNewReportId=$uploadResponse.Id
                                                Write-Output "Successfully published '$($uploadResponse.Name)' to workspace '$workspaceName'."
                                                Write-ErrorLog -Message "Successfully published '$($uploadResponse.Name)' to workspace '$workspaceName'."
                
                                            }
                                            else
                                            {
                
                                                Write-Error "Failed to publish the PBIX file."
                                                Write-ErrorLog -Message "Failed to publish the PBIX file.'$($uploadResponse.Name)' to workspace '$workspaceName'."
                
                                            }
                

                                            try
                                            {
                                                
                                                $bindingResponse= Invoke-PowerBIRestMethod -Url "groups/$($workspace.Id)/reports/$($reportNewReportId)/Rebind" -Method Post -Body (@{
                                                    datasetId = "$($datasetId)"
                                                } | ConvertTo-Json -Depth 2)


                                                if($bindingResponse -eq "")
                                                {
                                                    Write-Host "Report '$($reportName)' was successfully binded to the semantic model $datasetName " 
                                                    Write-ErrorLog -Message "Report '$($reportName)' was successfully binded to the semantic model $datasetName " 

                                                    $datasetConnectedToUploadedReport = Get-PowerBIDataset -WorkspaceId $workspace.Id | Where-Object { $_.Name -eq $reportName }

                                                    if ($datasetConnectedToUploadedReport.Count -ne 0  -and $datasetConnectedToUploadedReport.Name -eq $reportName)
                                                    {
                                                         #Start-Sleep -Milliseconds 500  # Waits for half a second
                                                         $apiUrl="groups/$($workspace.Id)/datasets/$($datasetConnectedToUploadedReport.Id)"
                                                         $deletDatasetResponse = Invoke-PowerBIRestMethod -Url $apiUrl -Method DELETE -ContentType "application/json"
                                                         $deletDatasetJSON = ($deletDatasetResponse | ConvertFrom-Json).value | Select-Object *
                                     
                                                         if ($deletDatasetResponse -eq "") 
                                                         {
                                                            #Write-Host "Old Dataset deleted Successfully."
                                                            Write-ErrorLog -Message "Old Dataset deleted Successfully.$datasetName" 
                                                         }
                                                         else
                                                         {
                                                            #Write-Host "Error deleting old dataset." $datasetName 
                                                            Write-ErrorLog -Message "Error deleting old dataset. $datasetName .See logs file for more details." 
                                                            Write-ErrorLog -Message "Exception Message : $_"  
                                                         }
                                                    }

                                                }
                                                else
                                                { 
                            
                                                    Write-Host "Error binding Report $reportName to the semantic model $datasetName "
                                                    Write-ErrorLog -Message "Error binding Report $reportName to the semantic model $datasetName .See logs file for more details."
                                                    Write-ErrorLog -Message "Exception Message : $_"  
                                                }
                            
    
                                            }
                                            catch
                                            {
                                                Write-Host "Error binding Report $reportName to the semantic model $datasetName "
                                                Write-ErrorLog -Message "Error binding Report $reportName to the semantic model $datasetName. See logs file for more details."
                                                Write-ErrorLog -Message "Exception Message : $_"   
                                            }
                                        }
                         }
                         else
                         {
                                        Write-Host "Unable to find semantic model named : $datasetName . Make sure to provide correct Semantic Model Name"
                                        Write-ErrorLog -Message "Unable to find semantic model named : $datasetName"
                         }
                      
                            
                }
          }
}

Write-Host "*****Script Execution Ended******"

