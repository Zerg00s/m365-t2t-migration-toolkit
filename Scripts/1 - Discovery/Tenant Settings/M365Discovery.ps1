<#
=============================================================================================
Name:           M365Discovery.ps1
Description:    M365 Mailboxes, OneDrive, SharePoint, Teams, DL, Contacts, Guests, MFA,
                Public Folders, Security Groups, Unified Groups, SharePoint Libraries,
                Azure AD Devices, License Information, Calendar Permissions, ORCA & MCCA
=============================================================================================
#>

$ErrorActionPreference = "SilentlyContinue"
$ProgressPreference = "SilentlyContinue"

$scriptversion=""
$SCRIPT:CsvSheets=@()
$GLOBAL:scriptlocation="c:\scripts"
$GLOBAL:outputxlsx="OutputXLSX"
$GLOBAL:mbtotallines=1

#Limit Scope of Mailbox Report if necessary
$GLOBAL:mbresultsize="unlimited"
#$GLOBAL:mbresultsize=2

#Null out all the main variables
$Action=""
$spourl=""
$GLOBAL:tenantname=""
$usercredential=$Null

set-location $scriptlocation

#Setup Logging Function
$starttime = Get-Date -uformat '%Y-%m-%d_%H-%M-%S'
$GLOBAL:logfile = $scriptlocation + "\Logfile-M365Discovery-$($starttime).log"


function CheckPSModules {

    LogWrite "Checking Required PowerShell Modules" -ForegroundColor Green

    if ($null -eq (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
        LogWrite "EXO PowerShell Module Not Found" -ForegroundColor Yellow
        $install = Read-Host Do you want to install module? [Y] Yes [N] No 
        if($install -match "[yY]") 
            { 
            LogWrite "Installing EXO PowerShell module" -ForegroundColor Cyan
            Install-Module ExchangeOnlineManagement -Repository PSGallery -AllowClobber -Force
            } 
        } else {
            LogWrite "EXO PowerShell Module Found" -ForegroundColor Green
        }

    if ($null -eq (Get-Module -ListAvailable -Name MSOnline)) {
        LogWrite "MSOnline PowerShell Module Not Found" -ForegroundColor Yellow
        $install = Read-Host Do you want to install module? [Y] Yes [N] No 
        if($install -match "[yY]") 
            { 
            LogWrite "Installing MSOnline PowerShell module" -ForegroundColor Cyan
            Install-Module MSOnline -Repository PSGallery -AllowClobber -Force
            }
        } else {
            LogWrite "MSOnline PowerShell Module Found" -ForegroundColor Green
        }

        if ($null -eq (Get-Module -ListAvailable -Name AzureAD)) {
            LogWrite "AzureAD PowerShell Module Not Found" -ForegroundColor Yellow
            $install = Read-Host Do you want to install module? [Y] Yes [N] No 
            if($install -match "[yY]") 
                { 
                LogWrite "Installing AzureAD PowerShell module" -ForegroundColor Cyan
                Install-Module AzureAD -Repository PSGallery -AllowClobber -Force
                } 
        } else {
            LogWrite "AzureAD PowerShell Module Found" -ForegroundColor Green
        }

        if ($null -eq (Get-Module -ListAvailable -Name Microsoft.Online.SharePoint.PowerShell)) {
        LogWrite "SharePoint PowerShell Module Not Found" -ForegroundColor Yellow
        $install = Read-Host Do you want to install module? [Y] Yes [N] No 
        if($install -match "[yY]") 
            { 
            LogWrite "Installing SharePoint PowerShell module" -ForegroundColor Cyan
            Install-Module Microsoft.Online.SharePoint.PowerShell -Repository PSGallery -AllowClobber -Force
            } 
        } else {
            LogWrite "SharePoint PowerShell Module Found" -ForegroundColor Green
        }
        
        if ($null -eq (Get-Module -ListAvailable -Name MicrosoftTeams)) {
            LogWrite "Teams PowerShell Module Not Found" -ForegroundColor Yellow
            $install = Read-Host Do you want to install module? [Y] Yes [N] No 
            if($install -match "[yY]") 
                { 
                LogWrite "Installing Teams PowerShell module" -ForegroundColor Cyan
                Install-Module MicrosoftTeams -Repository PSGallery -AllowClobber -Force
                } 
            } else {
                LogWrite "Teams PowerShell Module Found" -ForegroundColor Green
            }
        
        if ($null -eq (Get-Module -ListAvailable -Name ORCA)) {
            LogWrite "ORCA Report Module Not Found - Only needed for ORCA Report (Optional)" -ForegroundColor Yellow
            $install = Read-Host Do you want to install module? [Y] Yes [N] No 
            if($install -match "[yY]") 
                { 
                LogWrite "Installing ORCA Report PowerShell module" -ForegroundColor Cyan
                Install-Module ORCA -Repository PSGallery -AllowClobber -Force
                } 
            } else {
                LogWrite "ORCA Report PowerShell Module Found" -ForegroundColor Green
            }
        
        if ($null -eq (Get-Module -ListAvailable -Name PNP.Powershell)) {
            LogWrite "PNP PowerShell Module Not Found" -ForegroundColor Yellow
            $install = Read-Host Do you want to install module? [Y] Yes [N] No 
            if($install -match "[yY]") 
                { 
                $installver = read-host Install Version 1.12 to be compatible with PowerShell 5? [Y] Yes [N] No
                if($installver -match "[yY]")
                    {
                    LogWrite "Installing PNP PowerShell module V1.12" -ForegroundColor Cyan
                    Install-Module PNP.PowerShell -RequiredVersion 1.12 -Repository PSGallery -AllowClobber -Force
                    } else {
                    LogWrite "Installing PNP PowerShell module - Current" -ForegroundColor Cyan
                    Install-Module PNP.PowerShell -Repository PSGallery -AllowClobber -Force
                    }
                }
            } else {
                LogWrite "PNP PowerShell Module Found" -ForegroundColor Green
            }
    
        if ($null -eq (Get-Module -ListAvailable -Name Microsoft.Graph)) {
            LogWrite "Microsoft Graph" -ForegroundColor Yellow
            $install = Read-Host Do you want to install module? [Y] Yes [N] No 
            if($install -match "[yY]") 
                { 
                LogWrite "Installing Microsoft Graph PowerShell module" -ForegroundColor Cyan
                Install-Module Microsoft.Graph -Repository PSGallery -AllowClobber -Force
                } 
            } else {
                LogWrite "Microsoft Graph PowerShell Module Found" -ForegroundColor Green
            }

        if ($null -eq (Get-Module -ListAvailable -Name MCCAPreview)) {
        LogWrite "MCCA Preview PowerShell Module Not Found - Only needed for MCCA Report (Optional)" -ForegroundColor Yellow
        $install = Read-Host Do you want to install module? [Y] Yes [N] No 
        if($install -match "[yY]") 
            { 
            LogWrite "Installing MCCA Preview PowerShell module" -ForegroundColor Cyan
            Install-Module MCCAPreview -Repository PSGallery -AllowClobber -Force
            }
        } else {
            LogWrite "MCCA Preview PowerShell Module Found" -ForegroundColor Green
        }





    LogWrite "`nModule Check Completed" -ForegroundColor Green
    
}

### Append to Log File
Function LogWrite {
    param
    (
        [Parameter(Mandatory=$true)]    [string]$Message,
        [Parameter(Mandatory=$false)]    [string]$ForegroundColor="White",
        [Parameter(Mandatory=$false)]    [string]$LogOnly
    )
    $lineItem = "[$(Get-Date -Format "dd-MMM-yyyy HH:mm:ss") | TenantName:$($tenantname) ] " + $Message
	Add-Content -Path $logFile -Value $lineItem
    
    if (!$LogOnly) {
        if ($ForegroundColor) {
            write-host $message -ForegroundColor $ForegroundColor
            } else {
            Write-Host $message
            }
        }
}

Function ConnectToM365EXO {
  <#
    .SYNOPSIS
        Connects to Microsoft 365 with EXO and MSOnline Module
  #>
  
    # Check if EXO is installed and connect if no connection exists
    if ($null -eq (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
        LogWrite "EXO PowerShell Module is required" -ForegroundColor Yellow
        $install = Read-Host Do you want to install module? [Y] Yes [N] No 
        if($install -match "[yY]") 
            { 
            LogWrite "Installing EXO PowerShell module" -ForegroundColor Cyan
            Install-Module ExchangeOnlineManagement -Repository PSGallery -AllowClobber -Force
            } 
            else
            {
	        Write-Error "Please install EXO PowerShell module."
            }
        }

    # Check if MSOnline is installed and connect if no connection exists
    if ($null -eq (Get-Module -ListAvailable -Name MSOnline)) {
        LogWrite "MSOnline PowerShell Module is required" -ForegroundColor Yellow
        $install = Read-Host Do you want to install module? [Y] Yes [N] No 
        if($install -match "[yY]") 
            { 
            LogWrite "Installing MSOnline PowerShell module" -ForegroundColor Cyan
            Install-Module MSOnline -Repository PSGallery -AllowClobber -Force
            } 
            else
            {
	        Write-Error "Error Connecting - Please check credentials and/or install MSOnline PowerShell module."
            }
        }

    if ($null -ne (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) 
    {
	    LogWrite "Connecting to Microsoft 365 with EXO Module" -ForegroundColor Yellow
        try { Connect-ExchangeOnline -Credential $UserCredential -ShowProgress:$true -showbanner:$false }
        catch {
            LogWrite "Error Connecting to EXO" -ForegroundColor Red
            LogWrite "Please Check Credentials and try again" -foregroundcolor Red
            break
            }
        LogWrite "Connected to EXO.." -ForegroundColor Green   
    }
    else {
      Write-Error "Please install EXO PowerShell module."
    }

    if ($null -ne (Get-Module -ListAvailable -Name MSOnline)) 
    {
	    LogWrite "Connecting to Microsoft 365 with MSOnline Module" -ForegroundColor Yellow
        connect-MsolService -Credential $UserCredential
        LogWrite "Connected to MSOnline.." -ForegroundColor Green   
    }
    else {
      Write-Error "Error Connecting - Please check credentials and/or install MSOnline PowerShell module."
    }
}

Function ConnectToM365EXOOnly {
  <#
    .SYNOPSIS
        Connects to Microsoft 365 with EXO Module
  #>
  
    # Check if EXO is installed and connect if no connection exists
    if ($null -eq (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
        LogWrite "EXO PowerShell Module is required" -ForegroundColor Yellow
        $install = Read-Host Do you want to install module? [Y] Yes [N] No 
        if($install -match "[yY]") 
            { 
            LogWrite "Installing EXO PowerShell module" -ForegroundColor Cyan
            Install-Module ExchangeOnlineManagement -Repository PSGallery -AllowClobber -Force
            } 
            else
            {
	        Write-Error "Please install EXO PowerShell module."
            }
        }

    if ($null -ne (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) 
    {
	    LogWrite "Connecting to Microsoft 365 with EXO Module" -ForegroundColor Yellow
        try { Connect-ExchangeOnline -Credential $UserCredential -ShowProgress:$true -showbanner:$false }
        catch {
            LogWrite "Error Connecting to EXO" -ForegroundColor Red
            LogWrite "Please Check Credentials and try again" -foregroundcolor Red
            break
            }
        LogWrite "Connected to EXO.." -ForegroundColor Green   
    }
    else {
      Write-Error "Please install EXO PowerShell module."
    }

}


Function ConnectToM365SPO {
  <#
    .SYNOPSIS
        Connects to SharePoint Online.
  #>
  
  LogWrite "Connecting to Share Point - $($spourl)"

    # Check if EXO is installed and connect if no connection exists
    if ($null -eq (Get-Module -ListAvailable -Name Microsoft.Online.SharePoint.PowerShell)) {
        LogWrite "PowerShell Module is required, do you want to install it?" -ForegroundColor Yellow
        $install = Read-Host Do you want to install module? [Y] Yes [N] No 
        if($install -match "[yY]") 
            { 
            LogWrite "Installing SharePoint PowerShell module" -ForegroundColor Cyan
            Install-Module Microsoft.Online.SharePoint.PowerShell -Repository PSGallery -AllowClobber -Force
            } 
            else
            {
	        Write-Error "Please check access/credentials and/or install SharePoint PowerShell module."
            }
        }


    if ($null -ne (Get-Module -ListAvailable -Name Microsoft.Online.SharePoint.PowerShell)) 
    {
	    LogWrite "Attempting Connect..."
        try { Connect-SPOService -Url $spourl }
        catch {
            LogWrite "Error Connecting to SharePoint Online" -ForegroundColor Red
            LogWrite "The Connection Names - $tenantname - $spourl - Are not valid" -foregroundcolor Red
            break
            }
        LogWrite "Connected ..." -ForegroundColor Green
    }
    else {
        Write-Error "Please check access/credentials and/or install SharePoint PowerShell module."
        }
    
    if ($null -eq (Get-Module -ListAvailable -Name PNP.Powershell)) {
            LogWrite "PNP PowerShell Module Not Found" -ForegroundColor Yellow
            $install = Read-Host Do you want to install module? [Y] Yes [N] No 
            if($install -match "[yY]") 
                { 
                $installver = read-host Install Version 1.12 to be compatible with PowerShell 5? [Y] Yes [N] No
                if($installver -match "[yY]")
                    {
                    LogWrite "Installing PNP PowerShell module V1.12" -ForegroundColor Cyan
                    Install-Module PNP.PowerShell -RequiredVersion 1.12 -Repository PSGallery -AllowClobber -Force
                    } else {
                    LogWrite "Installing PNP PowerShell module - Current" -ForegroundColor Cyan
                    Install-Module PNP.PowerShell -Repository PSGallery -AllowClobber -Force
                    }
                }
            } else {
                LogWrite "PNP PowerShell Module Found" -ForegroundColor Green
            }

}

Function ConnectToM365Teams {
  <#
    .SYNOPSIS
        Connects to Microsoft Teams
  #>
  
    # Check if EXO is installed and connect if no connection exists
    if ($null -eq (Get-Module -ListAvailable -Name MicrosoftTeams)) {
        LogWrite "Teams PowerShell Module is required, do you want to install it?" -ForegroundColor Yellow
        $install = Read-Host Do you want to install module? [Y] Yes [N] No 
        if($install -match "[yY]") 
            { 
            LogWrite "Installing Microsoft Teams PowerShell module" -ForegroundColor Cyan
            Install-Module MicrosoftTeams -Repository PSGallery -AllowClobber -Force
            } 
            else
            {
	        Write-Error "Please check access/credentials and/or install Microsoft Teams PowerShell module."
            }
        }


    if ($null -ne (Get-Module -ListAvailable -Name MicrosoftTeams)) 
    {
	    LogWrite "Attempting Connect to Microsoft Teams..."
        try { Connect-MicrosoftTeams  }
        catch {
            LogWrite "Error Connecting to Teams" -ForegroundColor Red
            LogWrite "Please Check Credentials - Or Leave Blank for MFA responses" -foregroundcolor Red
            break
        }
            LogWrite "Connected ..." -ForegroundColor Green
    }
    else {
        Write-Error "Please check access/credentials and/or install Microsoft Teams PowerShell module."
        }
}

Function ConnectToM365AzureAD {
  <#
    .SYNOPSIS
        Connects to Azure AD
  #>
  
    # Check if Azure AD is installed and connect if no connection exists
    if ($null -eq (Get-Module -ListAvailable -Name AzureAD)) {
        LogWrite "Azure AD PowerShell Module is required" -ForegroundColor Yellow
        $install = Read-Host Do you want to install module? [Y] Yes [N] No 
        if($install -match "[yY]") 
            { 
            LogWrite "Installing Azure AD PowerShell module" -ForegroundColor Cyan
            Install-Module AzureAD -Repository PSGallery -AllowClobber -Force
            } 
            else
            {
	        Write-Error "Please install Azure AD PowerShell module."
            }
        }

    
    if ($null -ne (Get-Module -ListAvailable -Name AzureAD)) 
    {
	    LogWrite "Connecting to Azure AD" -ForegroundColor Yellow
        
        try { Connect-AzureAD }
        catch {
            LogWrite "Error Connecting to Azure AD" -ForegroundColor Red
            LogWrite "Please Check Credentials and try again" -foregroundcolor Red
            break
        }
            LogWrite "Connected to Azure AD.." -ForegroundColor Green   
    }
    else {
      Write-Error "Please install Azure AD PowerShell module."
    }

}

Function ConnecttoMsGraph {

    if ($null -eq (Get-Module -ListAvailable -Name Microsoft.Graph)) {
        LogWrite "Microsoft Graph PowerShell Module is required" -ForegroundColor Yellow
        $install = Read-Host Do you want to install module? [Y] Yes [N] No 
        if($install -match "[yY]") 
            { 
            LogWrite "Installing Microsoft Graph PowerShell module" -ForegroundColor Cyan
            Install-Module Microsoft.Graph -Repository PSGallery -AllowClobber -Force
            } 
            else
            {
	        Write-Error "Please install Microsoft Graph PowerShell module."
            }
        }
    
    if ($null -ne (Get-Module -ListAvailable -Name Microsoft.Graph)) 
    {
	    LogWrite "Connecting to MS Graph" -ForegroundColor Yellow
        
        try { Connect-MgGraph -Scopes "Directory.Read.All,BitLockerKey.Read.All"  }
        catch {
            LogWrite "Error Connecting to Microsoft Graph" -ForegroundColor Red
            break
        }
            LogWrite "Connected to Microsoft Graph" -ForegroundColor Green   
    }
    else {
      Write-Error "Please install Microsoft Graph PowerShell module."
    }

}


function ConvertDelegates () {

    Param
    (
        [Parameter(Mandatory = $true)] $delegates,
        [Parameter(Mandatory = $false)] [string] $skip = "skip"
    )

			# Check if delegates are not null
			if ($delegates) {
				# Skip the header line
				    if ($skip -eq "skip") {
                    $delegates = $delegates | Select-Object -Skip 1
                    }

				# Define delegatesSmtp list
				$delegatesSmtp = New-Object System.Collections.Generic.List[string]
			
				# Iterate through the list of delegates to get smtp of each delegate
				foreach ($delegate in $delegates) {
					# Get smtp for the specified delegate
					if ($onprem -eq "No") {
                        $delegateSmtp = Get-ExoMailbox $delegate | Select-Object PrimarySmtpAddress
                        } else {
                        $delegateSmtp = Get-Mailbox $delegate | Select-Object PrimarySmtpAddress
                        }

					# Check mailbox is not null
					if ($delegateSmtp)
					{
						$delegateSmtpStr = [string]$delegateSmtp.PrimarySmtpAddress
						if (-Not $delegateSmtpStr.Contains(",")) {
							# Add smtp to the list
							$delegatesSmtp.Add($delegateSmtpStr)
						} 
					}
				}
            
				# Concatenate all the delegates with | delimiter
				$ConvertDelegates = $delegatesSmtp -Join '|'
                return $ConvertDelegates
        }
    }

Function MailboxReport() {
    
    Param
    (
        [Parameter(Mandatory = $false)] [string]$onedrive = "ODYes",
        [Parameter(Mandatory = $false)] [string]$onprem = "No"
    )

LogWrite "------------------------------------------" -ForegroundColor Yellow

#Set output file 
if ($onedrive -eq "ODYes") {
    $CSVfile=".\$($tenantname)-MailboxOneDriveReport_$($starttime).csv"
    } else {
    $CSVfile=".\$($tenantname)-MailboxReport_$($starttime).csv"
    }

$CSVfile2=".\$($tenantname)-CalendarPermissions_$($starttime).csv"

LogWrite "Retrieving Mailboxes"
if ($onprem -eq "No") {
    $AllMailbox = Get-exomailbox -resultsize $mbresultsize -Filter {Alias -notlike "DiscoverySearchMailbox*"} -propertysets all
    } else {
    $AllMailbox = Get-mailbox -resultsize $mbresultsize -Filter {Alias -notlike "DiscoverySearchMailbox*"}
    }

#Option for scoped mailboxes - Example of update
#$AllMailbox = Get-exomailbox -resultsize unlimited -Filter { ( Alias -notlike "DiscoverySearchMailbox*" ) -and ( emailAddresses -like "*@FILTERED.EDU" ) } -propertysets minimum,statisticsseed
#$Stats = get-exomailbox -resultsize unlimited -Filter { ( Alias -notlike "DiscoverySearchMailbox*" ) -and ( emailAddresses -like "*@FILTERED.EDU" ) } | get-exomailboxstatistics -PropertySets all | select itemcount,deleteditemcount,LastLogonTime,LastUserActionTime,@{name="TotalItemSizeMB"; expression={[math]::Round(($_.TotalItemSize.ToString().Split("(")[1].Split(" ")[0].Replace(",","")/1MB),2)}},@{name="TotalDeletedItemSizeMB"; expression={[math]::Round(($_.TotalDeletedItemSize.ToString().Split("(")[1].Split(" ")[0].Replace(",","")/1MB),2)}},displayname,mailboxguid

$mbxcount = $AllMailbox.count
$global:mbtotallines = $mbxcount
LogWrite "Found $mbxcount Mailboxes"
$mbxprocess = 1
$output = @()
$outputcalendarpermissions = @()

Foreach($mbx in $AllMailbox) {

Write-Progress -Activity "Report in Progress" -Status "Processing $mbxprocess of $mbxcount – $($mbx.displayname)" -percentcomplete ($mbxprocess/$mbxcount*100)

    $userObj = New-Object PSObject
    
    if ($onprem -eq "No") {
        $Stats = get-exomailboxstatistics -identity $mbx.primarysmtpaddress -PropertySets All | Select-Object legacydn,databasename,servername,itemcount,deleteditemcount,LastLogonTime,LastUserActionTime,@{name="TotalItemSizeMB"; expression={[math]::Round(($_.TotalItemSize.ToString().Split("(")[1].Split(" ")[0].Replace(",","")/1MB),2)}},@{name="TotalDeletedItemSizeMB"; expression={[math]::Round(($_.TotalDeletedItemSize.ToString().Split("(")[1].Split(" ")[0].Replace(",","")/1MB),2)}},displayname,mailboxguid
        } else {
        $Stats = get-mailboxstatistics -identity $mbx.alias  | Select-Object legacydn,database,servername,itemcount,deleteditemcount,LastLogonTime,LastUserActionTime,@{name="TotalItemSizeMB"; expression={[math]::Round(($_.TotalItemSize.ToString().Split("(")[1].Split(" ")[0].Replace(",","")/1MB),2)}},@{name="TotalDeletedItemSizeMB"; expression={[math]::Round(($_.TotalDeletedItemSize.ToString().Split("(")[1].Split(" ")[0].Replace(",","")/1MB),2)}},displayname,mailboxguid
        }

    #Get AD or Azure AD Attributes
    if ($onprem -eq "No") {
        $adinfo = ""
        $adinfo = get-azureaduser -objectid $mbx.primarysmtpaddress
        } else {
        $adinfo = ""
        $adinfo = get-aduser $mbx.alias -properties *
        }
    
    LogWrite "Found Mailbox $($mbx.primarysmtpaddress))" -logonly $true
    write-host "Processing $mbxprocess of $mbxcount – $($mbx.displayname)"
    
    $userObj | Add-Member NoteProperty -Name "Display Name" -Value $mbx.DisplayName
    $userObj | Add-Member NoteProperty -Name "PrimarySMTPAddress" -Value $mbx.PrimarySmtpAddress
    $userObj | Add-Member NoteProperty -Name "UserPrincipalName" -Value $mbx.UserPrincipalName
    $userObj | Add-Member NoteProperty -Name "Alias" -Value $Mbx.Alias
    $userObj | Add-Member NoteProperty -Name "RecipientType" -Value $Mbx.RecipientTypeDetails
    $userObj | Add-Member NoteProperty -Name "Exchange GUID" -Value $Mbx.ExchangeGuid
    $userObj | Add-Member NoteProperty -Name "Department" -Value $adinfo.department
    
    if ($onprem -eq "No") {
        $userObj | Add-Member NoteProperty -Name "Office" -Value $adinfo.PhysicalDeliveryOfficeName
        $userObj | Add-Member NoteProperty -Name "Title" -Value $adinfo.jobtitle
        } else {
        $userObj | Add-Member NoteProperty -Name "Office" -Value $adinfo.office
        $userObj | Add-Member NoteProperty -Name "Title" -Value $adinfo.title
        $userObj | Add-Member NoteProperty -Name "Manager" -Value $adinfo.manager
        }

    # Get the organizatinal unit
	$organizationalUnit = $mbx.OrganizationalUnit

	# Remove the domain name in the organizational unit
	if ($organizationalUnit -and $organizationalUnit.IndexOf("/") -ge 0) {
		$organizationalUnit = [string]$organizationalUnit.Substring(($organizationalUnit.IndexOf("/") + 1))
	}

	# Add the organizational unit
	$userObj | Add-Member NoteProperty -Name "OrganizationalUnit" -Value $organizationalUnit.replace(",","|") -Force
	$userObj | Add-Member NoteProperty -Name "BatchName" -Value ""
    
    #Grab the Server/Database properties if On Premises
    if ($onprem -eq "Yes") {
        $userObj | Add-Member NoteProperty -Name "Database" -Value $Stats.Database
        $userObj | Add-Member NoteProperty -Name "ServerName" -Value $Stats.ServerName
        }

    $userObj | Add-Member NoteProperty -Name "TotalItemSize (MB)" -Value $Stats.TotalItemSizeMB
    $userObj | Add-Member NoteProperty -Name "ItemCount" -Value $Stats.ItemCount
    $userObj | Add-Member NoteProperty -Name "DeletedItemCount" -Value $Stats.DeletedItemCount
    $userObj | Add-Member NoteProperty -Name "TotalDeletedItemSizeMB" -Value $Stats.TotalDeletedItemSizeMB
    $userObj | Add-Member NoteProperty -Name "LastLogonTime" -Value $stats.LastLogonTime
    $userObj | Add-Member NoteProperty -Name "LastUserActionTime" -Value $stats.LastUserActionTime

    if ($onprem -eq "No") {
        $inbox = Get-exoMailboxFolderStatistics -identity $mbx.userprincipalname -folderscope Inbox | Select-Object folderpath,@{name="TotalInboxSizeMB"; expression={[math]::Round(($_.foldersize.ToString().Split("(")[1].Split(" ")[0].Replace(",","")/1MB),2)}},itemsinfolder
        $contacts = Get-exoMailboxFolderStatistics -identity $mbx.userprincipalname -folderscope Contacts | Select-Object folderpath,itemsinfolder
        $calendar = Get-exoMailboxFolderStatistics -identity $mbx.userprincipalname -folderscope Calendar 
        $tasks = Get-exoMailboxFolderStatistics -identity $mbx.userprincipalname -folderscope Tasks | Select-Object folderpath,itemsinfolder
        } else {
        $inbox = Get-MailboxFolderStatistics -identity $mbx.userprincipalname -folderscope Inbox | Select-Object folderpath,@{name="TotalInboxSizeMB"; expression={[math]::Round(($_.foldersize.ToString().Split("(")[1].Split(" ")[0].Replace(",","")/1MB),2)}},itemsinfolder
        $contacts = Get-MailboxFolderStatistics -identity $mbx.userprincipalname -folderscope Contacts | Select-Object folderpath,itemsinfolder
        $calendar = Get-MailboxFolderStatistics -identity $mbx.userprincipalname -folderscope Calendar
        $tasks = Get-MailboxFolderStatistics -identity $mbx.userprincipalname -folderscope Tasks | Select-Object folderpath,itemsinfolder
        }

    foreach ( $inboxitem in $inbox) {
        if ($inboxitem.folderpath -eq "/Inbox") {
            $userObj | Add-Member NoteProperty -Name "Inbox Item Size MB" -value $inboxitem.totalinboxsizemb
            $userObj | Add-Member NoteProperty -Name "Inbox Item Count" -value $inboxitem.itemsinfolder
            }
        }

    foreach ( $contact in $contacts) {
        if ($contact.folderpath -eq "/Contacts") {
            $userObj | Add-Member NoteProperty -Name "Inbox Item Size MB" -value $inboxitem.totalinboxsizemb
            $userObj | Add-Member NoteProperty -Name "Contact Count" -value $contact.ItemsInFolder
            }
        }

    foreach ( $calitem in $calendar) {
        if ($calitem.folderpath -eq "/Calendar") {
            $userObj | Add-Member NoteProperty -Name "Calendar Item Count" -value $calitem.ItemsInFolder
            }
        }

    $tasks = Get-MailboxFolderStatistics -identity $mbx.userprincipalname -folderscope Tasks | Select-Object folderpath,itemsinfolder
    foreach ( $task in $tasks) {
        if ($task.folderpath -eq "/Tasks") {
            $userObj | Add-Member NoteProperty -Name "Task Item Count" -value $task.ItemsInFolder
            }
        }

    #Get OneDrive statistics for this user
    if ($OneDrive -eq "ODYes") {
    LogWrite "Collecting OneDrive Information for $($mbx.identity) " -LogOnly $true
    $onedrivestat = Get-SPOSite -IncludePersonalSite $true -Limit all -Filter "Owner -like '$($mbx.UserPrincipalName)'"
        if($onedrivestat) {
            LogWrite "Found OneDrive URL for $($mbx.userprincipalname) - $($onedrivestat.url)" -LogOnly $true
            $userObj | Add-Member NoteProperty -Name "OneDrive Status" -Value $onedrivestat.status
            $userObj | Add-Member NoteProperty -Name "OneDrive StorageUsed(MB)" -Value $onedrivestat.storageusagecurrent
            $userObj | Add-Member NoteProperty -Name "OneDrive StorageQuota(MB)" -Value $onedrivestat.storagequota
            $userObj | Add-Member NoteProperty -Name "OneDrive URL" -Value $onedrivestat.url
            $userObj | Add-Member NoteProperty -Name "OneDrive Modified Date" -value $onedrivestat.LastContentModifiedDate
        } else {
            $userObj | Add-Member NoteProperty -Name "OneDrive Status" -Value ""
            $userObj | Add-Member NoteProperty -Name "OneDrive StorageUsed(MB)" -Value ""
            $userObj | Add-Member NoteProperty -Name "OneDrive StorageQuota(MB)" -Value ""
            $userObj | Add-Member NoteProperty -Name "OneDrive URL" -Value ""
            $userObj | Add-Member NoteProperty -Name "OneDrive Modified Date" -value ""
        }
    LogWrite "Finished Collecting OneDrive Information for $($mbx.identity) " -LogOnly $true
    
    }
    
    #Collect the Forwarding Address if exists
    $userobj | Add-Member NoteProperty -Name "ForwardingAddress" -value $mbx.forwardingsmtpaddress

    LogWrite "Collecting Delegate Information for $($mbx.identity) " -LogOnly $true
		# Get Full Access delegates information for the specified mailbox
	     if ($onprem -eq "No") {
            $delegates = Get-exoMailboxPermission $mbx.Identity | Where-Object {$_.User.ToString() -ne "NT AUTHORITY\SELF" -and $_.IsInherited -eq $false} | Select-Object User | ConvertTo-Csv -NoTypeInformation | ForEach-Object {$_ -replace '"',''} | Select-Object -Skip 1 | Get-User | Select-Object Identity | ConvertTo-Csv -NoTypeInformation | ForEach-Object {$_ -replace '"',''}
            } else {
            $delegates = Get-MailboxPermission $mbx.Identity | Where-Object {$_.User.ToString() -ne "NT AUTHORITY\SELF" -and $_.IsInherited -eq $false} | Select-Object User | ConvertTo-Csv -NoTypeInformation | ForEach-Object {$_ -replace '"',''} | Select-Object -Skip 1 | Get-User | Select-Object Identity | ConvertTo-Csv -NoTypeInformation | ForEach-Object {$_ -replace '"',''}
            }
		if ($delegates) { $delegatesSmtpString = ConvertDelegates $delegates } else { $delegatesSmtpString=$null }
        
        # Add the Delegates property if exists
            if ($delegatesSmtpString) {
			$userObj | Add-Member NoteProperty -Name "Full Access - Delegates" -Value $delegatesSmtpString -force
			    LogWrite "Found Full Access Delegates for $($mbx.identity) - $($delegatesSmtpString)" -LogOnly $True
                } else {
				# Add the Delegates property
				$userObj | Add-Member NoteProperty -Name "Full Access - Delegates" -Value "" -force
			}

        # Get Send As delegates information for the specified mailbox
        $delegates = Get-RecipientPermission $mbx.Identity | Where-Object {$_.AccessRights -like 'SendAs*' -and $_.IsInherited -eq $false -and $_.Trustee.ToString() -ne "NT AUTHORITY\SELF"   } | Select-Object Trustee | ConvertTo-Csv -NoTypeInformation | ForEach-Object {$_ -replace '"',''} | Select-Object -Skip 1 | Get-User | Select-Object Identity | ConvertTo-Csv -NoTypeInformation | ForEach-Object {$_ -replace '"',''}
		if ($delegates) { $delegatesSmtpString = ConvertDelegates $delegates } else { $delegatesSmtpString=$null }
        
        # Add the Delegates property if exists
            if ($delegatesSmtpString) {
			$userObj | Add-Member NoteProperty -Name "Send As - Delegates" -Value $delegatesSmtpString -force
			    LogWrite "Found Send As Delegates for $($mbx.identity) - $($delegatesSmtpString)" -LogOnly $True
                } else {
				# Add the Delegates property
				$userObj | Add-Member NoteProperty -Name "Send As - Delegates" -Value "" -force
			}

        # Get Send On Behalf Of delegates information for the specified mailbox
        if ($onprem -eq "No") {
            $delegates = Get-exoMailbox -Identity $mbx.Identity | Select-Object -expandproperty GrantSendOnBehalfTo
            } else {
            $delegates = Get-Mailbox -Identity $mbx.Identity | Select-Object -expandproperty GrantSendOnBehalfTo
            }

		if ($delegates) { $delegatesSmtpString = ConvertDelegates $delegates "noskip" } else { $delegatesSmtpString=$null }
        
        # Add the Delegates property if exists
            if ($delegatesSmtpString) {
			$userObj | Add-Member NoteProperty -Name "Send On Behalf Of - Delegates" -Value $delegatesSmtpString -force
			    LogWrite "Found Send On Behalf Of for $($mbx.identity) - $($delegatesSmtpString)" -LogOnly $True
                } else {
				# Add the Delegates property
				$userObj | Add-Member NoteProperty -Name "Send On Behalf Of - Delegates" -Value "" -force
			}

    LogWrite "Finished - Collecting Delegate Information for $($mbx.identity) " -LogOnly $true
	
    #Get All Email Addresses
    $emailaddresses = $mbx.EmailAddresses
    # Define email address list
    $emailaddresslist = New-Object System.Collections.Generic.List[string]
    foreach($email in $emailaddresses) {
        $emailaddresslist.Add($email)
        }
    # Concatenate all the email address with | delimiter
	$emailaddressfinal = $emailaddresslist -Join '|'
    # Add the email addresses property
	$userObj | Add-Member NoteProperty -Name "All Email Addresses" -Value $emailaddressfinal -force

    #Only required for Exchange Online
    if ($onprem -eq "No") {

        #Get licenses assigned to mailboxes 
        $User=(Get-MsolUser -UserPrincipalName $mbx.UserPrincipalName) 
        $Licenses=$User.Licenses.AccountSkuId 
        $AssignedLicense="" 
        $Count=0

        #Convert license plan to friendly name 
        foreach($License in $Licenses) 
            {  
            $Count++
            $LicenseItem= $License -Split ":" | Select-Object -Last 1  
            $EasyName=$FriendlyNameHash[$LicenseItem]  
            if(!($EasyName))  
                {$NamePrint=$LicenseItem}  
            else  
                {$NamePrint=$EasyName} 
            $AssignedLicense=$AssignedLicense+$NamePrint
            if($count -lt $licenses.count)
                {
                $AssignedLicense=$AssignedLicense+","
                }
            } 
        if($Licenses.count -eq 0) { $AssignedLicense="No License Assigned" }  

        # Add the Licenses property
		$userObj | Add-Member NoteProperty -Name "M365 Licenses" -Value $AssignedLicense -force

        #Get roles assigned to user
        $RolesAssigned = "" 
        $Roles=(Get-MsolUserRole -UserPrincipalName $mbx.UserPrincipalName).Name 
         if($Roles.count -eq 0) {
            $RolesAssigned="No roles"
            }
            else
            {
                foreach($Role in $Roles) 
                    { 
                    $RolesAssigned=$RolesAssigned+$Role 
                    if($Roles.indexof($role) -lt (($Roles.count)-1)) 
                        { 
                        $RolesAssigned=$RolesAssigned+"," 
                        } 
                       } 
            } 
        
        # Add the Roles property
		$userObj | Add-Member NoteProperty -Name "Roles" -Value $RolesAssigned -force
    }
	
    $userObj | Add-Member NoteProperty -Name "Legacy Exchange DN" -Value $stats.LegacyDN

    #Look for Calendar Permissions and Export a separate CSV file
    $CalendarFolders=@()
    
    ForEach($LiveCalendarFolder in $Calendar) 
        {
        if (($LiveCalendarFolder.FolderType) -eq "Calendar") 
            { $CurrCalendarFolder = $mbx.userprincipalname + ":\Calendar" }
            else 
            { $CurrCalendarFolder = $mbx.userprincipalname + ":\Calendar\" + $LiveCalendarFolder.Name }
            $CalendarFolders += $CurrCalendarFolder

        }
        foreach($CalendarFolder in $CalendarFolders)
            {
            Get-MailboxFolderPermission -Identity $CalendarFolder | ForEach-Object {
                $userCalObj = New-Object PSObject
                $CurrCalendarData=$_
                $Identity = $mbx.identity
    
                $SharedToMB=$CurrCalendarData.User.DisplayName
                if ($SharedToMB.StartsWith("ExchangePublishedUser.")) 
                    {
                    $AllowedUser = $SharedToMB -replace ("ExchangePublishedUser.", "")      
                    $UserType = "External/Unauthorized"
                    $SharedtoMBSMTP=$AllowedUser
                }
                    else 
                    {
                    $AllowedUser = $SharedToMB
                    $UserType = "Member"
                    $SharedtoMBSMTP=$CurrCalendarData.User.RecipientPrincipal.PrimarySmtpAddress
                    }
                
                $AccessRights = $CurrCalendarData.AccessRights -join ","
                
                if ($Empty -ne ($CurrCalendarData.SharingPermissionFlags)) 
                    { $PermissionFlag = $CurrCalendarData.SharingPermissionFlags -join "," }
                else
                    { $PermissionFlag = "-" }
                
                $userCalObj | Add-Member NoteProperty -Name "Identity" -Value $Identity
                $userCalObj | Add-Member NoteProperty -Name "User Principal Name" -Value $mbx.userprincipalname
                $userCalObj | Add-Member NoteProperty -Name "Mailbox Type" -Value $Mbx.RecipientTypeDetails
                $userCalObj | Add-Member NoteProperty -Name "Calendar Name" -Value $CalendarFolder
                $userCalObj | Add-Member NoteProperty -Name "Allowed User" -Value $AllowedUser
                $userCalObj | Add-Member NoteProperty -Name "Allowed User (SMTP)" -Value $SharedtoMBSMTP
                $userCalObj | Add-Member NoteProperty -Name "User Type" -Value $UserType
                $userCalObj | Add-Member NoteProperty -Name "Access Rights" -Value $AccessRights
                $userCalObj | Add-Member NoteProperty -Name "Sharing Permission Flags" -Value $PermissionFlag

                LogWrite "$($userCalObj)" -ForegroundColor Yellow -LogOnly $true
                $outputcalendarpermissions += $userCalObj

                }

            }

    LogWrite "$($userObj)" -ForegroundColor Yellow -LogOnly $true
    $output += $userObj
    
    $mbxprocess ++
    
    }

Write-Progress -Activity "Report in Progress" -Status "Completed" -percentcomplete 100 -Completed

$output |export-csv -Path $CSVfile -NoTypeInformation
(Get-Content $CSVFile) -replace '(?m)"([^,]*?)"(?=,|$)', '$1' | Set-Content $CSVFile

$outputcalendarpermissions |export-csv -Path $CSVfile2 -NoTypeInformation
(Get-Content $CSVFile2) -replace '(?m)"([^,]*?)"(?=,|$)', '$1' | Set-Content $CSVFile2


#Capture the CSV File for Excel Outout
$csvObj = New-Object PSObject
$csvobj | Add-Member NoteProperty -Name "CSVFileName" -Value $CSVfile2
$csvobj | Add-Member NoteProperty -Name "SheetName" -Value "Calendar Permissions"
$SCRIPT:csvsheets += $csvobj

$csvObj = New-Object PSObject
$csvobj | Add-Member NoteProperty -Name "CSVFileName" -Value $CSVfile
$csvobj | Add-Member NoteProperty -Name "SheetName" -Value "Mailboxes"
$SCRIPT:csvsheets += $csvobj

LogWrite "Data Collected and stored in CSV"
LogWrite $CSVfile

}

Function OneDriveReport {

#Set output file 
$CSVfile=".\$($tenantname)-OneDriveReport_$($starttime).csv"

$sitelist = Get-SPOSite -IncludePersonalSite $true -Limit all -Filter "Url -like '-my.sharepoint.com/personal/'" | Select-Object -ExpandProperty Url

$sitecount = $sitelist.count
$siteprocess = 1
$output = @()

LogWrite "Found $sitecount OneDrive Locations"

Foreach($od in $sitelist) {

Write-Progress -Activity "Report in Progress" -Status "Processing $siteprocess of $sitecount – $($od)" -percentcomplete ($siteprocess/$sitecount*100)

    $userObj = New-Object PSObject

    $stats = Get-SPOSite -Identity $od

    $userObj | Add-Member NoteProperty -Name "Title" -Value $Stats.title
    $userObj | Add-Member NoteProperty -Name "Owner" -Value $Stats.owner
    $userObj | Add-Member NoteProperty -Name "Status" -Value $Stats.status
    $userObj | Add-Member NoteProperty -Name "StorageUsed(MB)" -Value $Stats.storageusagecurrent
    $userObj | Add-Member NoteProperty -Name "StorageQuota(MB)" -Value $Stats.storagequota
    $userObj | Add-Member NoteProperty -Name "URL" -Value $Stats.url
    $userObj | Add-Member NoteProperty -Name "OneDrive Modified Date" -value $Stats.LastContentModifiedDate

    write-host "Processing OD Location ($siteprocess of $sitecount): $($stats.title) - $($stats.owner) - $($stats.storageusagecurrent)"

    $output += $userObj
    $siteprocess ++
}

Write-Progress -Activity "Report in Progress" -Status "Completed" -percentcomplete 100 -Completed

$output |export-csv -Path $CSVfile -NoTypeInformation

(Get-Content $CSVFile) -replace '(?m)"([^,]*?)"(?=,|$)', '$1' | Set-Content $CSVFile

#Capture the CSV File for Excel Outout
$csvObj = New-Object PSObject
$csvobj | Add-Member NoteProperty -Name "CSVFileName" -Value $CSVfile
$csvobj | Add-Member NoteProperty -Name "SheetName" -Value "OneDrive"
$SCRIPT:csvsheets += $csvobj
LogWrite "Data Collected and stored in CSV"
LogWrite $CSVfile

}

Function SharePointReport {

#Set output file 
$CSVfile=".\$($tenantname)-SharePointReport_$($starttime).csv"
$CSVfile2=".\$($tenantname)-SharePointReportPermissions_$($starttime).csv"

$sitelist = Get-SPOSite -Limit All | Select-Object -ExpandProperty Url

$sitecount = $sitelist.count
$siteprocess = 1
$output = @()
$output2 = @()

LogWrite "Found $sitecount SharePoint Site Collections"

Foreach($site in $sitelist) {

Write-Progress -Activity "Report in Progress" -Status "Processing $siteprocess of $sitecount – $($site)" -percentcomplete ($siteprocess/$sitecount*100)

    LogWrite "Processing Site : $($site)" -ForegroundColor Green

        $userObj = New-Object PSObject

    $stats = Get-SPOSite -detailed -Identity $site

    $last = get-pnpweb -includes lastitemusermodifieddate -connection $permconnection

    $userObj | Add-Member NoteProperty -Name "Title" -Value $Stats.title
    $userObj | Add-Member NoteProperty -Name "Owner" -Value $Stats.owner
    $userObj | Add-Member NoteProperty -Name "Status" -Value $Stats.status
    $userObj | Add-Member NoteProperty -Name "StorageUsed(MB)" -Value $Stats.storageusagecurrent
    $userObj | Add-Member NoteProperty -Name "StorageQuota(MB)" -Value $Stats.storagequota
    $userObj | Add-Member NoteProperty -Name "URL" -Value $Stats.url
    $userobj | Add-Member NoteProperty -Name "Last Item User Modified" -value $last.lastitemusermodifieddate
    $userObj | Add-Member NoteProperty -Name "Last Content Modified" -Value $Stats.LastContentModifiedDate
    $userObj | Add-Member NoteProperty -Name "Teams Connected" -Value $Stats.isteamsconnected.ToString()
    $userObj | Add-Member NoteProperty -Name "Teams Channel Connected" -Value $Stats.isteamschannelconnected.ToString()

    $output += $userObj

    
    $permconnection = Connect-PnPOnline -url $site -Interactive
    $roleassignments = Get-PnPWeb -Includes RoleAssignments -connection $permconnection
    foreach($ra in $roleassignments.RoleAssignments) {
       
        $member = $ra.Member
        $loginName = get-pnpproperty -ClientObject $member -Property LoginName
        $rolebindings = get-pnpproperty -ClientObject $ra -Property RoleDefinitionBindings,Member
        
        $PermissionType = $ra.Member.PrincipalType
       
        If($PermissionType -eq "SharePointGroup")
        {
            $GroupMembers = Get-PnPGroupMember -Identity $ra.Member.LoginName
            
            foreach ($groupuser in $GroupMembers) {

                #write-host $groupuser.title $groupuser.loginname $groupuser.principaltype $PermissionType $PermissionLevels $($ra.Member.LoginName)
                $loginnameext = $groupuser.loginname.Split("|")

                $userObj2 = New-Object PSObject

                $userObj2 | Add-Member NoteProperty -Name "Title" -Value $Stats.title
                $userObj2 | Add-Member NoteProperty -Name "Owner" -Value $Stats.owner
                $userObj2 | Add-Member NoteProperty -Name "Status" -Value $Stats.status
                $userObj2 | Add-Member NoteProperty -Name "URL" -Value $Stats.url
                $userObj2 | Add-Member NoteProperty -Name "Last Content Modified" -Value $Stats.LastContentModifiedDate
                $userObj2 | Add-Member NoteProperty -Name "Teams Connected" -Value $Stats.isteamsconnected.ToString()
                $userObj2 | Add-Member NoteProperty -Name "Teams Channel Connected" -Value $Stats.isteamschannelconnected.ToString()
                $userObj2 | Add-Member NoteProperty -Name "Full Permission Name" -Value $loginName
                $userObj2 | Add-Member NoteProperty -Name "Access Type" -Value $ra.RoleDefinitionBindings[0].Name
                $userObj2 | Add-Member NoteProperty -Name "Access Provided By" -Value $ra.Member.PrincipalType
                $userObj2 | Add-Member NoteProperty -Name "Name" -Value $groupuser.title
                $userObj2 | Add-Member NoteProperty -Name "Login ID / GUID" -Value $loginnameext[2]
                $userObj2 | Add-Member NoteProperty -Name "Principal Type" -Value $groupuser.PrincipalType
                $userObj2 | Add-Member NoteProperty -Name "Object Type" -Value $PermissionType
                    
                write-host "Permissions Found - $($stats.title) - $($stats.url) - $($loginName) - $($groupuser.title) $($ra.RoleDefinitionBindings[0].Name)"
            
                $output2 += $userObj2
            }
        } else {
                $userObj2 = New-Object PSObject

                $loginnameext = $loginname.Split("|")
                $userObj2 | Add-Member NoteProperty -Name "Title" -Value $Stats.title
                $userObj2 | Add-Member NoteProperty -Name "Owner" -Value $Stats.owner
                $userObj2 | Add-Member NoteProperty -Name "Status" -Value $Stats.status
                $userObj2 | Add-Member NoteProperty -Name "URL" -Value $Stats.url
                $userObj2 | Add-Member NoteProperty -Name "Last Content Modified" -Value $Stats.LastContentModifiedDate
                $userObj2 | Add-Member NoteProperty -Name "Teams Connected" -Value $Stats.isteamsconnected.ToString()
                $userObj2 | Add-Member NoteProperty -Name "Teams Channel Connected" -Value $Stats.isteamschannelconnected.ToString()
                $userObj2 | Add-Member NoteProperty -Name "Full Permission Name" -Value $loginName
                $userObj2 | Add-Member NoteProperty -Name "Access Type" -Value $ra.RoleDefinitionBindings[0].Name
                $userObj2 | Add-Member NoteProperty -Name "Access Provided By" -Value $ra.Member.PrincipalType
                $userObj2 | Add-Member NoteProperty -Name "Name" -Value $ra.member.title
                $userObj2 | Add-Member NoteProperty -Name "Login ID / GUID" -Value $loginnameext[2]
                $userObj2 | Add-Member NoteProperty -Name "Principal Type" -Value $ra.member.PrincipalType
                $userObj2 | Add-Member NoteProperty -Name "Object Type" -Value $PermissionType
                    
                write-host "Permissions Found - $($stats.title) - $($stats.url) - $($loginNameext[2]) - $($groupuser.title) $($ra.RoleDefinitionBindings[0].Name)"

                $output2 += $userObj2
        }
    }





    $siteprocess ++

}
Write-Progress -Activity "Report in Progress" -Status "Completed" -percentcomplete 100 -Completed

$output |export-csv -Path $CSVfile -NoTypeInformation
(Get-Content $CSVFile) -replace '(?m)"([^,]*?)"(?=,|$)', '$1' | Set-Content $CSVFile

$output2 |export-csv -Path $CSVfile2 -NoTypeInformation
(Get-Content $CSVFile2) -replace '(?m)"([^,]*?)"(?=,|$)', '$1' | Set-Content $CSVFile2

#Capture the CSV File for Excel Outout
$csvObj = New-Object PSObject
$csvobj | Add-Member NoteProperty -Name "CSVFileName" -Value $CSVfile
$csvobj | Add-Member NoteProperty -Name "SheetName" -Value "SharePoint Sites"
$SCRIPT:csvsheets += $csvobj
$csvObj = New-Object PSObject
$csvobj | Add-Member NoteProperty -Name "CSVFileName" -Value $CSVfile2
$csvobj | Add-Member NoteProperty -Name "SheetName" -Value "SharePoint Site Permissions"
$SCRIPT:csvsheets += $csvobj
LogWrite "Data Collected and stored in CSV"
LogWrite $CSVfile
LogWrite $CSVfile2



}
Function SharePointLibraryReport {

        $ErrorActionPreference = "SilentylyContinue"
            
        #Set output file 
        $CSVfile=".\$($tenantname)-SharePointLibraryReport_$($starttime).csv"
        
        $sitelist = get-sposite -Limit ALL | Where-Object { $_.isteamsconnected -eq $false }
        
        $sitecount = $sitelist.count
        $siteprocess = 1
        $output = @()
        
        LogWrite "Found $sitecount SharePoint Site Collections (Non-Teams Connected)"
        
        Foreach($site in $sitelist) {
        
            Write-Progress -Activity "Report in Progress" -Status "Processing $siteprocess of $sitecount – $($site.url)" -percentcomplete ($siteprocess/$sitecount*100)
        
            $userObj = New-Object PSObject
        
            #Connect to PNP Module for Library Analysis
            Connect-PnPOnline -URL $site.url -Interactive
            
            #Get Document Libraries in Site
            $DocumentLibraries="" 
            
            try {
                $DocumentLibraries = Get-PnPList | where-object { $_."BaseType" -eq "DocumentLibrary" }
                }
            catch {
                $DocumentLibraries = ""
                logwrite "No Access to $($site.url) - SKIPPING" -foregroundcolor Red
                $userObj | Add-Member NoteProperty -Name "SPO Site" -value $site.Title
                $userObj | Add-Member NoteProperty -Name "SPO Site URL" -value $site.url
                $userobj | Add-Member NoteProperty -Name "Type" -value "DocumentLibrary"
                $userObj | Add-Member NoteProperty -Name "Access to Site" -value "ERROR ACCESSING SITE" 
                $output += $userObj
                
            }
            
            if ($DocumentLibraries -ne "") {
    
                foreach ($doclib in $DocumentLibraries) {
        
                    $doclibsize = 0
                    $doclibfilecount=0
                    $rightsissue="No"
                
                    $LibraryName = $doclib.Title
                    $LibraryURL = $doclib.ParentWebUrl + "/" + $LibraryName
        
                    if ($doclib.ItemCount -gt 0) {
                    
                        $userObj = New-Object PSObject
        
                        # Get all files in the document library
                        $items = ""
                        try {
                            $Items = Get-PnPListItem -List $LibraryName -PageSize 500 | Where-Object {$_.FileSystemObjectType -eq "File"}   
                        }
                        catch {
                            logwrite "Failed to get PNP List Items for $libraryname - Insufficient Rights" -foregroundColor Red
                            $rightsissue="Yes"
                            $items=""
                        }
                    
                        $doclibsize = 0
                        $doclibfilecount=0
        
                        if ($items) { 
                            foreach ($Item in $Items) {
                            try {
                                $FileSizeinBytes = $Item.FieldValues.File_x0020_Size   
                            }
                            catch {
                                logwrite "Cannot get Size of Library" -foregroundColor Red
                                $FileSizeinBytes = 0
                            } 
                            
                            $FileSizeinMB = [Math]::Round(($FileSizeinBytes / 1MB), 2)
                            $doclibsize = $doclibsize + $FileSizeinMB
                            $doclibfilecount++
                            }
                        }
                        
                        Write-Host $site.Title - $doclib.title - $doclib.parentweburl - $doclib.created -NoNewline
                        write-host "`t" $doclibsize "MB" -ForegroundColor Yellow -NoNewline
                        write-host "`t" "Filecount:" $doclibfilecount -ForegroundColor Cyan
            
                        $userObj | Add-Member NoteProperty -Name "SPO Site" -value $site.Title
                        $userObj | Add-Member NoteProperty -Name "SPO Site URL" -value $site.url
                        $userObj | Add-Member NoteProperty -Name "Library Title" -value $doclib.Title
                        $userObj | Add-Member NoteProperty -Name "Type" -value $doclib.BaseType
                        
                        if($rightsissue -eq "Yes" ) {
                            $userObj | Add-Member NoteProperty -Name "Access to Site" -value "ERROR ACCESSING LIBRARY"
                            
                        } else {
                            $userObj | Add-Member NoteProperty -Name "Access to Site" -value "OK"
                        }
                        
                        $userObj | Add-Member NoteProperty -Name "IsCatalog" -value $doclib.IsCatalog
                        $userObj | Add-Member NoteProperty -Name "Created" -value $doclib.Created
                        $userObj | Add-Member NoteProperty -Name "Document Count" -value $doclibfilecount
                        $userObj | Add-Member NoteProperty -Name "Document Size (MB)" -value $doclibsize
                        $userObj | Add-Member NoteProperty -Name "URL" -value $LibraryURL
                        
                        $userObj | Add-Member NoteProperty -Name "DefaultViewURL" -value $doclib.DefaultViewUrl
                        
                        $userObj | Add-Member NoteProperty -Name "ItemCount" -value $doclib.ItemCount
                        $userObj | Add-Member NoteProperty -Name "LastItemModified" -value $doclib.LastItemModifiedDate
                        $userObj | Add-Member NoteProperty -Name "LastItemUserModifiedDate" -value $doclib.LastItemUserModifiedDate
                        $userObj | Add-Member NoteProperty -Name "ParentWebURL" -value $doclib.ParentWebUrl
                        
                        $userObj | Add-Member NoteProperty -Name "ID" -value $doclib.Id
                        $userObj | Add-Member NoteProperty -Name "IsPrivate" -value $doclib.IsPrivate
                        
                        $output += $userObj
                        
                        }
                    }
            }
             
            $siteprocess ++
        
        }
        Write-Progress -Activity "Report in Progress" -Status "Completed" -percentcomplete 100 -Completed
        
        $ErrorActionPreference = "SilentlyContinue"
        $output |export-csv -Path $CSVfile -NoTypeInformation
        
        (Get-Content $CSVFile) -replace '(?m)"([^,]*?)"(?=,|$)', '$1' | Set-Content $CSVFile
        
        #Capture the CSV File for Excel Outout
        $csvObj = New-Object PSObject
        $csvobj | Add-Member NoteProperty -Name "CSVFileName" -Value $CSVfile
        $csvobj | Add-Member NoteProperty -Name "SheetName" -Value "SharePoint Libraries"
        $SCRIPT:csvsheets += $csvobj
        LogWrite "Data Collected and stored in CSV"
        LogWrite $CSVfile
        
    
        
        }
        
    




Function TeamsReport {
    Param
    (
        [Parameter(Mandatory = $true)] [string]$tenantanme
    )

     #All Teams Report
     $output = @()
     $output2 = @()
     
     $CSVfile="./$($tenantname)-All Teams Report_$($starttime).csv"
     $CSVfile2="./$($tenantname)-All Teams Report_Channels_$($starttime).csv"
     LogWrite "Exporting all Teams report..."
     $Count=0
     $ProgressPreference = "SilentlyContinue"
     $teams = Get-Team
     $ProgressPreference = "Continue"
     
     foreach ( $team in $teams ) {
        $teamsObj = New-Object PSObject
        Write-Progress -Activity "Teams Discovery" -status "Processed Teams count: $Count of $($teams.count) - Currently Processing: $($team.DisplayName)" -PercentComplete ($count/$teams.count*100)
        $Count++
        $GroupId=$team.GroupId
        $ChannelCount=(Get-TeamChannel -GroupId $GroupId).count
        $TeamUser=Get-TeamUser -GroupId $GroupId
        $TeamMemberCount=$TeamUser.Count
        $TeamOwnerCount=($TeamUser | Where-Object {$_.role -eq "Owner"}).count
        
        $teamsObj | Add-Member NoteProperty -Name "Teams Name" -Value $team.DisplayName
        $teamsObj | Add-Member NoteProperty -Name "Visibility" -Value $team.Visibility
        $teamsObj | Add-Member NoteProperty -Name "Mail Nickname" -Value $team.MailNickName
        $teamsObj | Add-Member NoteProperty -Name "Description" -Value $team.Description
        $teamsObj | Add-Member NoteProperty -Name "Archived" -Value $team.Archived
        $teamsObj | Add-Member NoteProperty -Name "Member Count" -Value $TeamMemberCount
        $teamsObj | Add-Member NoteProperty -Name "Owner Count" -Value $TeamOwnerCount
        $teamsObj | Add-Member NoteProperty -Name "Channel Count" -Value $ChannelCount
        
        #Get Teams Usage from SharePoint
        #Construct URL
        $teamurl = "https://$($tenantname).sharepoint.com/sites/$($team.MailNickName)"
        LogWrite "TeamURL: " $teamurl

        $stats = get-sposite -Identity $teamurl -Detailed
        $teamsObj | Add-Member NoteProperty -Name "Status" -Value $Stats.status
        $teamsObj | Add-Member NoteProperty -Name "StorageUsed(MB)" -Value $Stats.storageusagecurrent
        $teamsObj | Add-Member NoteProperty -Name "StorageQuota(MB)" -Value $Stats.storagequota
        $teamsObj | Add-Member NoteProperty -Name "URL" -Value $Stats.url
        $teamsObj | Add-Member NoteProperty -Name "Last Content Modified" -Value $Stats.LastContentModifiedDate
        
        $teamsObj | Add-Member NoteProperty -Name "Teams Group ID" -Value $GroupID
        $teamsObj | Add-Member NoteProperty -Name "Owner" -Value $Stats.owner

        #Get the Teams Owners List
        $teamusers = Get-TeamUser -GroupId $GroupId | Where-Object{$_.role -eq "Owner"}
        $teamownerlist = New-Object System.Collections.Generic.List[string]
            foreach ($teamuser in $teamusers) {
                $teamownerlist.add($teamuser.User)
                }
        $teamownerlistfinal = $teamownerlist -Join '|'
        $teamsObj | Add-Member NoteProperty -Name "All Owners" -Value $teamownerlistfinal -force
        
        #Get the Teams Members List
        $teamusers = Get-TeamUser -GroupId $GroupId | Where-Object{$_.role -eq "Member"}
        $teamownerlist = New-Object System.Collections.Generic.List[string]
            foreach ($teamuser in $teamusers) {
                $teamownerlist.add($teamuser.User)
                }
        $teamownerlistfinal = $teamownerlist -Join '|'
        $teamsObj | Add-Member NoteProperty -Name "All Members" -Value $teamownerlistfinal -force
        
        $output += $teamsObj

        #--------------------------------------------------------
        #Extract individual channel membership and report
        
        $teamsObjChannel = New-Object PSObject
        $teamchannels = Get-TeamChannel -GroupId $team.groupid 
        
        foreach ( $channel in $teamchannels) {
        write-host "Team Name: " $team.DisplayName " | GroupID: " $team.GroupId
        write-host "Channel Display Name: " $channel.displayname
        $channelusers = get-teamchanneluser -GroupId $team.groupid  -DisplayName $channel.DisplayName
        
        foreach ($channeluser in $channelusers) {
            $teamsObjChannel = New-Object PSObject

            $teamsObjChannel | Add-Member NoteProperty -Name "Team Group ID" -value $team.GroupId -Force
            $teamsObjChannel | Add-Member NoteProperty -Name "Team Display Name" -value $team.DisplayName -Force
            $teamsObjChannel | Add-Member NoteProperty -Name "Channel Display Name" -value $channel.displayname -Force
            $teamsObjChannel | Add-Member NoteProperty -Name "Channel Type" -value $channel.membershiptype -Force
            $teamsObjChannel | Add-Member NoteProperty -Name "Channel User" -value $channeluser.user -Force
            $teamsObjChannel | Add-Member NoteProperty -Name "Channel User Name" -value $channeluser.name -Force
            $teamsObjChannel | Add-Member NoteProperty -Name "Channel User Role" -value $channeluser.role -Force
            
            $output2 += $teamsObjChannel
            }

        #--------------------------------------------------------
        
    }



        #LogWrite $output
        }

     Write-Progress -Activity "Teams Discovery" -status "Processed Teams count: $Count Currently Processing: $TeamName" -Completed
     
     $output |export-csv -Path $CSVfile -NoTypeInformation
     (Get-Content $CSVFile) -replace '(?m)"([^,]*?)"(?=,|$)', '$1' | Set-Content $CSVFile
     #Capture the CSV File for Excel Outout
     $csvObj = New-Object PSObject
     $csvobj | Add-Member NoteProperty -Name "CSVFileName" -Value $CSVfile
     $csvobj | Add-Member NoteProperty -Name "SheetName" -Value "Teams"
     $SCRIPT:csvsheets += $csvobj

     $output2 |export-csv -Path $CSVfile2 -NoTypeInformation
     (Get-Content $CSVFile2) -replace '(?m)"([^,]*?)"(?=,|$)', '$1' | Set-Content $CSVFile2
     #Capture the CSV File for Excel Outout
     $csvObj = New-Object PSObject
     $csvobj | Add-Member NoteProperty -Name "CSVFileName" -Value $CSVfile2
     $csvobj | Add-Member NoteProperty -Name "SheetName" -Value "Teams Channels"
     $SCRIPT:csvsheets += $csvobj

     #All Team Members and Owners Report
     $output = @()
     
     $CSVfile=".\$($tenantname)-All Teams Members and Owners Report_$($starttime).csv"
     LogWrite "Exporting all Teams Members and Owners report..."
     $Count=0
     
     $ProgressPreference = "SilentlyContinue"
     $teams = Get-Team
     $ProgressPreference = "Continue"
     foreach ( $team in $teams ) {
        Write-Progress -Activity "Teams Owner Member Discovery" -status "Processed Teams count: $Count of $($teams.count) - Currently Processing: $($team.DisplayName)" -PercentComplete ($count/$teams.count*100)
        $Count++
        $GroupId=$team.GroupId


      $teamusers = Get-TeamUser -GroupId $GroupId
      foreach ($teamuser in $teamusers) {
        $teamsUserObj = New-Object PSObject
        
        $teamsUserObj | Add-Member NoteProperty -Name "Teams Name" -Value $team.DisplayName
        $teamsUserObj | Add-Member NoteProperty -Name "Mail Nickname" -Value $team.MailNickName
        $teamsUserObj | Add-Member NoteProperty -Name "Description" -Value $team.Description
        $teamsUserObj | Add-Member NoteProperty -Name "Team User Name" -Value $teamuser.name
        $teamsUserObj | Add-Member NoteProperty -Name "Team User Email" -Value $teamuser.user
        $teamsUserObj | Add-Member NoteProperty -Name "Team User Role" -Value $teamuser.role

        $output += $teamsUserObj
        #LogWrite $teamsUserObj
        }
    }
   
    Write-Progress -Activity "Teams Discovery" -Status "Processed Teams count: $Count Currently Processing: $TeamName" -Completed

    $output |export-csv -Path $CSVfile -NoTypeInformation
    (Get-Content $CSVFile) -replace '(?m)"([^,]*?)"(?=,|$)', '$1' | Set-Content $CSVFile

    #Capture the CSV File for Excel Outout
    $csvObj = New-Object PSObject
    $csvobj | Add-Member NoteProperty -Name "CSVFileName" -Value $CSVfile
    $csvobj | Add-Member NoteProperty -Name "SheetName" -Value "Teams Members"
    $SCRIPT:csvsheets += $csvobj
    LogWrite "`nAll Teams Reports Completed" -ForegroundColor Green

}

Function MFAReport {

LogWrite "------------------------------------------" -ForegroundColor Yellow

#Set output file 
    $CSVfile=".\$($tenantname)-UserMFAReport_$($starttime).csv"

LogWrite "MFA Report - Retrieving Userlist"
$AllUsers = Get-MsolUser -All | Select-Object DisplayName,BlockCredential,UserPrincipalName,StrongAuthenticationRequirements,StrongAuthenticationMethods,isLicensed,alternateemailaddresses,alternatemobilephones,StrongAuthenticationPhoneAppDetails,mobilephone
$Usercount = $AllUsers.count
$userprocess = 1
$output = @()

LogWrite "Found $Usercount Users"

LogWrite "Fetching Admin Users"

$admins = Get-MsolRole | %{$role = $_.name; Get-MsolRoleMember -RoleObjectId $_.objectid} | Select-Object @{Name="Role"; Expression = {$role}}, DisplayName, EmailAddress, ObjectId | Sort-Object -Property EmailAddress -Unique

LogWrite "Processing Accounts" -ForegroundColor Yellow

Foreach($user in $AllUsers) {

Write-Progress -Activity "Report in Progress" -Status "Processing $userprocess of $Usercount – $($user.displayname)" -percentcomplete ($userprocess/$Usercount*100)
write-host "Processing $userprocess of $usercount – $($user.userprincipalname)"
    
    $userObj = New-Object PSObject
    
    $userObj | Add-Member NoteProperty -Name "Display Name" -Value $user.DisplayName
    $userObj | Add-Member NoteProperty -Name "User Principal Name" -Value $user.userprincipalname
    
    if ($user.islicensed -eq "Yes") {
        write-host "Licensed User - Grabbing Mailbox Stats (Last Logon Time, etc.) $($user.UserPrincipalName)" -ForegroundColor Cyan
        $mbxstat = Get-exomailbox -Identity $user.userprincipalname | select-object recipienttypedetails
        $mbxstattime = Get-exomailboxStatistics -Identity $user.userprincipalname -propertysets all| select-object lastlogontime
        } else {
        $mbxstat=""
        $mbxstattime=""
        }

    $userObj | Add-Member NoteProperty -Name "Recipient Type" -Value $mbxstat.recipienttypedetails
    $userObj | Add-Member NoteProperty -Name "MB Last Access" -Value $mbxstattime.lastlogontime

    $blockcredential = if ($user.BlockCredential) {"Yes"} else {"No"}
    $userObj | Add-Member NoteProperty -Name "Credential Blocked" -Value $blockcredential
    
    $MFAEnabled = if ($user.StrongAuthenticationMethods) {"Yes"} else {"No"}
    $userObj | Add-Member NoteProperty -Name "MFA Setup" -Value $MFAEnabled

    if ( $null -ne $user.StrongAuthenticationRequirements.State ) { $MFAEnforced = $user.StrongAuthenticationRequirements.State} else { $MFAEnforced = "No"}
    $userObj | Add-Member NoteProperty -Name "MFA Enforced" -Value $MFAEnforced

    $userObj | Add-Member NoteProperty -Name "Mobile Phone" -Value $user.MobilePhone

    $Method=""
    $devicename=""
    $MFAMethod = $user.StrongAuthenticationMethods | Where-Object {$_.IsDefault -eq $true} | Select-Object -ExpandProperty MethodType
      If (($user.StrongAuthenticationRequirements) -or ($user.StrongAuthenticationMethods)) {
        $devicename = if ($user.StrongAuthenticationPhoneAppDetails.devicename) { $user.StrongAuthenticationPhoneAppDetails.devicename } else {""}
        Switch ($MFAMethod) {
            "OneWaySMS" { $Method = "SMS token" }
            "TwoWayVoiceMobile" { $Method = "Phone call verification" }
            "PhoneAppOTP" { $Method = "Hardware token or authenticator app" }
            "PhoneAppNotification" { $Method = "Authenticator app" }
        }
        
      }
      
      $userObj | Add-Member NoteProperty -Name "Device Name" -Value $devicename
      $userObj | Add-Member NoteProperty -Name "MFA Method" -Value $Method

      if ($admins.EmailAddress -match $user.UserPrincipalName) {
          foreach ($admin in $admins) {
            if ($admin.emailaddress -eq $user.userprincipalname) {
                $adminrole = $admin.role
                $isAdmin = "Yes" }
                }
          } else {
          $isadmin = "No"
          $adminrole = "-"
          }
      $userObj | Add-Member NoteProperty -Name "Is Admin" -Value $isAdmin
      $userObj | Add-Member NoteProperty -Name "Admin Role" -Value $Adminrole


      $islicensed = if ($user.islicensed) {"Yes"} else {"No"}
      $userObj | Add-Member NoteProperty -Name "Licensed Account" -Value $islicensed

      $alternateemailaddresses = if ($user.AlternateEmailAddresses) { $user.AlternateEmailAddresses } else {""}
      $userObj | Add-Member NoteProperty -Name "Alternate Emails" -Value $alternateemailaddresses
      
      $alternatemobilephones = if ($user.AlternateMobilePhones) { $user.AlternateMobilePhones } else {""}
      $userObj | Add-Member NoteProperty -Name "Alternate Mobile" -Value $alternatemobilephones
            
      $output += $userObj
      $userprocess ++
    
    }

Write-Progress -Activity "Report in Progress" -Completed

$output |export-csv -Path $CSVfile -NoTypeInformation
(Get-Content $CSVFile) -replace '(?m)"([^,]*?)"(?=,|$)', '$1' | Set-Content $CSVFile

#Capture the CSV File for Excel Outout
$csvObj = New-Object PSObject
$csvobj | Add-Member NoteProperty -Name "CSVFileName" -Value $CSVfile
$csvobj | Add-Member NoteProperty -Name "SheetName" -Value "MFA"
$SCRIPT:csvsheets += $csvobj
LogWrite "Data Collected and stored in CSV"
LogWrite $CSVfile

}



Function UnifiedGroups() {
   
    LogWrite "------------------------------------------" -ForegroundColor Yellow
    
    #Set output file 
    
        $CSVfile=".\$($tenantname)-UGReport_$($starttime).csv"
        $CSVfile2=".\$($tenantname)-UGMemberReport_$($starttime).csv"
    
    LogWrite "Retrieving Unified Groups"

    $AllUG = Get-unifiedgroup -filter { Resourceprovisioningoptions -ne "Team"}
    $UGcount = $AllUG.count
    LogWrite "Found $UGcount Unified Groups"
    $ugprocess = 1
    $output = @()
    $output2 = @()
    
    Foreach($ug in $AllUG) {
    
    Write-Progress -Activity "Report in Progress" -Status "Processing $ugprocess of $ugcount – $($ug.displayname)" -percentcomplete ($ugprocess/$ugcount*100)
    
        $ugObj = New-Object PSObject
        
        LogWrite "Found Unified Group $($ug.displayname))" -logonly $true
        $ugObj | Add-Member NoteProperty -Name "Display Name" -Value $ug.DisplayName
        $ugObj | Add-Member NoteProperty -Name "PrimarySMTPAddress" -Value $ug.PrimarySmtpAddress
        $ugObj | Add-Member NoteProperty -Name "Alias" -Value $ug.Alias
        $ugObj | Add-Member NoteProperty -Name "RecipientType" -Value $ug.RecipientType
        $ugObj | Add-Member NoteProperty -Name "GroupType" -Value $ug.GroupType
        $ugObj | Add-Member NoteProperty -Name "IsDirSynced" -Value $ug.IsDirSyncd
        $ugObj | Add-Member NoteProperty -Name "Managed By" -Value $ug.ManagedBy
        $ugObj | Add-Member NoteProperty -Name "SharePoint Site URL" -Value $ug.sharepointsiteurl
        $ugObj | Add-Member NoteProperty -Name "SharePoint Documents URL" -Value $ug.SharePointDocumentsUrl
        $ugObj | Add-Member NoteProperty -Name "GroupMemberCount" -Value $ug.GroupMemberCount
        $ugObj | Add-Member NoteProperty -Name "InformationBarrierMode" -Value $ug.InformationBarrierMode
        $ugObj | Add-Member NoteProperty -Name "BCC Blocked" -Value $ug.BccBlocked
        $ugObj | Add-Member NoteProperty -Name "Accept Messages Only From" -Value $ug.AcceptMessagesOnlyFrom
        $ugObj | Add-Member NoteProperty -Name "Hidden From Address Lists Enabled" -Value $ug.HiddenFromAddressListsEnabled
        $ugObj | Add-Member NoteProperty -Name "Moderated By" -Value $ug.ModeratedBy
        $ugObj | Add-Member NoteProperty -Name "Moderation Enabled" -Value $ug.ModerationEnabled
        $ugObj | Add-Member NoteProperty -Name "Identity" -Value $ug.Identity
        $ugObj | Add-Member NoteProperty -Name "When Changed" -Value $ug.WhenChanged
        $ugObj | Add-Member NoteProperty -Name "When Created" -Value $ug.WhenCreated
        $ugObj | Add-Member NoteProperty -Name "GUID" -Value $ug.Guid
        $ugObj | Add-Member NoteProperty -Name "Notes" -Value $ug.BccBlocked
        
        #Get All Email Addresses
        $emailaddresses = $ug.EmailAddresses
        # Define email address list
        $emailaddresslist = New-Object System.Collections.Generic.List[string]
        foreach($email in $emailaddresses) {
            $emailaddresslist.Add($email)
            }
        # Concatenate all the email address with | delimiter
        $emailaddressfinal = $emailaddresslist -Join '|'
        # Add the email addresses property
        $ugObj | Add-Member NoteProperty -Name "All Email Addresses" -Value $emailaddressfinal -force
    
        LogWrite "$($ugObj)" -ForegroundColor Yellow -LogOnly $true
    
        #Get Group Members and export separately.
        $ugmembers = Get-UnifiedGroupLinks -linktype Members -Identity $ug.identity -ResultSize unlimited
        foreach($ugmember in $ugmembers) {
            
            $ugObj2 = New-Object PSObject
    
            $ugObj2 | Add-Member NoteProperty -Name "UG Name" -Value $ug.displayname
            $ugObj2 | Add-Member NoteProperty -Name "UG Identity" -Value $ug.Identity
            $ugObj2 | Add-Member NoteProperty -Name "Member Display Name" -Value $ugmember.displayname
            $ugObj2 | Add-Member NoteProperty -Name "Member Alias" -Value $ugmember.alias
            $ugObj2 | Add-Member NoteProperty -Name "Member Primary SMTP Address" -Value $ugmember.primarysmtpaddress
            $ugObj2 | Add-Member NoteProperty -Name "Member RecipientType" -Value $ugmember.recipienttype
            
            $output2 += $ugObj2
        
        }
    
        $output += $ugObj
        $ugprocess ++
        
        }
    
    Write-Progress -Activity "Report in Progress" -Status "Completed" -percentcomplete 100 -Completed
    
    $output |export-csv -Path $CSVfile -NoTypeInformation
    (Get-Content $CSVFile) -replace '(?m)"([^,]*?)"(?=,|$)', '$1' | Set-Content $CSVFile
    
    $output2 |export-csv -Path $CSVfile2 -NoTypeInformation
    (Get-Content $CSVFile2) -replace '(?m)"([^,]*?)"(?=,|$)', '$1' | Set-Content $CSVFile2
    
    #Capture the CSV File for Excel Outout
    $csvObj = New-Object PSObject
    $csvobj | Add-Member NoteProperty -Name "CSVFileName" -Value $CSVfile
    $csvobj | Add-Member NoteProperty -Name "SheetName" -Value "Unified Groups"
    $SCRIPT:csvsheets += $csvobj
    $csvObj2 = New-Object PSObject
    $csvobj2 | Add-Member NoteProperty -Name "CSVFileName" -Value $CSVfile2
    $csvobj2 | Add-Member NoteProperty -Name "SheetName" -Value "Unified Group Members"
    $SCRIPT:csvsheets += $csvobj2
    LogWrite "Data Collected and stored in CSV"
    LogWrite $CSVfile
    
    }

    Function SecurityGroups() {
   
        LogWrite "------------------------------------------" -ForegroundColor Yellow
        
        #Set output file 
        
            $CSVfile=".\$($tenantname)-SGReport_$($starttime).csv"
            $CSVfile2=".\$($tenantname)-SGMemberReport_$($starttime).csv"
        
        LogWrite "Retrieving Security Groups"
    
        $AllSG = get-azureadgroup | where-object { $_.securityenabled -eq $true} 
        $SGcount = $AllSG.count
        LogWrite "Found $SGcount Security Groups"
        $sgprocess = 1
        $output = @()
        $output2 = @()
        
        Foreach($sg in $AllSG) {
        
        Write-Progress -Activity "Report in Progress" -Status "Processing $sgprocess of $sgcount – $($sg.displayname)" -percentcomplete ($sgprocess/$sgcount*100)
        
            $sgObj = New-Object PSObject
            
            LogWrite "Found Security Group $($ug.displayname))" -logonly $true
            
     		
            #Get All Email Addresses
            $primarysmtp=""
            if ($sg.ProxyAddresses) { 
                $emailaddresses = $sg.ProxyAddresses
                # Define email address list
                $emailaddresslist = New-Object System.Collections.Generic.List[string]
                foreach($email in $emailaddresses) {
                    $emailaddresslist.Add($email)

                    if ($email.startswith("SMTP:")) {
                        $primarysmtp = $email.substring(5)
                    } 
                }
                # Concatenate all the email address with | delimiter
                $emailaddressfinal = $emailaddresslist -Join '|'
                } else {
                    $emailaddresses =""
                }
                
            $sgObj | Add-Member NoteProperty -Name "Display Name" -Value $sg.DisplayName
            $sgObj | Add-Member NoteProperty -Name "PrimarySMTPAddress" -Value $primarysmtp
            $sgObj | Add-Member NoteProperty -Name "ObjectType" -Value $sg.objectType
            
            if ($sg.mailenabled -eq $true ) {
                $sgObj | Add-Member NoteProperty -Name "GroupType" -Value "Mail Enabled Security Group"
                $summarystats.othersgtotal++
                } else {
                $sgObj | Add-Member NoteProperty -Name "GroupType" -Value "Security Group"
                $summarystats.othermesgtotal++
                }
            
            $sgObj | Add-Member NoteProperty -Name "Description" -Value $sg.Description
            $sgObj | Add-Member NoteProperty -Name "DirSyncEnabled" -Value $sg.DirSyncEnabled
            $sgObj | Add-Member NoteProperty -Name "LastDirSyncTime" -Value $sg.LastDirSyncTime
            $sgObj | Add-Member NoteProperty -Name "ObjectID" -Value $sg.objectid
               
            # Add the email addresses property
                $sgObj | Add-Member NoteProperty -Name "Proxy Addresses" -Value $emailaddressfinal -force
        
                LogWrite "$($sgObj)" -ForegroundColor Yellow -LogOnly $true
        
            
            #Get Group Members and export separately.
            $sgmembers = get-azureadgroupmember -ObjectId $sg.objectID
            foreach($sgmember in $sgmembers) {
                
                $sgObj2 = New-Object PSObject
        
                $sgObj2 | Add-Member NoteProperty -Name "SG Name" -Value $sg.displayname
                $sgObj2 | Add-Member NoteProperty -Name "SG Identity" -Value $sg.Identity
                $sgObj2 | Add-Member NoteProperty -Name "Member Display Name" -Value $sgmember.displayname
                $sgObj2 | Add-Member NoteProperty -Name "Member Alias" -Value $sgmember.MailNickName
                $sgObj2 | Add-Member NoteProperty -Name "Member Primary SMTP Address" -Value $sgmember.Mail
                $sgObj2 | Add-Member NoteProperty -Name "Member RecipientType" -Value $sgmember.ObjectType
                $sgObj2 | Add-Member NoteProperty -Name "Member User Principal Name" -Value $sgmember.UserPrincipalName
                $sgObj2 | Add-Member NoteProperty -Name "User Type" -Value $sgmember.UserType
                
                $output2 += $sgObj2
            
            }
        
            $output += $sgObj
            $ugprocess ++
            
            }
        
        Write-Progress -Activity "Report in Progress" -Status "Completed" -percentcomplete 100 -Completed
        
        $output |export-csv -Path $CSVfile -NoTypeInformation
        (Get-Content $CSVFile) -replace '(?m)"([^,]*?)"(?=,|$)', '$1' | Set-Content $CSVFile
        
        $output2 |export-csv -Path $CSVfile2 -NoTypeInformation
        (Get-Content $CSVFile2) -replace '(?m)"([^,]*?)"(?=,|$)', '$1' | Set-Content $CSVFile2
        
        #Capture the CSV File for Excel Outout
        $csvObj = New-Object PSObject
        $csvobj | Add-Member NoteProperty -Name "CSVFileName" -Value $CSVfile
        $csvobj | Add-Member NoteProperty -Name "SheetName" -Value "Security Groups"
        $SCRIPT:csvsheets += $csvobj
        $csvObj2 = New-Object PSObject
        $csvobj2 | Add-Member NoteProperty -Name "CSVFileName" -Value $CSVfile2
        $csvobj2 | Add-Member NoteProperty -Name "SheetName" -Value "Security Group Members"
        $SCRIPT:csvsheets += $csvobj2
        LogWrite "Data Collected and stored in CSV"
        LogWrite $CSVfile
        
    }
    
Function PublicFolders() {
   
        LogWrite "------------------------------------------" -ForegroundColor Yellow
        
        #Set output file 
        
            $CSVfile=".\$($tenantname)-PublicFolderReport_$($starttime).csv"
            
        LogWrite "Retrieving Public Folders"
    
        $AllPF = get-publicfolder -Recurse -ResultSize Unlimited
        $PFcount = $AllPF.count
        LogWrite "Found $PFcount Public Folders"
        $pfprocess = 1
        $output = @()
        
        Foreach($pf in $AllPF) {
        
        Write-Progress -Activity "Report in Progress" -Status "Processing $pfprocess of $pfcount – $($pf.displayname)" -percentcomplete ($pfprocess/$pfcount*100)
        
            $pfObj = New-Object PSObject
            
            LogWrite "Found Public Folder$($pf.name))" -logonly $true
            
            #Get Stats for Public Folder
            $pfstats = Get-PublicFolderStatistics -Identity $pf.Identity | select-object contactcount, deleteditemcount, itemcount, lastmodificationtime, @{name="TotalItemSizeMB"; expression={[math]::Round(($_.TotalItemSize.ToString().Split("(")[1].Split(" ")[0].Replace(",","")/1MB),2)}},@{name="TotalDeletedItemSizeMB"; expression={[math]::Round(($_.TotalDeletedItemSize.ToString().Split("(")[1].Split(" ")[0].Replace(",","")/1MB),2)}}, identity, folderpath
            
            if($pf.MailEnabled) {
                $mailpf = get-mailpublicfolder -Identity $pf.Identity
                $pfsmtpaddress = $mailpf.primarysmtpaddress
                
            } else {
                $pfsmtpaddress = ""
            }

            
            
            $pfObj | Add-Member NoteProperty -Name "Identity" -Value $pf.Identity
            $pfObj | Add-Member NoteProperty -Name "Display Name" -Value $pf.Name
            $pfObj | Add-Member NoteProperty -Name "Mail Enabled" -Value $pf.MailEnabled
            $pfObj | Add-Member NoteProperty -Name "Primary SMTP Address" -Value $pfsmtpaddress
            $pfObj | Add-Member NoteProperty -Name "Content Mailbox Name" -Value $pf.ContentMailboxName
            
            $pfObj | Add-Member NoteProperty -Name "Item Count" -Value $pfstats.ItemCount
            $pfObj | Add-Member NoteProperty -Name "Total Item Size (MB)" -Value $pfstats.totalitemsizemb
            $pfObj | Add-Member NoteProperty -Name "Deleted Item Count" -Value $pfstats.DeletedItemCount
            $pfObj | Add-Member NoteProperty -Name "Last Modification Time" -Value $pfstats.LastModificationTime
            $pfObj | Add-Member NoteProperty -Name "Folder Size (Bytes)" -Value $pf.FolderSize
            $pfObj | Add-Member NoteProperty -Name "Mailbox Owner ID" -Value $pf.MailboxOwnerId
            
            $output += $pfObj
            $pfprocess ++
            
            }
        
        Write-Progress -Activity "Report in Progress" -Status "Completed" -percentcomplete 100 -Completed
        
        $output |export-csv -Path $CSVfile -NoTypeInformation
        (Get-Content $CSVFile) -replace '(?m)"([^,]*?)"(?=,|$)', '$1' | Set-Content $CSVFile
        
        $output2 |export-csv -Path $CSVfile2 -NoTypeInformation
        (Get-Content $CSVFile2) -replace '(?m)"([^,]*?)"(?=,|$)', '$1' | Set-Content $CSVFile2
        
        #Capture the CSV File for Excel Outout
        $csvObj = New-Object PSObject
        $csvobj | Add-Member NoteProperty -Name "CSVFileName" -Value $CSVfile
        $csvobj | Add-Member NoteProperty -Name "SheetName" -Value "Public Folders"
        $SCRIPT:csvsheets += $csvobj
        LogWrite "Data Collected and stored in CSV"
        LogWrite $CSVfile
        
        }
            




Function DLReport() {
   
LogWrite "------------------------------------------" -ForegroundColor Yellow

#Set output file 

    $CSVfile=".\$($tenantname)-DLReport_$($starttime).csv"
    $CSVfile2=".\$($tenantname)-DLMemberReport_$($starttime).csv"

LogWrite "Retrieving Distribution Lists"
$AllDL = Get-distributiongroup -resultsize unlimited
$dlcount = $AllDL.count
LogWrite "Found $dlcount Distribution Lists"
$dlprocess = 1
$output = @()
$output2 = @()

Foreach($dl in $AllDL) {

Write-Progress -Activity "Report in Progress" -Status "Processing $dlprocess of $dlcount – $($dl.displayname)" -percentcomplete ($dlprocess/$dlcount*100)

    $dlObj = New-Object PSObject
    

    LogWrite "Found DL $($dl.displayname))" -logonly $true
    
    $dlObj | Add-Member NoteProperty -Name "Display Name" -Value $dl.DisplayName
    $dlObj | Add-Member NoteProperty -Name "PrimarySMTPAddress" -Value $dl.PrimarySmtpAddress
    $dlObj | Add-Member NoteProperty -Name "SAMAccountName" -Value $dl.samaccountname
    $dlObj | Add-Member NoteProperty -Name "Alias" -Value $dl.Alias
    $dlObj | Add-Member NoteProperty -Name "RecipientType" -Value $dl.RecipientType

    $dlObj | Add-Member NoteProperty -Name "GroupType" -Value $dl.GroupType
    $dlObj | Add-Member NoteProperty -Name "IsDirSynced" -Value $dl.IsDirSynced
    $dlObj | Add-Member NoteProperty -Name "Managed By" -Value $dl.ManagedBy
    $dlObj | Add-Member NoteProperty -Name "Member Join Restriction" -Value $dl.MemberJoinRestriction
    $dlObj | Add-Member NoteProperty -Name "Member Depart Restriction" -Value $dl.MemberDepartRestriction
    $dlObj | Add-Member NoteProperty -Name "BCC Blocked" -Value $dl.BccBlocked
    $dlObj | Add-Member NoteProperty -Name "Accept Messages Only From" -Value $dl.AcceptMessagesOnlyFrom
    $dlObj | Add-Member NoteProperty -Name "Hidden From Address Lists Enabled" -Value $dl.HiddenFromAddressListsEnabled
    $dlObj | Add-Member NoteProperty -Name "Moderated By" -Value $dl.ModeratedBy
    $dlObj | Add-Member NoteProperty -Name "Moderation Enabled" -Value $dl.ModerationEnabled
    $dlObj | Add-Member NoteProperty -Name "Identity" -Value $dl.Identity
    $dlObj | Add-Member NoteProperty -Name "When Changed" -Value $dl.WhenChanged
    $dlObj | Add-Member NoteProperty -Name "When Created" -Value $dl.WhenCreated
    $dlObj | Add-Member NoteProperty -Name "GUID" -Value $dl.Guid
    
    #Get All Email Addresses
    $emailaddresses = $dl.EmailAddresses
    # Define email address list
    $emailaddresslist = New-Object System.Collections.Generic.List[string]
    foreach($email in $emailaddresses) {
        $emailaddresslist.Add($email)
        }
    # Concatenate all the email address with | delimiter
	$emailaddressfinal = $emailaddresslist -Join '|'
    # Add the email addresses property
	$dlObj | Add-Member NoteProperty -Name "All Email Addresses" -Value $emailaddressfinal -force

    LogWrite "$($dlObj)" -ForegroundColor Yellow -LogOnly $true

    #Get Group Members and export separately.
    $dlmembers = Get-DistributionGroupMember -Identity $dl.name -ResultSize unlimited
    foreach($dlmember in $dlmembers) {
        
        $dlObj2 = New-Object PSObject

        $dlObj2 | Add-Member NoteProperty -Name "DL Name" -Value $dl.displayname
        $dlObj2 | Add-Member NoteProperty -Name "DL Identity" -Value $dl.Identity
        $dlObj2 | Add-Member NoteProperty -Name "Member Display Name" -Value $dlmember.displayname
        $dlObj2 | Add-Member NoteProperty -Name "Member Alias" -Value $dlmember.alias
        $dlObj2 | Add-Member NoteProperty -Name "Member Primary SMTP Address" -Value $dlmember.primarysmtpaddress
        $dlObj2 | Add-Member NoteProperty -Name "Member RecipientType" -Value $dlmember.recipienttype
         
        $output2 += $dlObj2
    
    }

    $output += $dlObj
    $dlprocess ++
    
    }

Write-Progress -Activity "Report in Progress" -Status "Completed" -percentcomplete 100 -Completed

$output |export-csv -Path $CSVfile -NoTypeInformation
(Get-Content $CSVFile) -replace '(?m)"([^,]*?)"(?=,|$)', '$1' | Set-Content $CSVFile

$output2 |export-csv -Path $CSVfile2 -NoTypeInformation
(Get-Content $CSVFile2) -replace '(?m)"([^,]*?)"(?=,|$)', '$1' | Set-Content $CSVFile2

#Capture the CSV File for Excel Outout
$csvObj = New-Object PSObject
$csvobj | Add-Member NoteProperty -Name "CSVFileName" -Value $CSVfile
$csvobj | Add-Member NoteProperty -Name "SheetName" -Value "Distribution Lists"
$SCRIPT:csvsheets += $csvobj
$csvObj2 = New-Object PSObject
$csvobj2 | Add-Member NoteProperty -Name "CSVFileName" -Value $CSVfile2
$csvobj2 | Add-Member NoteProperty -Name "SheetName" -Value "DL Members"
$SCRIPT:csvsheets += $csvobj2
LogWrite "Data Collected and stored in CSV"
LogWrite $CSVfile

}

Function ContactReport() {
   
LogWrite "------------------------------------------" -ForegroundColor Yellow

#Set output file 

    $CSVfile=".\$($tenantname)-ContactReport_$($starttime).csv"
    
LogWrite "Retrieving Contacts"
$AllContact = Get-contact -resultsize unlimited
$ContactCount = $AllContact.count
LogWrite "Found $ContactCount Contacts"
$contactprocess = 1
$output = @()

Foreach($contact in $AllContact) {

Write-Progress -Activity "Report in Progress" -Status "Processing $contactprocess of $contactcount – $($contact.displayname)" -percentcomplete ($contactprocess/$contactcount*100)

    $contactObj = New-Object PSObject
    

    LogWrite "Found Contact $($contact.displayname))" -logonly $true
    
    $contactObj | Add-Member NoteProperty -Name "Display Name" -Value $contact.DisplayName
    $contactObj | Add-Member NoteProperty -Name "Recipient Type" -Value $contact.recipienttype
    $contactObj | Add-Member NoteProperty -Name "First Name" -Value $contact.firstname
    $contactObj | Add-Member NoteProperty -Name "Last Name" -Value $contact.lastname
    $contactObj | Add-Member NoteProperty -Name "SMTP" -Value $contact.windowsemailaddress
    $contactObj | Add-Member NoteProperty -Name "Identity" -Value $contact.identity
    $contactObj | Add-Member NoteProperty -Name "Company" -Value $contact.company
    $contactObj | Add-Member NoteProperty -Name "Street Address" -Value $contact.streetaddress
    $contactObj | Add-Member NoteProperty -Name "City" -Value $contact.city
    $contactObj | Add-Member NoteProperty -Name "State/Province" -Value $contact.stateorprovince
    $contactObj | Add-Member NoteProperty -Name "Country/Region" -Value $contact.countryorregion
    $contactObj | Add-Member NoteProperty -Name "Postal Code" -Value $contact.postalcode
    $contactObj | Add-Member NoteProperty -Name "Mobile Phone" -Value $contact.mobilephone
    $contactObj | Add-Member NoteProperty -Name "Phone" -Value $contact.phone
    $contactObj | Add-Member NoteProperty -Name "Title" -Value $contact.title

    $contactObj | Add-Member NoteProperty -Name "Web Page" -Value $contact.webpage
    $contactObj | Add-Member NoteProperty -Name "When Created" -Value $contact.whencreated
    $contactObj | Add-Member NoteProperty -Name "When Changed" -Value $contact.whenchanged
    
    LogWrite "$($contactObj)" -ForegroundColor Yellow -LogOnly $true

    $output += $contactObj
    $contactprocess ++
    
    }

Write-Progress -Activity "Report in Progress" -Status "Completed" -percentcomplete 100 -Completed

$output |export-csv -Path $CSVfile -NoTypeInformation
(Get-Content $CSVFile) -replace '(?m)"([^,]*?)"(?=,|$)', '$1' | Set-Content $CSVFile

#Capture the CSV File for Excel Outout
$csvObj = New-Object PSObject
$csvobj | Add-Member NoteProperty -Name "CSVFileName" -Value $CSVfile
$csvobj | Add-Member NoteProperty -Name "SheetName" -Value "Contacts"
$SCRIPT:csvsheets += $csvobj

LogWrite "Data Collected and stored in CSV"
LogWrite $CSVfile

}

Function GuestReport() {
   
LogWrite "------------------------------------------" -ForegroundColor Yellow

#Set output file 

    $CSVfile=".\$($tenantname)-GuestReport_$($starttime).csv"
    
LogWrite "Retrieving Guests"
$AllGuests = Get-AzureADUser -All $true | Where-Object {$_.UserType -eq 'Guest'}
$GuestCount = $AllGuests.count
LogWrite "Found $GuestCount Guests"
$guestprocess = 1
$output = @()

Foreach($guest in $AllGuests) {

Write-Progress -Activity "Report in Progress" -Status "Processing $guestprocess of $guestcount – $($guest.displayname)" -percentcomplete ($guestprocess/$guestcount*100)

    $guestObj = New-Object PSObject
    

    LogWrite "Found Guest $($guest.displayname))" -logonly $true


    $guestObj | Add-Member NoteProperty -Name "Display Name" -Value $guest.DisplayName
    
    $guestObj | Add-Member NoteProperty -Name "Object ID" -Value $guest.objectID
    $guestObj | Add-Member NoteProperty -Name "Object Type" -Value $guest.objectType
    $guestObj | Add-Member NoteProperty -Name "Account Enabled" -Value $guest.AccountEnabled
    $guestObj | Add-Member NoteProperty -Name "Creation Type" -Value $guest.CreationType
    $guestObj | Add-Member NoteProperty -Name "Is Compromised" -Value $guest.IsCompromised
    $guestObj | Add-Member NoteProperty -Name "Mail" -Value $guest.Mail
    $guestObj | Add-Member NoteProperty -Name "Mail Nick Name" -Value $guest.MailNickName
    $guestObj | Add-Member NoteProperty -Name "Show in Address List" -Value $guest.ShowInAddressList
    $guestObj | Add-Member NoteProperty -Name "UPN" -Value $guest.UserPrincipalName
    $guestObj | Add-Member NoteProperty -Name "User State" -Value $guest.UserState
    $guestObj | Add-Member NoteProperty -Name "User State Changed On" -Value $guest.UserStateChangedOn
    $guestObj | Add-Member NoteProperty -Name "User Type" -Value $guest.UserType
    $guestObj | Add-Member NoteProperty -Name "Company Name" -Value $guest.CompanyName
    $guestObj | Add-Member NoteProperty -Name "Country" -Value $guest.Country

    LogWrite "$($guestObj)" -ForegroundColor Yellow -LogOnly $true

    $output += $guestObj
    $guestprocess ++
    
    }

Write-Progress -Activity "Report in Progress" -Status "Completed" -percentcomplete 100 -Completed

$output |export-csv -Path $CSVfile -NoTypeInformation
(Get-Content $CSVFile) -replace '(?m)"([^,]*?)"(?=,|$)', '$1' | Set-Content $CSVFile

#Capture the CSV File for Excel Outout
$csvObj = New-Object PSObject
$csvobj | Add-Member NoteProperty -Name "CSVFileName" -Value $CSVfile
$csvobj | Add-Member NoteProperty -Name "SheetName" -Value "Guest Accounts"
$SCRIPT:csvsheets += $csvobj
LogWrite "Data Collected and stored in CSV"
LogWrite $CSVfile

}

Function RunORCAReport() {
   
LogWrite "------------------------------------------" -ForegroundColor Yellow

LogWrite "Running the ORCA Report"
LogWrite "Output from this report is generated by an HTML File that is displayed immediately after"

Get-ORCAReport

LogWrite "ORCA Report Completed"

}

Function RunMCCAReport() {
   
LogWrite "------------------------------------------" -ForegroundColor Yellow

LogWrite "Running the NCCA Report"
LogWrite "Output from this report is generated by an HTML File that is displayed immediately after"
LogWrite "This report will prompt for username to run as when it starts" -foregroundcolor Magenta

Get-MCCAReport

LogWrite "MCCA Report Completed"

}


Function TenantDomains() {
   
LogWrite "------------------------------------------" -ForegroundColor Yellow

#Set output file 

    $CSVfile=".\$($tenantname)-Domains_$($starttime).csv"
    
LogWrite "Retrieving Domains"

        $tenantdetail = Get-AzureADTenantDetail

        $DomainCount = $tenantdetail.verifieddomains.count
        LogWrite "Found $DomainCount Domains"
        $domainprocess = 1
        $output = @()

        foreach ($domain in $tenantdetail.verifieddomains) {
                $domainObj = New-Object PSObject
                LogWrite "Found Domain $($domain.name)" -ForegroundColor Yellow
                $domainObj | Add-Member NoteProperty -Name "Domain Name" -Value $domain.name
                $domainObj | Add-Member NoteProperty -Name "Domain Type" -Value $domain.type
                $domainObj | Add-Member NoteProperty -Name "Default" -Value $domain._default
                $domainObj | Add-Member NoteProperty -Name "Initial" -Value $domain.initial
                
                $output += $domainObj
                $domainprocess ++
                }

        $output |export-csv -Path $CSVfile -NoTypeInformation
        (Get-Content $CSVFile) -replace '(?m)"([^,]*?)"(?=,|$)', '$1' | Set-Content $CSVFile

        #Capture the CSV File for Excel Outout
        $csvObj = New-Object PSObject
        $csvobj | Add-Member NoteProperty -Name "CSVFileName" -Value $CSVfile
        $csvobj | Add-Member NoteProperty -Name "SheetName" -Value "Domains"
        $SCRIPT:csvsheets += $csvobj
        LogWrite "Data Collected and stored in CSV"
        LogWrite $CSVfile
        

}


function GetTenantID {

    if ($tenantname -eq "") {
        #Get Tenant ID
        ConnectToM365AzureAD
        $tenantdetail = Get-AzureADTenantDetail

        foreach ($domain in $tenantdetail.verifieddomains) {
        if (($domain.name).endswith(".onmicrosoft.com")) {
            if (!($domain.name).endswith(".mail.onmicrosoft.com")) {
                $pos = $domain.name.IndexOf(".")
                $script:tenantname = $domain.Name.Substring(0, $pos)
                $script:spourl = "https://$($tenantname)-admin.sharepoint.com"
                LogWrite "Tenant Name: $tenantname"
                LogWrite "SharePoint Base Site: $spourl"
                }
            }
        }
    }
}

Function LicenseInformation() {
   
    LogWrite "------------------------------------------" -ForegroundColor Yellow
    
    #Set output file 
    
    $CSVfile=".\$($tenantname)-Licenses_$($starttime).csv"
        
    LogWrite "Retrieving License Information"

    $LicenseName=@{}
    $LicenseName.add('AAD_BASIC','Azure Active Directory Basic')
    $LicenseName.add('AAD_PREMIUM','Azure Active Directory Premium')
    $LicenseName.add('AAD_PREMIUM_P1','Azure Active Directory Premium P2')
    $LicenseName.add('AAD_PREMIUM_P2','Azure Active Directory Premium P2')
    $LicenseName.add('ATA','Advanced Threat Analytics')
    $LicenseName.add('ATP_ENTERPRISE','Exchange Online Advanced Threat Protection')
    $LicenseName.add('BI_AZURE_P1','Power BI Reporting and Analytics')
    $LicenseName.add('CRMIUR','CMRIUR')
    $LicenseName.add('CRMSTANDARD','Microsoft Dynamics CRM Online Professional')
    $LicenseName.add('D365_MARKETING_USER','Microsoft Dynamics 365 Customer Engagement Plan')
    $LicenseName.add('DESKLESSPACK','Office 365 (Plan K1)')
    $LicenseName.add('DESKLESSPACK_GOV','Microsoft Office 365 (Plan K1) for Government')
    $LicenseName.add('DESKLESSWOFFPACK','Office 365 (Plan K2)')
    $LicenseName.add('DeveloperPack','Office 365 Enterprise E3 Developer Pack')
    $LicenseName.add('DEVELOPERPACK_E5','Office 365 Enterprise E5 Developer Pack')
    $LicenseName.add('DYN365_ENTERPRISE_CUSTOMER_SERVICE','Dynamics 365 for Customer Service Enterprise Edition')
    $LicenseName.add('DYN365_ENTERPRISE_P1_IW','Dynamics 365 P1 Trial for Information Workers')
    $LicenseName.add('DYN365_ENTERPRISE_PLAN1','Dynamics 365 Customer Engagement Plan Enterprise Edition')
    $LicenseName.add('DYN365_ENTERPRISE_SALES','Dynamics Office 365 Enterprise Sales')
    $LicenseName.add('DYN365_ENTERPRISE_TEAM_MEMBERS','Dynamics 365 For Team Members Enterprise Edition')
    $LicenseName.add('DYN365_FINANCIALS_BUSINESS_SKU','Dynamics 365 for Financials Business Edition')
    $LicenseName.add('DYN365_FINANCIALS_TEAM_MEMBERS_SKU','Dynamics 365 for Team Members Business Edition')
    $LicenseName.add('ECAL_SERVICES','ECAL')
    $LicenseName.add('EMS','Enterprise Mobility Suite')
    $LicenseName.add('EMSPremium','Enterprise Mobility + Security E5')
    $LicenseName.add('ENTERPRISEPACK','Enterprise Plan E3')
    $LicenseName.add('ENTERPRISEPACK_B_PILOT','Office 365 (Enterprise Preview)')
    $LicenseName.add('ENTERPRISEPACK_FACULTY','Office 365 (Plan A3) for Faculty')
    $LicenseName.add('ENTERPRISEPACK_GOV','Microsoft Office 365 (Plan G3) for Government')
    $LicenseName.add('ENTERPRISEPACK_STUDENT','Office 365 (Plan A3) for Students')
    $LicenseName.add('ENTERPRISEPACKLRG','Enterprise Plan E3')
    $LicenseName.add('ENTERPRISEPREMIUM','Enterprise E5 (with Audio Conferencing)')
    $LicenseName.add('ENTERPRISEPREMIUM_NOPSTNCONF','Enterprise E5 (without Audio Conferencing)')
    $LicenseName.add('ENTERPRISEWITHSCAL','Enterprise Plan E4')
    $LicenseName.add('ENTERPRISEWITHSCAL_FACULTY','Office 365 (Plan A4) for Faculty')
    $LicenseName.add('ENTERPRISEWITHSCAL_GOV','Microsoft Office 365 (Plan G4) for Government')
    $LicenseName.add('ENTERPRISEWITHSCAL_STUDENT','Office 365 (Plan A4) for Students')
    $LicenseName.add('EOP_ENTERPRISE_FACULTY','Exchange Online Protection for Faculty')
    $LicenseName.add('EQUIVIO_ANALYTICS','Office 365 Advanced eDiscovery')
    $LicenseName.add('ESKLESSWOFFPACK_GOV','Microsoft Office 365 (Plan K2) for Government')
    $LicenseName.add('EXCHANGE_L_STANDARD','Exchange Online (Plan 1)')
    $LicenseName.add('EXCHANGE_S_ARCHIVE_ADDON_GOV','Exchange Online Archiving')
    $LicenseName.add('EXCHANGE_S_DESKLESS','Exchange Online Kiosk')
    $LicenseName.add('EXCHANGE_S_DESKLESS_GOV','Exchange Kiosk')
    $LicenseName.add('EXCHANGE_S_ENTERPRISE_GOV','Exchange Plan 2G')
    $LicenseName.add('EXCHANGE_S_STANDARD_MIDMARKET','Exchange Online (Plan 1)')
    $LicenseName.add('EXCHANGEARCHIVE_ADDON','Exchange Online Archiving For Exchange Online')
    $LicenseName.add('EXCHANGEDESKLESS','Exchange Online Kiosk')
    $LicenseName.add('EXCHANGEENTERPRISE','Exchange Online Plan 2')
    $LicenseName.add('EXCHANGEENTERPRISE_GOV','Microsoft Office 365 Exchange Online (Plan 2) only for Government')
    $LicenseName.add('EXCHANGESTANDARD','Office 365 Exchange Online Only')
    $LicenseName.add('EXCHANGESTANDARD_GOV','Microsoft Office 365 Exchange Online (Plan 1) only for Government')
    $LicenseName.add('EXCHANGESTANDARD_STUDENT','Exchange Online (Plan 1) for Students')
    $LicenseName.add('FLOW_FREE','Microsoft Flow Free')
    $LicenseName.add('FLOW_P1','Microsoft Flow Plan 1')
    $LicenseName.add('FLOW_P2','Microsoft Flow Plan 2')
    $LicenseName.add('INFOPROTECTION_P2','Azure Information Protection Plan 2')
    $LicenseName.add('INTUNE_A','Windows Intune Plan A')
    $LicenseName.add('LITEPACK','Office 365 (Plan P1)')
    $LicenseName.add('MCOEV','Microsoft Phone System')
    $LicenseName.add('MCOLITE','Lync Online (Plan 1)')
    $LicenseName.add('MCOMEETADV','PSTN conferencing')
    $LicenseName.add('MCOPSTN2','Domestic and International Calling Plan')
    $LicenseName.add('MCOSTANDARD','Skype for Business Online Standalone Plan 2')
    $LicenseName.add('MCOSTANDARD_GOV','Lync Plan 2G')
    $LicenseName.add('MCOSTANDARD_MIDMARKET','Lync Online (Plan 1)')
    $LicenseName.add('MFA_PREMIUM','Azure Multi-Factor Authentication')
    $LicenseName.add('O365_BUSINESS','Office 365 Business')
    $LicenseName.add('O365_BUSINESS_ESSENTIALS','Office 365 Business Essentials')
    $LicenseName.add('O365_BUSINESS_PREMIUM','Office 365 Business Premium')
    $LicenseName.add('OFFICE_PRO_PLUS_SUBSCRIPTION_SMBIZ','Office ProPlus')
    $LicenseName.add('OFFICESUBSCRIPTION','Office ProPlus')
    $LicenseName.add('OFFICESUBSCRIPTION_GOV','Office ProPlus GOV')
    $LicenseName.add('OFFICESUBSCRIPTION_STUDENT','Office ProPlus Student Benefit')
    $LicenseName.add('PLANNERSTANDALONE','Planner Standalone')
    $LicenseName.add('POWER_BI_ADDON','Office 365 Power BI Addon')
    $LicenseName.add('POWER_BI_INDIVIDUAL_USE','Power BI Individual User')
    $LicenseName.add('POWER_BI_PRO','Power BI Pro')
    $LicenseName.add('POWER_BI_STANDALONE','Power BI Stand Alone')
    $LicenseName.add('POWER_BI_STANDARD','Power-BI Standard')
    $LicenseName.add('POWERFLOW_P1','Microsoft PowerApps Plan 1')
    $LicenseName.add('POWERFLOW_P2','Microsoft PowerApps Plan 2')
    $LicenseName.add('PROJECT_MADEIRA_PREVIEW_IW_SKU','Dynamics 365 for Financials for IWs')
    $LicenseName.add('PROJECTCLIENT','Project Professional')
    $LicenseName.add('PROJECTESSENTIALS','Project Lite')
    $LicenseName.add('PROJECTONLINE_PLAN_1','Project Online')
    $LicenseName.add('PROJECTONLINE_PLAN_2','Project Online and PRO')
    $LicenseName.add('ProjectPremium','Project Online Premium')
    $LicenseName.add('PROJECTPROFESSIONAL','Project Professional')
    $LicenseName.add('PROJECTWORKMANAGEMENT','Office 365 Planner Preview')
    $LicenseName.add('RIGHTSMANAGEMENT','Rights Management')
    $LicenseName.add('RIGHTSMANAGEMENT_ADHOC','Windows Azure Rights Management')
    $LicenseName.add('RightsManagemnt','Azure Information Protection Plan 1')
    $LicenseName.add('RMS_S_ENTERPRISE','Azure Active Directory Rights Management')
    $LicenseName.add('RMS_S_ENTERPRISE_GOV','Windows Azure Active Directory Rights Management')
    $LicenseName.add('SHAREPOINTDESKLESS','SharePoint Online Kiosk')
    $LicenseName.add('SHAREPOINTDESKLESS_GOV','SharePoint Online Kiosk')
    $LicenseName.add('SHAREPOINTENTERPRISE_GOV','SharePoint Plan 2G')
    $LicenseName.add('SHAREPOINTENTERPRISE_MIDMARKET','SharePoint Online (Plan 1)')
    $LicenseName.add('SHAREPOINTLITE','SharePoint Online (Plan 1)')
    $LicenseName.add('SHAREPOINTSTORAGE','SharePoint storage')
    $LicenseName.add('SHAREPOINTWAC','Office Online')
    $LicenseName.add('SHAREPOINTWAC_GOV','Office Online for Government')
    $LicenseName.add('SPE_E3','Microsoft 365 E3')
    $LicenseName.add('SPE_E5','Microsoft 365 E5')
    $LicenseName.add('SPZA_IW','App Connect')
    $LicenseName.add('STANDARD_B_PILOT','Office 365 (Small Business Preview)')
    $LicenseName.add('STANDARDPACK','Enterprise Plan E1')
    $LicenseName.add('STANDARDPACK_FACULTY','Office 365 (Plan A1) for Faculty')
    $LicenseName.add('STANDARDPACK_GOV','Microsoft Office 365 (Plan G1) for Government')
    $LicenseName.add('STANDARDPACK_STUDENT','Office 365 (Plan A1) for Students')
    $LicenseName.add('STANDARDWOFFPACK','Office 365 (Plan E2)')
    $LicenseName.add('STANDARDWOFFPACK_FACULTY','Office 365 Education E1 for Faculty')
    $LicenseName.add('STANDARDWOFFPACK_GOV','Microsoft Office 365 (Plan G2) for Government')
    $LicenseName.add('STANDARDWOFFPACK_IW_FACULTY','Office 365 Education for Faculty')
    $LicenseName.add('STANDARDWOFFPACK_IW_STUDENT','Office 365 Education for Students')
    $LicenseName.add('STANDARDWOFFPACK_STUDENT','Microsoft Office 365 (Plan A2) for Students')
    $LicenseName.add('STANDARDWOFFPACKPACK_FACULTY','Office 365 (Plan A2) for Faculty')
    $LicenseName.add('STANDARDWOFFPACKPACK_STUDENT','Office 365 (Plan A2) for Students')
    $LicenseName.add('VIDEO_INTEROP','Polycom Skype Meeting Video Interop for Skype for Business')
    $LicenseName.add('VISIOCLIENT','Visio Pro Online')
    $LicenseName.add('VISIOONLINE_PLAN1','Visio Online Plan 1')
    $LicenseName.add('WINDOWS_STORE','Windows Store for Business')
    $LicenseName.add('YAMMER_ENTERPRISE','Yammer Enterprise')
    $LicenseName.add('YAMMER_MIDSIZE','Yammer')
    $LicenseName.add('POWERAPPS_DEV','PowerApps Dev')
        
    $subs = Get-MsolSubscription
    $subcount = $subs.Count
    $subprogress = 1
    LogWrite "Found $subcount License Packs"

    $output = @()
    
    Foreach($subscription in $subs) {
    
        Write-Progress -Activity "Report in Progress" -Status "Processing $subprogress of $subcount – $($ug.displayname)" -percentcomplete ($subprocess/$subcount*100)
    
        $subObj = New-Object PSObject
        $subtype = ""
        $azuresub = ""

        LogWrite "Found Subscription Pack $($subscription.skuPartNumber))" -logonly $true
        
        $subObj | Add-Member NoteProperty -Name "SKU Part Number" -Value $subscription.skupartnumber
        $subObj | Add-Member NoteProperty -Name "License Name" -Value $LicenseName[$subscription.skupartnumber]
        
        #Get Consumed Licenses from AZURE AD Module
        $azuresub = Get-AzureADSubscribedSku |  Where-Object {$_.skupartnumber -eq $subscription.skupartnumber }
        
        $subObj | Add-Member NoteProperty -Name "Total Licenses" -Value $subscription.totallicenses
        $subobj | Add-Member NoteProperty -Name "Consumed Licenses" -value $azuresub.consumedunits
        $subobj | Add-Member NoteProperty -Name "Available" -value ($subscription.totallicenses-$azuresub.consumedunits)

        $subObj | Add-Member NoteProperty -Name "Status" -Value $subscription.status
        $subObj | Add-Member NoteProperty -Name "Is Trial?" -Value $subscription.istrial
        
        if ($subscription.istrial -eq $false) {
            if(($LicenseName[$subscription.skupartnumber] -like "*FREE*") -or ($subscription.nextlifecycledate -eq $null)) {
            $subtype="Free"
            } else {
            $subtype="Purchased"
            }
        } else {
            $subtype = "Trial"
            }

        $subObj | Add-Member NoteProperty -Name "Subscription Type" -Value $subtype
        $subObj | Add-Member NoteProperty -Name "Date Created" -Value $subscription.datecreated
        $subObj | Add-Member NoteProperty -Name "Expiry Date" -Value $subscription.nextlifecycledate
        
        if ($subscription.nextlifecycledate -ne $null) {
            $DaystoExpire=(New-TimeSpan -Start (Get-Date) -End $subscription.nextlifecycledate).Days
            $subObj | Add-Member NoteProperty -Name "Days to Expiry" -Value $DaystoExpire
        }

        $subObj | Add-Member NoteProperty -Name "Object ID" -Value $subscription.objectid
        $subObj | Add-Member NoteProperty -Name "OCP Subscription ID" -Value $subscription.ocpsubscriptionid

        LogWrite "$($subObj)" -ForegroundColor Yellow -LogOnly $true
    
    
    $output += $subObj
    $subprocess ++
        
    }
 
    Write-Progress -Activity "Report in Progress" -Status "Completed" -percentcomplete 100 -Completed
    
    $output |export-csv -Path $CSVfile -NoTypeInformation
    (Get-Content $CSVFile) -replace '(?m)"([^,]*?)"(?=,|$)', '$1' | Set-Content $CSVFile
    
    #Capture the CSV File for Excel Outout
    $csvObj = New-Object PSObject
    $csvobj | Add-Member NoteProperty -Name "CSVFileName" -Value $CSVfile
    $csvobj | Add-Member NoteProperty -Name "SheetName" -Value "License Information"
    $SCRIPT:csvsheets += $csvobj
    LogWrite "Data Collected and stored in CSV"
    LogWrite $CSVfile
    
    }


Function AzureADDevices {

    LogWrite "------------------------------------------" -ForegroundColor Yellow
    
    #Set output file 
    $output = @()
    $CSVfile=".\$($tenantname)-AzureADDevices_$($starttime).csv"
        
    LogWrite "Retrieving Azure AD Device Information"
    
    $Devices = Get-MgBetaDevice -All
    $devicecount = $devices.count
    LogWrite "Found $($devicecount) devices in Azure AD"
    $deviceprogress = 0
    $TimeZone = (Get-TimeZone).Id

    foreach ($device in $devices) {

        Write-Progress -Activity "Report in Progress" -Status "Processing $deviceprogress of $devicecount – $($device.displayname)" -percentcomplete ($deviceprocess/$devicecount*100)
    
        $deviceObj = New-Object PSObject
        
        if(($Device.ApproximateLastSignInDateTime -ne $null))
        {
            $DeviceLastSigninActivity = (New-TimeSpan -Start $Device.ApproximateLastSignInDateTime).Days
        }

        #Check for BitLockerKey Info
        $BitLockerKeyIsPresent = "No"
        try { $BitLockerKeys = Get-MgBetaInformationProtectionBitlockerRecoveryKey -Filter "DeviceId eq '$($Device.DeviceId)'" -ErrorAction SilentlyContinue -ErrorVariable Err }
        catch { logwrite "Unable to retrieve BitLocker Key Information for $($Device.deviceid)" }
        if($BitLockerKeys -ne $null) { $BitLockerKeyIsPresent = "Yes" }


        $DeviceOwners = Get-MgBetaDeviceRegisteredOwner -DeviceId $Device.Id -All |Select-Object -ExpandProperty AdditionalProperties
        $DeviceUsers = Get-MgBetaDeviceRegisteredUser -DeviceId $Device.Id -All |Select-Object -ExpandProperty AdditionalProperties
        $DeviceMemberOf = Get-MgBetaDeviceMemberOf -DeviceId $Device.Id -All |Select-Object -ExpandProperty AdditionalProperties
        $Groups = $DeviceMemberOf|Where-Object {$_.'@odata.type' -eq '#microsoft.graph.group'}
        $AdministrativeUnits = $DeviceMemberOf|Where-Object{$_.'@odata.type' -eq '#microsoft.graph.administrativeUnit'}

        if($device.TrustType -eq "Workplace") { $AzureJoinType="Azure AD Registered" }
        if($device.TrustType -eq "AzureAD") { $AzureJoinType="Azure AD Joined" }
        if($device.TrustType -eq "ServerAD") { $AzureJoinType="Hybrid Azure AD Joined" }

        if($Device.ApproximateLastSignInDateTime -ne $null)
            {
            $DeviceLastSigninDateTime = [System.TimeZoneInfo]::ConvertTimeBySystemTimeZoneId($Device.ApproximateLastSignInDateTime,$TimeZone) 
            $DeviceRegistrationDateTime = [System.TimeZoneInfo]::ConvertTimeBySystemTimeZoneId($Device.RegistrationDateTime,$TimeZone)
            } else {
            $DeviceLastSigninDateTime = "-"
            $DeviceRegistrationDateTime = "-"
            }

        $DeviceExtensionAttributes = $Device.ExtensionAttributes
        $DeviceAttributeArray = @()
        $Attributes = $DeviceExtensionAttributes.psobject.properties |Where-Object {$_.Value -ne $null -and $_.Name -ne "AdditionalProperties"}| select Name,Value
        Foreach($Attribute in $Attributes)
            {
            $DeviceAttributeArray+=$Attribute.Name+":"+$Attribute.Value
            }
        
        $deviceObj | Add-Member NoteProperty -Name "Name" -Value $device.DisplayName
        $deviceObj | Add-Member NoteProperty -Name "Enabled" -Value $device.AccountEnabled
        $deviceObj | Add-Member NoteProperty -Name "Join Type" -Value $AzureJoinType
        $deviceObj | Add-Member NoteProperty -Name "OS" -Value $device.OperatingSystem
        $deviceObj | Add-Member NoteProperty -Name "OS Version" -Value $device.OperatingSystemVersion
        $deviceObj | Add-Member NoteProperty -Name "Device Owners" -Value =(@($DeviceOwners.userPrincipalName) -join ',')
        $deviceObj | Add-Member NoteProperty -Name "Device Users" -Value =(@($DeviceUsers.userPrincipalName)-join ',')
        $deviceObj | Add-Member NoteProperty -Name "Is Managed" -Value $device.IsManaged
        $deviceObj | Add-Member NoteProperty -Name "Management Type" -Value $device.ManagementType
        $deviceObj | Add-Member NoteProperty -Name "Is Compliant" -Value $device.IsCompliant
        $deviceObj | Add-Member NoteProperty -Name "Registration Date/Time" -Value $DeviceRegistrationDateTime
        $deviceObj | Add-Member NoteProperty -Name "Last Signin Date/Time" -Value $DeviceLastSigninDateTime
        $deviceObj | Add-Member NoteProperty -Name "Inactive Days" -Value $DeviceLastSigninActivity
        $deviceObj | Add-Member NoteProperty -Name "Groups" -Value (@($Groups.displayName) -join ',')
        $deviceObj | Add-Member NoteProperty -Name "Administrative Units" -Value (@($AdministrativeUnits.displayName) -join ',')
        $deviceObj | Add-Member NoteProperty -Name "Device ID" -value $device.DeviceId
        $deviceObj | Add-Member NoteProperty -Name "Object ID" -value $device.Id
        $deviceObj | Add-Member NoteProperty -Name "BitLocker Encrypted" -Value $BitLockerKeyIsPresent
        $deviceObj | Add-Member NoteProperty -Name "Extension Attributes" -value =(@($AttributeArray)| Out-String).Trim()
        
        LogWrite "$($deviceObj)" -ForegroundColor Yellow -LogOnly $true
    
    $output += $deviceObj
    $deviceprocess ++
        
    }
 
    Write-Progress -Activity "Report in Progress" -Status "Completed" -percentcomplete 100 -Completed
    
    $output |export-csv -Path $CSVfile -NoTypeInformation
    (Get-Content $CSVFile) -replace '(?m)"([^,]*?)"(?=,|$)', '$1' | Set-Content $CSVFile
    
    #Capture the CSV File for Excel Outout
    $csvObj = New-Object PSObject
    $csvobj | Add-Member NoteProperty -Name "CSVFileName" -Value $CSVfile
    $csvobj | Add-Member NoteProperty -Name "SheetName" -Value "Azure AD Devices"
    $SCRIPT:csvsheets += $csvobj
    LogWrite "Data Collected and stored in CSV"
    LogWrite $CSVfile
    
}


Function PasswordExpiryDetails {

    LogWrite "------------------------------------------" -ForegroundColor Yellow
    
    #Set output file 
    $output = @()
    $PwdPolicy=@{}
    $CSVfile=".\$($tenantname)-PasswordExpiry_$($starttime).csv"
        
    LogWrite "Retrieving Password Expiry Information"
    
    #Getting Password Policy for the entire domain
    $pwdDomains = Get-MgBetaDomain
    foreach($pwdDomain in $pwdDomains) {
        #Check for federated domain
        if($pwdDomain.AuthenticationType -eq "Federated") { $PwdValidity = 0 } else {
            $PwdValidity = $Domain.PasswordValidityPeriodInDays
            if($PwdValidity -eq $null)
            {
                $PwdValidity = 90
            }
        }
        $PwdPolicy.Add($pwdDomain.Id,$PwdValidity)
    }

    
    $pwdusers = Get-MgBetaUser -All -Property DisplayName,UserPrincipalName,LastPasswordChangeDateTime,PasswordPolicies,AssignedLicenses,AccountEnabled

    foreach ($pwduser in $pwdusers) {

     $pwdObj = New-Object PSObject


     $pwdUPN = $pwduser.userprincipalname
     #Check for External User
     if($pwdUPN -like "*#EXT#*") { $pwdExternalUser = "Yes" } else { $pwdExternalUser = "No" }
     
          #Check Password Last Change Date/Time
     $PwdLastChange = $pwduser.LastPasswordChangeDateTime
    
     #Check Password Policies
     $PwdPolicies = $pwduser.PasswordPolicies
    
     #Lookup Validity Period for the User
     $pwdUserDomain= $UPN -Split "@" | Select-Object -Last 1 
     $userPwdValidityPeriod=$PwdPolicy[$pwdUserDomain]
    
     #Check for Pwd never expires set from pwd policy
     $Federated = $false
     if([int]$userPwdValidityPeriod -eq 2147483647)
        {
            $PwdExpireIn = "Never Expires"
            $PwdExpiryDate = "-"
            $PwdExpiresIn = "-"
        }
        elseif($userPwdValidityPeriod -eq 0)
        {
            $Federated = $true
            $PwdExpireIn = "Insufficient data in M365"
            $PwdExpiryDate = "-"
            $PwdExpiresIn = "-"
        }
        elseif($PwdPolicies -eq "none" -or $PwdPolicies -eq "DisableStrongPassword")
        {
            $PwdExpiryDate = $PwdLastChange.AddDays($PwdValidityPeriod)
            $PwdExpiresIn = (New-TimeSpan -Start (Get-Date) -End $PwdExpiryDate).Days
            if($PwdExpiresIn -gt 0)
            {
                $PwdExpireIn = "Will expire in $PwdExpiresIn days"
            }
            elseif($PwdExpiresIn -lt 0)
            {
            $PwdExpireIn = $PwdExpiresIn * (-1)
            $PwdExpireIn = "Expired $PwdExpireIn days ago"
            }
            else
            {
            $PwdExpireIn = "Today"
            }
        }
        else
        {
            $PwdExpireIn = "Never Expires"
            $PwdExpiryDate = "-"
            $PwdExpiresIn = "-"
        }

        #Calculating Password days since last set
        $PwdSinceLastSet = (New-TimeSpan -Start $PwdLastChange).Days


     $pwdObj | Add-Member NoteProperty -Name "Display Name" -Value $pwduser.DisplayName
     $pwdObj | Add-Member NoteProperty -Name "User Principal Name" -Value $pwdUPN
     $pwdObj | Add-Member NoteProperty -Name "External User" -Value $pwdExternalUser
     
     $pwdObj | Add-Member NoteProperty -Name "Password Last Change" -Value $PwdLastChange
     $pwdObj | Add-Member NoteProperty -Name "Days Since Password Last Set" -Value $PwdSinceLastSet

     $pwdObj | Add-Member NoteProperty -Name "Password Policies" -Value $PwdPolicies
     $pwdObj | Add-Member NoteProperty -Name "Expire In" -Value $PwdExpireIn
     $pwdObj | Add-Member NoteProperty -Name "Expiry Date" -Value $PwdExpiryDate
     $pwdObj | Add-Member NoteProperty -Name "Days - Expires In" -Value $PwdExpiresIn
     $pwdObj | Add-Member NoteProperty -Name "Federated?" -Value $Federated

     $output += $pwdObj

     LogWrite "$($pwdobj)" -ForegroundColor Yellow -LogOnly $true
    
    } 
 
    $output | export-csv -Path $CSVfile -NoTypeInformation
    (Get-Content $CSVFile) -replace '(?m)"([^,]*?)"(?=,|$)', '$1' | Set-Content $CSVFile
    
    #Capture the CSV File for Excel Outout
    $csvObj = New-Object PSObject
    $csvobj | Add-Member NoteProperty -Name "CSVFileName" -Value $CSVfile
    $csvobj | Add-Member NoteProperty -Name "SheetName" -Value "Password Details"
    $SCRIPT:csvsheets += $csvobj
    LogWrite "Data Collected and stored in CSV"
    LogWrite $CSVfile
    
}

 
    
Function CSVToExcel {

    write-host "Listing CSV Output"
    
    foreach ($csv in $csvsheets) {
    write-host "CSVFilename: $($csv.csvfilename)"
    write-host "SheetName: $($csv.sheetname)"
        }
    write-host "CSV Output Finished"

    #Create the Initial Workbook
    $global:outputXLSX=$scriptlocation + "\M365TenantReport-$($tenantname)_$($starttime).xlsx"
         
    ### Create a new Excel Workbook with one empty sheet
    $excel = New-Object -ComObject excel.application 
    #$excel.visible = $true
    #Track which worksheet we are on
    $wsref = 1
    $workbook = $excel.Workbooks.Add(1)
    $workbook.worksheets.item(1).name = "Empty"
    
    
    #Go through each entry in the CSVSheets Array and Create Sheets, bring in data
    foreach ($csv in $csvsheets) {

        $workbook.Worksheets.Add()
        $inputcsv = $scriptlocation + "\" + $csv.csvfilename
        $worksheet = $workbook.worksheets.Item(1)
        $workbook.WorkSheets.item(1).Name = $csv.sheetname

        ### Build the QueryTables.Add command
        ### QueryTables does the same as when clicking "Data » From Text" in Excel
        $TxtConnector = ("TEXT;" + $inputCSV)
        $Connector = $worksheet.QueryTables.add($TxtConnector,$worksheet.Range("A1"))
        $query = $worksheet.QueryTables.item($Connector.name)
    
        ### Set the delimiter (, or ;) according to your regional settings
        $query.TextFileOtherDelimiter = $Excel.Application.International(5)
    
        ### Set the format to delimited and text for every column
        ### A trick to create an array of 2s is used with the preceding comma
        $query.TextFileParseType  = 1
        #$query.TextFileColumnDataTypes = ,2 * $worksheet.Cells.Columns.Count
        $query.AdjustColumnWidth = 1

        #Format the Top Row
        $worksheet.cells.range("a1","az1").font.bold=$true
        $worksheet.cells.range("a1","az1").interior.colorindex=17
        $worksheet.rows.item("2:2").select()
        $excel.activewindow.freezepanes = $true
        $worksheet.cells.range("A2").select()

    
        ### Execute & delete the import query
        $query.Refresh()
        $query.Delete()
        $wsref++
        write-host "WSRef: $wsref - Sheet: $($csv.sheetname)"

        }

        ### Save & close the Workbook as XLSX. Change the output extension for Excel 2003
        $Workbook.SaveAs($outputXLSX,51)
        $excel.Quit()

        write-host "Excel Sheet Created - $outputxlsx"



}

Function Get-RandomM365Password {
    
    $length=8

    $charSet1 = 'abcdefghjkmnpqrstuvwxyz'.ToCharArray()
    $charSet2 = 'ABCDEFGHJKMNPQRSTUVWXYZ'.ToCharArray()
    $charSet3 = '123456789'.ToCharArray()
    
    $rng = New-Object System.Security.Cryptography.RNGCryptoServiceProvider
    $bytes = New-Object byte[]($length)
 
    $rng.GetBytes($bytes)
 
    $result = New-Object char[]($length)
 
    for ($i = 0 ; $i -lt 1 ; $i++) {
        $result[$i] = $charSet2[$bytes[$i]%$charSet1.Length]
    }

    for ($i = 1 ; $i -lt 3 ; $i++) {
        $result[$i] = $charSet1[$bytes[$i]%$charSet2.Length]
    }

    for ($i = 3 ; $i -lt 8 ; $i++) {
        $result[$i] = $charSet3[$bytes[$i]%$charSet3.Length]
    }
    
    return (-join $result)
}

Function AddPSCodeToExcel {

    Write-Host "`nAdding to Report: " $outputxlsx -ForegroundColor Yellow
    Write-Host "Total Lines in Report: " $mbtotallines -foregroundColor Yellow
    Write-Host "`nIdentity Creation Options:" -ForegroundColor Magenta
    Write-Host "  1. Create Mail Contact" -ForegroundColor Green
    Write-Host "  2. Create Mail User" -ForegroundColor Green
    Write-Host "  3. Create Mail User - with Mapped Exchange GUID/LegacyDN for MRS Migration" -ForegroundColor Green
    Write-Host "  4. Create MailBox User" -ForegroundColor Green
    
    if($outputxlsx -eq "OUTPUTXLSX" ) {
        write-host "The Main Report has not been run. Please use Option 'Z' before running this option"
        $empty = read-host "Please Enter to Continue "
        return
        }

    $creationtype = Read-Host "Please Select Identity Creation Option"
    $targetUPNsuffix = read-host "`nTarget UPN Suffix (eg. contoso.com) "
    $targetTenantID = read-host "`nTarget Tenant ID (eg. targettenant.onmicrosoft.com) "

    write-host "Opening XLSX File: $outputxlsx" 

    $excel = New-Object -ComObject excel.application
    $excel.DisplayAlerts = $false
    $excel.visible = $true
    $WorkBook = $Excel.Workbooks.Open($outputxlsx)
    $WorkSheet = $WorkBook.Sheets.Item("Mailboxes")

    switch($creationtype) {
    1 {
        write-host "Creating PS Code for MailContact in XLSX Output"
        $worksheet.columns.item(33).rows.item(1)="First Name"
        $worksheet.columns.item(34).rows.item(1)="Last Name"
        $worksheet.columns.item(35).rows.item(1)="UPN Suffix"
        $worksheet.columns.item(36).rows.item(1)="Identity"
        $worksheet.columns.item(37).rows.item(1)="A/C Password"
        $worksheet.columns.item(38).rows.item(1)="Create Mail Contact PS Command"
        $worksheet.columns.item(39).rows.item(1)="Set Email Address PS Command"
        for ($i = 2 ; $i -lt $mbtotallines+2 ; $i++) {
            $usertype = $Worksheet.Columns.Item(5).Rows.Item($i).Text
            if ($usertype -eq "UserMailbox") {
                $firstname = "=LEFT(A"+$i+",FIND("" "",A"+$i+")-1)"
                $lastname = "=MID(A"+$i+",FIND("" "",A"+$i+")+1,200)"
                $WorkSheet.Columns.Item(33).Rows.Item($i) = $firstname
                $WorkSheet.Columns.Item(34).Rows.Item($i) = $lastname
                $WorkSheet.Columns.Item(35).Rows.Item($i) = $targetUPNsuffix
                $PSCommand1 = "=""New-MailContact -FirstName """"""&AG"+$i+"&"""""" -LastName """"""&AH"+$i+"&"""""" -DisplayName """"""&A"+$i+"&"""""" -ExternalEmailAddress ""&B"+$i+"&"" -Name """"""&A"+$i+"&"""""""""
                $PSCommand2 = "=""Set-MailContact -Identity """"""&A"+$i+"&"""""" -EmailAddresses "" & LEFT(B"+$i+",FIND(""@"",B"+$i+")-1) & ""@"" &AI"+$i+"&"""""
                $worksheet.columns.item(36).rows.item($i) = "=LEFT(B"+$i+",FIND(""@"",B"+$i+")-1) & ""@"" &AI"+$i
                $WorkSheet.Columns.Item(37).Rows.Item($i) = "N/A"
                $WorkSheet.Columns.Item(38).Rows.Item($i) = $PSCommand1
                $WorkSheet.Columns.Item(39).Rows.Item($i) = $PSCommand2
                $WorkSheet.Columns.Item(40).Rows.Item($i) = ""
            }
        }
    }

    2 {
        write-host "Creating PS Code for Mail User in XLSX Output"
        $worksheet.columns.item(33).rows.item(1)="First Name"
        $worksheet.columns.item(34).rows.item(1)="Last Name"
        $worksheet.columns.item(35).rows.item(1)="UPN Suffix"
        $worksheet.columns.item(36).rows.item(1)="Identity"
        $worksheet.columns.item(37).rows.item(1)="A/C Password"
        $worksheet.columns.item(38).rows.item(1)="Create Mail User PS Command"
        for ($i = 2 ; $i -lt $mbtotallines+2 ; $i++) {
            $usertype = $Worksheet.Columns.Item(5).Rows.Item($i).Text
            if ($usertype -eq "UserMailbox") {
                $randompassword = get-randomm365password
            
                $firstname = "=LEFT(A"+$i+",FIND("" "",A"+$i+")-1)"
                $lastname = "=MID(A"+$i+",FIND("" "",A"+$i+")+1,200)"
                $WorkSheet.Columns.Item(33).Rows.Item($i) = $firstname
                $WorkSheet.Columns.Item(34).Rows.Item($i) = $lastname
                $WorkSheet.Columns.Item(35).Rows.Item($i) = $targetUPNsuffix
                $worksheet.columns.item(36).rows.item($i) = "=LEFT(B"+$i+",FIND(""@"",B"+$i+")-1) & ""@"" &AI"+$i
                $WorkSheet.Columns.Item(37).Rows.Item($i) = $randompassword
                
                $PSCommand1 = "=""New-MailUser -DisplayName """"""&A"+$i+"&"""""" -Name """"""&A"+$i+"&""""""  -ExternalEmailAddress ""&B"+$i+"&"" -MicrosoftOnlineServicesID "" & LEFT(B"+$i+",FIND(""@"",B"+$i+")-1) & ""@"" &AI"+$i+"&"" -PrimarySMTPAddress "" & LEFT(B"+$i+",FIND(""@"",B"+$i+")-1) & ""@"" &AI"+$i+"&"" -Password (ConvertTo-SecureString -String """"""&AK"+$i+"&"""""" -AsPlainText -Force)"""
                $WorkSheet.Columns.Item(38).Rows.Item($i) = $PSCommand1
                $WorkSheet.Columns.Item(39).Rows.Item($i) = ""
                $WorkSheet.Columns.Item(40).Rows.Item($i) = ""
            }
        }

    }

    3 {
        write-host "Creating PS Code for Mail User with ExchangeGUID & Legacy DN in XLSX Output"
        $worksheet.columns.item(33).rows.item(1)="First Name"
        $worksheet.columns.item(34).rows.item(1)="Last Name"
        $worksheet.columns.item(35).rows.item(1)="UPN Suffix"
        $worksheet.columns.item(36).rows.item(1)="Identity"
        $worksheet.columns.item(37).rows.item(1)="A/C Password"
        $worksheet.columns.item(38).rows.item(1)="Create Mail User PS Command"
        $worksheet.columns.item(39).rows.item(1)="Set ExchangeGUID PS Command"
        $worksheet.columns.item(40).rows.item(1)="Set LegacyDN PS Command"
        $worksheet.columns.item(41).rows.item(1)="Add Alias for Target Tenant PS Command"

        for ($i = 2 ; $i -lt $mbtotallines+2 ; $i++) {
            $usertype = $Worksheet.Columns.Item(5).Rows.Item($i).Text
            if ($usertype -eq "UserMailbox") {
                $randompassword = get-randomm365password
                
                $firstname = "=LEFT(A"+$i+",FIND("" "",A"+$i+")-1)"
                $lastname = "=MID(A"+$i+",FIND("" "",A"+$i+")+1,200)"
                $WorkSheet.Columns.Item(33).Rows.Item($i) = $firstname
                $WorkSheet.Columns.Item(34).Rows.Item($i) = $lastname
                $WorkSheet.Columns.Item(35).Rows.Item($i) = $targetUPNsuffix
                $WorkSheet.Columns.Item(37).Rows.Item($i) = $randompassword
            
                $PSCommand1 = "=""New-MailUser -DisplayName """"""&A"+$i+"&"""""" -Name """"""&A"+$i+"&""""""  -ExternalEmailAddress ""&B"+$i+"&"" -MicrosoftOnlineServicesID "" & LEFT(B"+$i+",FIND(""@"",B"+$i+")-1) & ""@"" &AI"+$i+"&"" -PrimarySMTPAddress "" & LEFT(B"+$i+",FIND(""@"",B"+$i+")-1) & ""@"" &AI"+$i+"&"" -Password (ConvertTo-SecureString -String """"""&AK"+$i+"&"""""" -AsPlainText -Force)"""
                $WorkSheet.Columns.Item(38).Rows.Item($i) = $PSCommand1

                $PSCommand2 = "=""Set-MailUser -Identity "" & LEFT(B"+$i+",FIND(""@"",B"+$i+")-1) & ""@"" &AI"+$i+"&"" -ExchangeGUID ""&F"+$i+"&"""""
                $WorkSheet.Columns.Item(39).Rows.Item($i) = $PSCommand2

                $PSCommand3 = "=""Set-MailUser -Identity "" & LEFT(B"+$i+",FIND(""@"",B"+$i+")-1) & ""@"" &AI"+$i+"&"" -EmailAddresses @{add=""&"" """"X500:""&AF"+$i+"&""""""}"""
                $WorkSheet.Columns.Item(40).Rows.Item($i) = $PSCommand3

                $PSCommand4 = "=""Set-MailUser -Identity "" & LEFT(B"+$i+",FIND(""@"",B"+$i+")-1) & ""@"" &AI"+$i+"&"" -EmailAddresses @{add=""&"" """"""& LEFT(B"+$i+",FIND(""@"",B"+$i+")-1) & ""@"+$targettenantid+"""""}"""
                $WorkSheet.Columns.Item(41).Rows.Item($i) = $PSCommand4

                $worksheet.columns.item(36).rows.item($i) = "=LEFT(B"+$i+",FIND(""@"",B"+$i+")-1) & ""@"" &AI"+$i
            }
        }
    }

    4 {
        write-host "Creating PS Code for MailBox User in XLSX Output"

        $worksheet.columns.item(33).rows.item(1)="First Name"
        $worksheet.columns.item(34).rows.item(1)="Last Name"
        $worksheet.columns.item(35).rows.item(1)="UPN Suffix"
        $worksheet.columns.item(36).rows.item(1)="Identity" 
        $worksheet.columns.item(37).rows.item(1)="A/C Password"
        $worksheet.columns.item(38).rows.item(1)="Create MailBox User PS Command"

        for ($i = 2 ; $i -lt $mbtotallines+2 ; $i++) {
            $usertype = $Worksheet.Columns.Item(5).Rows.Item($i).Text
            if ($usertype -eq "UserMailbox") {

                $randompassword = get-randomm365password
            
                $firstname = "=LEFT(A"+$i+",FIND("" "",A"+$i+")-1)"
                $lastname = "=MID(A"+$i+",FIND("" "",A"+$i+")+1,200)"
                $WorkSheet.Columns.Item(33).Rows.Item($i) = $firstname
                $WorkSheet.Columns.Item(34).Rows.Item($i) = $lastname
                $WorkSheet.Columns.Item(35).Rows.Item($i) = $targetUPNsuffix
                $worksheet.columns.item(36).rows.item($i) = "=LEFT(B"+$i+",FIND(""@"",B"+$i+")-1) & ""@"" &AI"+$i
                $WorkSheet.Columns.Item(37).Rows.Item($i) = $randompassword
                $PSCommand1 = "=""New-MailBox -DisplayName """"""&A"+$i+"&"""""" -Name """"""&A"+$i+"&"""""" -FirstName """"""&AG"+$i+"&"""""" -LastName """"""&AH"+$i+"&"""""" -Alias """"""&D"+$i+"&"""""" -MicrosoftOnlineServicesID "" & LEFT(B"+$i+",FIND(""@"",B"+$i+")-1) & ""@"" &AI"+$i+"&"" -PrimarySMTPAddress "" & LEFT(B"+$i+",FIND(""@"",B"+$i+")-1) & ""@"" &AI"+$i+"&"" -Password (ConvertTo-SecureString -String """"""&AK"+$i+"&"""""" -AsPlainText -Force)"""
                $WorkSheet.Columns.Item(38).Rows.Item($i) = $PSCommand1
                $WorkSheet.Columns.Item(39).Rows.Item($i) = ""
                $WorkSheet.Columns.Item(40).Rows.Item($i) = ""
            }
        }
    }

}


    
    write-host "Saving XLSX File: $outputxlsx" 
    $Workbook.Save()
    $excel.Quit()

}






Do {
 if($Action -eq "")
 {
 
LogWrite "-----------------------------------------------------------------" -ForegroundColor Green
LogWrite "M365 Discovery Script - $($scriptversion)" -ForegroundColor Green  
LogWrite "-----------------------------------------------------------------" -ForegroundColor Green
 write-host ""
 write-host "Script Location and Reports - $scriptlocation" -ForegroundColor Green
 write-host ""
 write-host "The Discovery Script no longer requires the tenant name to be entered. It will pick it up automatically." -foregroundColor White
 Write-Host  ""
 Write-Host  "Script Admin Tasks" -ForegroundColor Cyan
 Write-Host  "    A.  Check and Install PowerShell modules" -foregroundcolor Yellow
 Write-Host  "`nMicrosoft 365 Full Discovery Report" -ForegroundColor Cyan
 Write-Host  "    Z.  FULL DISCOVERY REPORT with XLSX Output - Reports B,C,D,E,F,G & H" -ForegroundColor Yellow
 Write-Host  "    ZZ. Add PS Code to Output Sheet for Creation of Objects in the Target M365 environment" -foregroundcolor Yellow
 Write-Host  "`nMicrosoft 365 Individual CSV Outputs" -ForegroundColor Cyan
 Write-Host  "    B.  Exchange Online Mailbox Report" -ForegroundColor Yellow
 Write-Host  "    C.  OneDrive Usage/Size Report" -ForegroundColor Yellow
 Write-Host  "    D.  SharePoint Size Report" -ForegroundColor Yellow
 Write-Host  "    E.  Teams Reports" -ForegroundColor Yellow
 Write-Host  "    F.  Exchange Online Mailbox & OneDrive Combined Report" -ForegroundColor Yellow
 Write-Host  "    G.  User Listing with MFA Status" -ForegroundColor Yellow
 Write-Host  "    H.  Distribution Lists, Contacts, Guest Accounts, Unified Groups, Security Groups, Public Folders, License Info, Azure AD Devices, Password Details" -ForegroundColor Yellow
 Write-Host  "`nMicrosoft 365 ORCA Report" -ForegroundColor Cyan
 Write-Host  "    I.  Run the M365 ORCA (Office365 Recommended Configuration Analyzer)" -ForegroundColor Yellow
 Write-Host  "    K.  Run the M365 MCCA (Microsoft Compliance Configuration Analyzer)" -ForegroundColor Yellow
 Write-Host  "`nExchange On Premises Reports" -ForegroundColor Cyan
 Write-Host  "    J.  Exchange On Premises Mailbox Report" -ForegroundColor Yellow
 Write-Host  "`nExit Script" -ForegroundColor Cyan
 Write-Host  "    X.  Exit" -ForegroundColor Yellow
 Write-Host ""
 $i = Read-Host 'Please choose the action to continue' 
 }
 else
 {
  $i=$Action
 }

 Switch ($i) {
 
A {
    #Check PowerShell Modules    
    CheckPSModules
    }

B {
    #Mailbox Report
    GetTenantID
    ConnectToM365EXO
    MailboxReport "ODNo" "No"
    }

C {
    #OneDrive Report

    GetTenantID
    ConnectToM365SPO
    OneDriveReport
        }

D {
    #SharePoint Report
    GetTenantID
    ConnectToM365SPO
    SharePointReport
        }

E {
    #Teams Reports
    GetTenantID
    ConnectToM365Teams
    ConnectToM365SPO
    TeamsReport $tenantname
}

F {
    #Mailbox/OneDrive Report
    GetTenantID
    ConnectToM365EXO
    ConnectToM365SPO
    MailboxReport "ODYes" "No"
    }

G {
    #MFA Report
    GetTenantID
    ConnectToM365EXO
    MFAReport
}

H {
    #Distribution Lists, Contacts, Guest Accounts
    GetTenantID
    ConnecttoMsGraph
    ConnectToM365EXO
    AzureADDevices
    PasswordExpiryDetails
    DLReport
    ContactReport
    GuestReport
    UnifiedGroups
    SecurityGroups
    PublicFolders
    LicenseInformation
    Domains
}

I {
    #Run the ORCA Report
    ConnectToM365EXOOnly
    RunORCAReport
}

K {
    #Run the MCCA Report
    ConnectToM365EXOOnly
    RunMCCAReport
}

Z {
    #Z - Run all modules
    GetTenantID
    ConnecttoMsGraph
    ConnectToM365EXO
    ConnectToM365SPO
    ConnectToM365Teams
    UnifiedGroups
    SecurityGroups
    PublicFolders
    DLReport
    ContactReport
    GuestReport
    MFAReport
    TeamsReport $tenantname
    TenantDomains
    LicenseInformation
    AzureADDevices
    PasswordExpiryDetails
    OneDriveReport
    SharePointReport
    SharePointLibraryReport
    $rep = MailboxReport "ODYes" "No"
    CSVToExcel
}

ZZ {
    #Option ZZ - Add PS Code to Excel
    AddPSCodeToExcel
    }


J {
    #Exchange On Premises Report - Mailbox Report
    $rep = MailboxReport "ODNo" "Yes"
    }

   }
   if($Action -ne "")
   {exit}

}
  While ($i -ne "X")
  Clear-Host
 