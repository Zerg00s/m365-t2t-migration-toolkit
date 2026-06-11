# ========================================================================= #
# Generates the report on all home pages for classic site collections
# Sub-sites are included in the report.
# ========================================================================= #

$ErrorActionPreference = "Stop"

# Prerequisites
# Install-Module -Name Microsoft.Online.SharePoint.PowerShell -Scope CurrentUser
# Install-Module -Name PnP.PowerShell -Force -AllowClobber -Scope CurrentUser
# Make sure you have an Azure App Registration with the SharePoint "Sites.FullControl.All" Permission.
# Your Azure App Registration needs to have a certificate. The pfx Certificate needs to be installed to your local cert store
# You will need to use the the certificate thumbnail to authenticate.

# Note
# The latest version of the PnP.PowerShell does not support client secret authentication. You will need the certificate to run 
# the script in the unattended mode

# ========================================================================= #
#                           VARIABLES
# ========================================================================= #
$AdminSiteUrl = "https://contoso-admin.sharepoint.com/"
$TenantId = 'contoso.onmicrosoft.com'
$ClientId = '24125005-3bb3-4dc0-a6c9-7c0de6be9195'
$CertificateThumbprint = 'E460038B2D11768CC74DFFF40CF70EEAEF55D740'
# CSV file path
$csvFilePath = "C:\Temp\All Home Pages - Classic Team Sites Report.csv"
# ========================================================================= #

# Ensure the Temp folder exists
if (!(Test-Path -Path "C:\Temp")) {
    New-Item -ItemType Directory -Path "C:\Temp" -Force | Out-Null
}

# Initialize a list to store the web information
$webInfoList = @()

Import-Module microsoft.online.sharepoint.powershell -UseWindowsPowerShell
Connect-SPOService -Url $AdminSiteUrl

# List of all classic collections in the tenant excluding OneDrive sites
$Sites = Get-SPOSite -Limit All -Template 'STS#0' 

for($i = 0; $i -lt $Sites.Count; $i++){
    $site = $Sites[$i]
    Write-Output "$($i + 1 ) / $($Sites.Count) Site URL: $($Site.Url )" 

    try {
        Connect-PnPOnline -Url $site.Url -ClientId $ClientId -thumbprint $CertificateThumbprint -Tenant $TenantId

        # Get the home page
        $web = Get-PnPWeb
        $homePage = Get-PnPHomePage # -ErrorAction SilentlyContinue
        if($homePage -eq "default.aspx"){
            # Create a custom object with web information
            $webInfo = [PSCustomObject]@{
                SiteCollectionUrl = $site.Url
                WebUrl = $web.Url
                WebTitle = $web.Title
                WebTemplate = $web.Template
                WebId = $web.Id
                Created = $web.Created
                LastItemModifiedDate = $web.LastItemModifiedDate
                HomePage = $homePage
            }
            
            # Add the web info to the list
            $webInfoList += $webInfo
            Write-Output $webInfo
            
            Write-Output "Found web with default.aspx homepage: $($web.Url)"
        }
        
        # Get all webs in the site collection 
        $webs = Get-PnPSubWeb -Recurse # -Includes Url, Title, Template, Id, LastItemUserModifiedDate, LastItemModifiedDate, Created, LastItemUserCreatedDate
    
        # For each web, get the home page
        foreach($web in $webs){
            try {
                $homePage = Get-PnPHomePage -Web $web.Url # -ErrorAction SilentlyContinue
                if($homePage -eq "default.aspx"){
                    # Create a custom object with web information
                    $webInfo = [PSCustomObject]@{
                        SiteCollectionUrl = $site.Url
                        WebUrl = $web.Url
                        WebTitle = $web.Title
                        WebTemplate = $web.Template
                        WebId = $web.Id
                        Created = $web.Created
                        LastItemModifiedDate = $web.LastItemModifiedDate
                        HomePage = $homePage
                    }
                    
                    # Add the web info to the list
                    Write-Output $webInfo
                    $webInfoList += $webInfo
                    
                    Write-Output "Found web with default.aspx homepage: $($web.Url)"
                }
                }catch {
                Write-Warning "Error processing web $($web.Url): $_"
            }
        }
    } catch {
        Write-Warning "Error connecting to site $($site.Url): $_"
    }
}

# Export the list to a CSV file if any webs with default.aspx were found
if ($webInfoList.Count -gt 0) {
    try {
        # Create directory if it doesn't exist
        $csvDirectory = Split-Path -Path $csvFilePath -Parent
        if (!(Test-Path -Path $csvDirectory)) {
            New-Item -ItemType Directory -Path $csvDirectory -Force | Out-Null
        }
        
        # Export to CSV
        $webInfoList | Export-Csv -Path $csvFilePath -NoTypeInformation -Encoding UTF8
        Write-Output "Web information exported to $csvFilePath"
        Write-Output "Total webs with default.aspx homepage: $($webInfoList.Count)"
    }  catch {
        Write-Error "Error exporting to CSV: $_"
    }
}else {
    Write-Output "No webs with default.aspx homepage were found."
}

# Disconnect from SharePoint Online
# Disconnect-PnPOnline
# Disconnect-SPOService

Write-Output "Script completed."

Start-process $csvFilePath

