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
$TenantId = 'contoso.onmicrosoft.com'
$ClientId = '24125005-3bb3-4dc0-a6c9-7c0de6be9195'
$CertificateThumbprint = 'E460038B2D11768CC74DFFF40CF70EEAEF55D740'
# CSV file path
$csvFilePath = "C:\Temp\InfoPath Lists.csv"
# ========================================================================= #

# Ensure the Temp folder exists
if (!(Test-Path -Path "C:\Temp")) {
    New-Item -ItemType Directory -Path "C:\Temp" -Force | Out-Null
}

$SiteUrl = 'https://contoso.sharepoint.com/sites/Dashboard-Communication/' 
Connect-PnPOnline -Url $SiteUrl  -ClientId $ClientId -thumbprint $CertificateThumbprint -Tenant $TenantId

$site = Get-PnPSite -Includes RootWeb.Webs

# Prepare an array to hold all webs
$allWebs = @()

# Function to recursively collect all webs
Function Get-AllWebs($web) {
    $script:allWebs += $web
    $subWebs = Get-PnPWeb -Identity $web -Includes Webs
    foreach ($subWeb in $subWebs.Webs) {
        Get-AllWebs $subWeb
    }
}

# Get the root web
$rootWeb = Get-PnPWeb -Identity $site.RootWeb.Id

# Start the recursion from the root web
Get-AllWebs $rootWeb

# Prepare an array to hold the results
$customizedLists = @()

# Iterate through all collected webs
for ($i = 0; $i -lt $allWebs.count; $i++) {
    $web = $allWebs[$i]
    Write-Host "$($i+1) / $($allWebs.count) | Processing web: $($web.Url)"
    
    # Get all lists in the web
    Connect-PnPOnline -Url  $web.Url -ClientId $ClientId -thumbprint $CertificateThumbprint -Tenant $TenantId

    $lists = Get-PnPList -Includes DefaultNewFormUrl,ItemCount,Created,Title,LastItemModifiedDate,Hidden
    
    for ($k = 0; $k -lt $lists.count; $k++) {
        # $k = 23
        $list = $lists[$k]
        Write-Host "`t $($k+1) / $($lists.count) | List: $($list.Title)" -ForegroundColor Cyan
        if($list.Hidden){
            continue
        }
        # Load the Forms collection of the list
        $forms = Get-PnPProperty -ClientObject $list -Property Forms
                
        $hasCustomizedForm = $false
        
        foreach ($form in $forms) {
            if ($form.ServerRelativeUrl -match "ifs.aspx") {
                $hasCustomizedForm = $true
                break
            }
        }
        
        if ($hasCustomizedForm) {
            Write-Host "`tCustomized form found" -ForegroundColor Red

            $baseUrl = "http://" + ([System.Uri] $web.Url).Host
            # Construct the full List URL
            $fullListUrl = $baseUrl + $list.DefaultViewUrl
            
            $customizedLists += [PSCustomObject]@{
                SiteUrl       = $site.Url
                WebUrl        = $web.Url
                ListTitle     = $list.Title
                ListUrl       = $fullListUrl
                ItemCount     = $list.ItemCount
                LastModified  = $list.LastItemModifiedDate
                Created       = $list.Created  
                              
            }
        }
    }
}

Write-host "$($customizedLists.Count) lists with InfoPath found" -ForeGround Green

# Export the results to a CSV file
$customizedLists | Export-Excel -Path $csvFilePath  -TableStyle Medium2  -AutoSize  -BoldTopRow -FreezeTopRow 

Write-Host "Report generated at $csvFilePath "
