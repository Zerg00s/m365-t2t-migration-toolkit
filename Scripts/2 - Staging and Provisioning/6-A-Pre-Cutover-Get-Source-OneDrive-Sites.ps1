Import-Module ShareGate
$ErrorActionPreference = "Stop"

$tenant = Connect-Site -Url "https://fabrikamshipping-admin.sharepoint.com" -Browser
$Rows = Import-Csv -Path "C:\Migration\SharePoint-OneDrive-Teams-Migration Mapping.csv"

$results = @()
foreach ($row in $Rows) {
    $Email = $row.Email
    
       
    try {
        $SourceOneDriveSite = Get-OneDriveUrl -Tenant $tenant -Email $Email # -ProvisionIfRequired 
        Write-host "$Email $SourceOneDriveSite"
        $results += [PSCustomObject]@{
            Email = $Email
            SourceOneDriveSite = $SourceOneDriveSite
        }
    } catch {
        $results += [PSCustomObject]@{
            Email = $Email
            SourceOneDriveSite = ""
        }
        Write-host "$Email [Failed]" -ForegroundColor Yellow
    }
}

# Output the results array to a CSV file
$results | Export-Csv -Path "C:\Migration\Source-OneDriveSites-Pre-Cutover.csv" -NoTypeInformation

# Display the results array on the console
$results | Format-Table -AutoSize



########### Get-OneDriveUrl -Tenant $tenant -Email flolita.lotam@fabrikamshipping.com