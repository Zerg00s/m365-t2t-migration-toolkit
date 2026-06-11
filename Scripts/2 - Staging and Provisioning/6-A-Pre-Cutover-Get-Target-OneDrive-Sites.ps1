Import-Module ShareGate
$ErrorActionPreference = "Stop"

$tenant = Connect-Site -Url "https://gestioncontoso-admin.sharepoint.com" -Browser
$Rows = Import-Csv -Path "C:\Migration\SharePoint-OneDrive-Teams-Migration Mapping.csv"

$results = @()
foreach ($row in $Rows) {
    $Email = $row.'Temporary UPN'    
       
    try {
        $TargetOneDriveSite = Get-OneDriveUrl -Tenant $tenant -Email $Email -ProvisionIfRequired 
        Write-host "$Email $TargetOneDriveSite"
        $results += [PSCustomObject]@{
            Email = $Email
            TargetOneDriveSite = $TargetOneDriveSite
        }
    } catch {
         if ($Email -notmatch ".onmicrosoft.com" -and $row.'Target Site URL' -ne ""  -and $row.'Target Site URL' -ne $null){
                
            $results += [PSCustomObject]@{
                Email = $Email
                TargetOneDriveSite = $row.'Target Site URL'
            }
            Write-host "$Email refers to $($row.'Target Site URL')" -ForegroundColor Green
            continue;
        }
        $results += [PSCustomObject]@{
            Email = $Email
            TargetOneDriveSite = ""
        }
        Write-host "$Email [Failed]" -ForegroundColor Yellow
    }
}

# Output the results array to a CSV file
$results | Export-Csv -Path "C:\Migration\Target-OneDriveSites-Pre-Cutover.csv" -NoTypeInformation

# Display the results array on the console
$results | Format-Table -AutoSize





# Get-OneDriveUrl -Tenant $tenant -Email jn.f.dare@contoso.ca -ProvisionIfRequired
