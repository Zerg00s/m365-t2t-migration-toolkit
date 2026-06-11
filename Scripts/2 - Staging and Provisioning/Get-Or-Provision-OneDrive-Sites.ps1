Import-Module ShareGate
$ErrorActionPreference = "Stop"

$tenant = Connect-Site -Url "https://fabrikamshipping-admin.sharepoint.com" -Browser
$rows = Import-Csv -Path "C:\Migration\PowerShell Scripts\fabrikamUsers.csv"

$results = @()
foreach ($row in $rows) {
    $Email = $row.Email   
    try {
        $OneDriveSite = Get-OneDriveUrl -Tenant $tenant -Email $Email # -ProvisionIfRequired 
        Write-host "$Email $TargetOneDriveSite"
        $results += [PSCustomObject]@{
            Email = $Email
            tOneDriveSite = $OneDriveSite
        }
    } catch {
        $results += [PSCustomObject]@{
            Email = $Email
            TargetOneDriveSite = ""
        }
        Write-host "$Email [Failed]" -ForegroundColor Yellow
    }
}

# Output the results array to a CSV file

$results | Export-Csv -Path "C:\Migration\PowerShell Scripts\fabrikamOneDriveSites.csv" -NoTypeInformation

# Display the results array on the console
$results | Format-Table -AutoSize



########### Get-OneDriveUrl -Tenant $tenant -Email flolita.lotam@fabrikamshipping.com