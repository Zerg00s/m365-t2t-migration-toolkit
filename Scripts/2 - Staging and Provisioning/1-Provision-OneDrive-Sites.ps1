Import-Module ShareGate
$ErrorActionPreference = "Stop"

$tenant = Connect-Site -Url "https://contoso-admin.sharepoint.com" -Browser
$CSV = Import-Csv -Path "C:\Migration\PowerShell\Wave2-Asia.csv"
# $CSV = Import-Csv -Path "C:\Migration\PowerShell\Wave2-Europe-and-Canada.csv"

$results = @()
foreach ($row in $CSV) {
    $Email = $row.Email   
    try {
        $TargetOneDriveSite = Get-OneDriveUrl -Tenant $tenant -Email $Email -ProvisionIfRequired # -DoNotWaitForProvisioning
        Write-host "$Email $TargetOneDriveSite"
        $results += [PSCustomObject]@{
            Email = $Email
            TargetOneDriveSite = $TargetOneDriveSite
        }
    } catch {
        Write-host "$Email [Failed]" -ForegroundColor Yellow
         $results += [PSCustomObject]@{
            Email = $Email
            TargetOneDriveSite = "N/A"
        }
    }
}

# Output the results array to a CSV file
$results | Export-Csv -Path "C:\Migration\PowerShell\Results.csv" -NoTypeInformation

# Display the results array on the console
$results | Format-Table -AutoSize
