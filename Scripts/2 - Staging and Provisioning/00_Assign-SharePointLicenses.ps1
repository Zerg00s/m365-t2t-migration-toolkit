$ErrorActionPreference = "Stop"
# Import the CSV file containing the list of UPNs
$upns = Import-Csv -Path "C:\Migration\Downloads\UPNs.csv" -Header UPN

# Connect to Microsoft Graph
Connect-MgGraph -Scopes "User.ReadWrite.All", "Directory.ReadWrite.All" -TenantId b0067f83-bfe1-4e9e-8a2c-51eed71010d2

# $upns = Get-clipboard

# Iterate over each UPN in the CSV file
foreach ($upn in $upns) {
    
    # Specify the user's User Principal Name (UPN) from the CSV
    $userPrincipalName = $upn.UPN

    # Get the user object
    try {
        # First attempt to get the user by UserId (UPN)
        $user = Get-MgUser -UserId $userPrincipalName
    } catch {
        # If that fails, attempt to get the user by their mail property
        try {
            $user = Get-MgUser -Filter "mail eq '$($userPrincipalName)'"
        } catch {
            Write-Host "Failed to retrieve the user with UPN or mail: $($userPrincipalName)" -ForegroundColor Yellow
        }
    }

    if (-not $user) {
        Write-Host "User $($userPrincipalName) not found." -ForegroundColor Yellow
        continue
    }

    $userPrincipalName = $user.UserPrincipalName

    # Get the user's license assignments
    $userLicenses = @(Get-MgUserLicenseDetail -UserId $userPrincipalName)

    # Iterate over each assigned license
    foreach ($assignedLicense in $userLicenses) {
        $skuPartNumber = $assignedLicense.SkuPartNumber

        $SharePointPlan = $assignedLicense.ServicePlans | Where-Object { $_.ServicePlanName -match "SHAREPOINTENTERPRISE" }
        if ($null -eq $SharePointPlan) {
            Continue
        }

        # Get disabled service plans
        $disabledPlans = $assignedLicense.ServicePlans | Where-Object {
            $_.ProvisioningStatus -eq "Disabled"
        } | Select-Object -ExpandProperty ServicePlanId

        # Check if SharePoint is disabled
        if ($disabledPlans -contains $SharePointPlan.ServicePlanId) {
            # Remove SharePoint from disabled plans
            $newDisabledPlans = $disabledPlans | Where-Object {
                $_ -ne $SharePointPlan.ServicePlanId
            }

            # Prepare license assignment parameters
            $licenseAssignment = @{
                AddLicenses = @(
                    @{
                        SkuId        = $assignedLicense.SkuId
                        DisabledPlans = $newDisabledPlans
                    }
                )
                RemoveLicenses = @()
            }

            # Assign the license with updated options
            try {
                Set-MgUserLicense -UserId $userPrincipalName -AddLicenses $licenseAssignment.AddLicenses -RemoveLicenses $licenseAssignment.RemoveLicenses
                Write-Host "Successfully enabled SharePoint for user $userPrincipalName on license $skuPartNumber." -ForegroundColor Green
            } catch {
                Write-Error "Failed to update license for user $userPrincipalName on license $skuPartNumber : $_"
            }
        } else {
            Write-Host "SharePoint is already enabled for user $userPrincipalName on license $skuPartNumber." -ForegroundColor Cyan
        }
    }
}


