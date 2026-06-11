# ===========================================================#
#   Update Source and Target UPNS based on Object IDs
# ===========================================================#

# Install the ImportExcel module if not installed
# Install-Module ImportExcel
# "C:\Migration\Scripts\PowerShell Scripts\SharePoint-OneDrive-Teams-Migration Mapping.xlsx"

# Import the ImportExcel module
Import-Module ImportExcel

# Connect-AzureAD -AccountId svc-migration@fabrikam.com
Connect-AzureAD -AccountId svc-migration@contoso.onmicrosoft.com
                            
$SourceUsers = Get-AzureADUser -All $true

Connect-AzureAD -AccountId svc-migration@contoso.com
$TargetUsers = Get-AzureADUser -All $true

$rows = Import-Excel -Path "C:\Migration\Scripts\PowerShell Scripts\Mapping_Post-Cutover_new.xlsx"

# Loop through each row
foreach ($row in $rows) {
    # Skip rows that don't have a "Migrate" decision
    # if ($row.Notes -eq "Account no longer exists" -or $row.Notes -eq "Account blocked") { continue }

    # Check if the "Source UPN" field is not null
    if ($null -ne $row.'Source User ID') {
        $SourceUserID = $row.'Source User ID'
        $TargetUserID = $row.'Target User ID'

        # Check if the user account exists in Azure AD or on-prem AD (replace with your method)
        $SourceUser = $SourceUsers | Where-Object {$_.ObjectId -eq $SourceUserID}
        if($null -eq $SourceUser){
            Write-host "User $SourceUserID not fund (Source) $($row.'Source Name') $($row.'Source UPN')"  -ForegroundColor Cyan
            continue
        }
        $TargetUser = $TargetUsers | Where-Object {$_.ObjectId -eq $TargetUserID}
        if($null -eq $TargetUser){
            Write-host "User $TargetUser not fund (Target) $($row.'Target Name') $($row.'Target UPN')" -ForegroundColor Red
            continue
        }
        
        if($row.'Source UPN'.Trim() -ne $SourceUser.UserPrincipalName.Trim() ){
            Write-Host "$( $row.'Source UPN')  changed to $($SourceUser.UserPrincipalName) (Source)" -ForegroundColor Yellow
            $row.'Source UPN' = $SourceUser.UserPrincipalName.Trim()
        }

        if($row.'Target UPN'.Trim() -ne $TargetUser.UserPrincipalName.Trim()  ){
            $row.'Target UPN' = $TargetUser.UserPrincipalName.Trim()   
            Write-Host "$( $row.'Target UPN')  changed to $($TargetUser.UserPrincipalName) (Target)" -ForegroundColor Green
        }
             
    }
}

# Save the updated rows back to the Excel file
# $rows | Export-Excel -Path $ExcelFileName -WorksheetName $ExcelSheetName -AutoSize -ClearSheet

$rows |  Export-Excel -Path "C:\Migration\Scripts\PowerShell Scripts\Mapping_Post-Cutover_new.xlsx"


Write-Host "Migration data updated successfully."
