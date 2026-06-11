$ErrorActionPreference = "Stop"
# Import the CSV file containing the list of UPNs
$upns = Import-Csv -Path "C:\Migration\Downloads\UPNs.csv" -Header UPN

# Connect to Microsoft Graph
Connect-MgGraph -Scopes "User.ReadWrite.All", "Directory.ReadWrite.All"


# Iterate over each UPN in the CSV file
$UserUPNs = @()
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
            Write-Error "Failed to retrieve the user with UPN or mail: $userPrincipalName"
        }
    }

    if (-not $user) {
        Write-Error "User $userPrincipalName not found."
        # TODO: N/A
        $UserUPNs += "N/A"
    }else{
        $UserUPNs += $user.UserPrincipalName
        Write-host " $($user.UserPrincipalName) | $($user.UserPrincipalName.Count)"
    }   
}

$UserUPNs | clip