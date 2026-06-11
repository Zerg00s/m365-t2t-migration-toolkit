# Requires: Microsoft.Graph and RSAT-AD-PowerShell
Import-Module Microsoft.Graph.Users
Import-Module Microsoft.Graph.Authentication
Import-Module Microsoft.Graph.Beta.Users.Actions


# Connect to Microsoft Graph as a signed-in user
Connect-MgGraph -Scopes "User.ReadWrite.All","User-ConvertToInternal.ReadWrite.All"

$ExternalUserUPN = "user1@fabrikam.com"
$User = Get-MgBetaUser -UserId $ExternalUserUPN

$NewUserUPN = "user1@fabrikam.com"
$TempPassword = "R@nd0mN3wP@$$w0rd!" 

$ConversionParams = @{
    userPrincipalName = $NewUserUPN
    passwordProfile = @{
        password = $TempPassword
        forceChangePasswordNextSignIn = $true
    }
}

# Use -Body instead of -BodyParameter
Convert-MgBetaUserExternalToInternalMemberUser -UserId $User.Id -Body $ConversionParams