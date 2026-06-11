#This script only performs reading the users from teh csv and adds the users to the hardcoded security group.
$inputCsvPath = "C:\Input\userlist.csv"   
$groupName = "APPL-C-AAD M365 E3 Licensed Users"        # provide the display name of the cloud security group
$logOutputPath = "C:\Output\AddUserLog.csv"     # this is the location of the output log file with the status of the change.

# Import module and connect
Import-Module Microsoft.Graph
Connect-MgGraph -Scopes "Group.ReadWrite.All", "User.Read.All"

# Looks up the group whose display name matches $groupName
$group = Get-MgGroup -Filter "displayName eq '$groupName'" -ConsistencyLevel eventual

if (!$group) {
    Write-Host "Group '$groupName' not found." -ForegroundColor Red
    exit
}

# Initialize log array
$log = @()

# Read CSV and loop through UPNs
$users = Import-Csv -Path $inputCsvPath

foreach ($user in $users) {
    $upn = $user.UPN.Trim()
    $logEntry = [PSCustomObject]@{
        UPN         = $upn
        Status      = ""
        Message     = ""
    }

    try {
        # Get user ID
        $userObj = Get-MgUser -Filter "userPrincipalName eq '$upn'"
        if ($userObj) {
            # Add user to group into the $groupName
            New-MgGroupMember -GroupId $group.Id -DirectoryObjectId $userObj.Id -ErrorAction Stop
            $logEntry.Status = "Success"
            $logEntry.Message = "User added to group."
        } else {
            $logEntry.Status = "Failed"
            $logEntry.Message = "User not found."
        }
    } catch {
        $logEntry.Status = "Failed"
        $logEntry.Message = $_.Exception.Message
    }

    $log += $logEntry
}

# Writes all the results for each user to a log C:\Output\
$log | Export-Csv -Path $logOutputPath -NoTypeInformation
Write-Host "Done. Log saved to $logOutputPath"
