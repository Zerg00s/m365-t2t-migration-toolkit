#***************************************************************************#
###----Remove the proxy address and set the new forwarding address---####
#***************************************************************************#
# Step:1 Reads UPNs from your CSV C:\Input\userlist.csv
#Foreach UPNs 
# Step:3 Gets the mailbox for the user
# Step:4 Loops through all email addresses (proxies) on that mailbox
# Step:5 Removes any alias addresses that match the domain you specify in $AddressRemoval
# Step:6 Sets forwarding for that mailbox to $localPart$AddressRemoval
# Step:7 Logs the actions - success or failure C:\Output\

# Step:1 Reads UPNs from your CSV C:\Input\userlist.csv
$inputCsvPath = "C:\Input\userlist.csv"             # CSV with column "UPN"
$AddressRemoval = "@contoso.onmicrosoft.com"                        # Domain to remove and set as forwarding
$logOutputPath = "C:\Output\MailboxUpdateLog.csv"   # Output log file

# Connect to Exchange Online
#Connect-ExchangeOnline

# Initialize log
$log = @()

# Read users from CSV
$users = Import-Csv -Path $inputCsvPath
 # Step:3 Gets the mailbox for the user
foreach ($user in $users) {
    $upn = $user.UPN.Trim()
    $logEntry = [PSCustomObject]@{
        UPN                 = $upn
        ProxyRemovalStatus = ""
        ForwardingStatus   = ""
        Message            = ""
    }
   
#Step:4 Loops through all email addresses (proxies) on that mailbox
    try {
        # Get mailbox
        $mailbox = Get-Mailbox -Identity $upn -ErrorAction Stop
        $proxies = $mailbox.EmailAddresses

        # Prepare to remove aliases matching $AddressRemoval
        $proxiesToKeep = @()
        $removedProxies = @()
        #If this proxy is the primary address, OR the address does not end with the domain you want to Keep this proxy or it's a secondary/alias address and it matches the domain you want to remove this proxy
        foreach ($proxy in $proxies) {
            $proxyStr = $proxy.ToString()
            $isPrimary = $proxyStr.StartsWith("SMTP:")
            $domain = $proxyStr.Split("@")[-1].ToLower()

            if ($isPrimary -or $proxyStr -notlike "*$AddressRemoval") {
                $proxiesToKeep += $proxy
            } else {
                $removedProxies += $proxyStr
            }
        }
        # Step:5 Removes matching proxy domain you specify in $AddressRemoval 
        # Remove matching proxies
        if ($removedProxies.Count -gt 0) {
            Set-Mailbox -Identity $upn -EmailAddresses $proxiesToKeep -ErrorAction Stop
            $logEntry.ProxyRemovalStatus = "Success"
            $logEntry.Message = "Removed: $($removedProxies -join ', ')"
        } else {
            $logEntry.ProxyRemovalStatus = "No match"
        }

        # Step:6 Sets forwarding for that mailbox to $localPart$AddressRemoval
        $localPart = $upn.Split("@")[0]
        $forwardAddress = "$localPart$AddressRemoval"

        Set-Mailbox -Identity $upn -ForwardingSmtpAddress $forwardAddress -DeliverToMailboxAndForward $false -ErrorAction Stop
        $logEntry.ForwardingStatus = "Success"
        $logEntry.Message += " | Forward set to $forwardAddress"
    }
    catch {
        if ($logEntry.ProxyRemovalStatus -eq "") {
            $logEntry.ProxyRemovalStatus = "Failed"
        }
        $logEntry.ForwardingStatus = "Failed"
        $logEntry.Message += " | " + $_.Exception.Message
    }

    $log += $logEntry
}
# Step:7 Logs the actions - success or failure C:\Output\

$log | Export-Csv -Path $logOutputPath -NoTypeInformation
Write-Host "Done. Log saved to $logOutputPath"
