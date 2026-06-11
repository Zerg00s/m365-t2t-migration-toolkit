$Rows = Import-Excel ".\Comparison_Report.xlsx"

$SourceTenant = Connect-Site http://intranet/TeamSite
$TargetTenant = Connect-Site https://contoso.sharepoint.com/sites/TeamSite -Browser # -DisableSSO

$FilteredRows = $Rows | Where-Object {$_.Status -eq "in Both" -and $_.Difference -gt 1 }

Write-Host "Filtered rows: $($FilteredRows.Count)" -ForegroundColor Green 

function Remove-LastUrlFolder {
    param (
        [Parameter(Mandatory = $true)]
        [string]$URL,
        
        [Parameter(Mandatory = $false)]
        [bool]$KeepTrailingSlash = $true
    )

    try {
        # Remove trailing slash if it exists
        $cleanURL = $URL.TrimEnd('/')

        # Check if URL contains at least one forward slash
        if ($cleanURL.Contains('/')) {
            # Get everything before the last slash
            $newURL = $cleanURL.Substring(0, $cleanURL.LastIndexOf('/'))
            
            # Add trailing slash back if specified
            if ($KeepTrailingSlash) {
                $newURL += "/"
            }
            
            return $newURL
        }
        else {
            Write-Warning "URL does not contain any folders to remove"
            return $URL.Replace("/Lists","/")
        }
    }
    catch {
        Write-Error "Error processing URL: $_"
        return $null
    }
}

$mappingSettings = Import-UserAndGroupMapping -Path ".\MappingFile-UnresolvedUsers.sgum"
$copysettings = New-CopySettings -OnContentItemExists IncrementalUpdate   # Overwrite #

# Uncomment to migrate after a specific date:
# it still crawls through all the folders so there is not a big gain in speed.
# You would have to add a date variable:
# $startDate = [DateTime]::ParseExact("01-01-2012", "MM-dd-yyyy", $null)
# $propertyTemplate = New-PropertyTemplate -VersionHistory:$false -VersionLimit 1 -AuthorsAndTimestamps -ContentApproval SameAsCurrent -From $startDate
$propertyTemplate = New-PropertyTemplate -VersionHistory:$true -VersionLimit 5 -AuthorsAndTimestamps -Permissions  -ContentApproval SameAsCurrent # -CheckInAs Publish

Set-Variable srcSite, dstSite, srcList, dstList
for($i = 28; $i -lt $FilteredRows.Count; $i++){
    $row = $FilteredRows[$i]
    $TaskName = "$($i+1) / $($FilteredRows.Count) | $($row.Title) | items $($row.'Source Items') | diff $($row.Difference)"
    Write-Host $TaskName

    Clear-Variable srcSite
    Clear-Variable dstSite
    Clear-Variable srcList
    Clear-Variable dstList
    $SourceSiteUrl = Remove-LastUrlFolder -URL $row.'Full Source List URL'
    $SourceSiteUrl = $SourceSiteUrl -replace "/Lists/",""
    $TargetSiteUrl = Remove-LastUrlFolder -URL $row.'Full Target List URL'
    $TargetSiteUrl = $TargetSiteUrl -replace "/Lists/","/"

    Write-host Connecting to $SourceSiteUrl source...  -ForegroundColor Green
    $srcSite = Connect-Site -Url $SourceSiteUrl -UseCredentialsFrom $SourceTenant
    Write-host Connecting to $TargetSiteUrl target... -ForegroundColor Green
    $dstSite = Connect-Site -Url $TargetSiteUrl -UseCredentialsFrom $TargetTenant #  -Browser -DisableSSO
    $srcList = Get-List -Site $srcSite -Name $($row.Title)
    $dstList = Get-List -Site $dstSite -Name $($row.Title)

    Copy-Content -SourceList $srcList  -DestinationList $dstList -TaskName $TaskName -CopySettings $copysettings  -NormalMode -MappingSettings $mappingSettings -Template $propertyTemplate 
    
}