$ErrorActionPreference = 'Stop'

if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
   Install-Module -Name ImportExcel -Scope CurrentUser -Force
}

$rows = Import-Excel -Path ".\Sites.xlsx"
$srcSite = Connect-Site -Url "https://contososource.sharepoint.com" -Browser
$dstSite = Connect-Site -Url "https://contosotarget.sharepoint.com" -Browser -DisableSSO


$FilteredRows = $rows | Where-Object { $_.Decision -ne "Do not migrate" -and $_.Teams -eq $false -and $_.'Microsoft 365 group' -eq $false  }

Write-Host $FilteredRows.Count Sites


$copySettings = New-CopySettings -OnContentItemExists IncrementalUpdate

$mappings = New-MappingSettings
$mappings = Import-UserAndGroupMapping -MappingSettings $mappings -Path ".\ShareGate Identity Mappings.sgum"

# Uncomment to migrate after a specific date:
# it still crawls through all the folders so there is not a big gain in speed.
# You would have to add a date variable:
# $startDate = [DateTime]::ParseExact("01-01-2012", "MM-dd-yyyy", $null)
# $propertyTemplate = New-PropertyTemplate -VersionHistory:$false -VersionLimit 1 -AuthorsAndTimestamps -ContentApproval SameAsCurrent -From $startDate
$propertyTemplate = New-PropertyTemplate -VersionHistory:$false -VersionLimit 1 -AuthorsAndTimestamps -ContentApproval SameAsCurrent


for($i = 0; $i -lt $FilteredRows.Count; $i ++){
   $row = $FilteredRows[$i] 

   $TaskName = "$($i + 1) / $($FilteredRows.Count) | $($row.URL) | $($row.'Storage used (GB)') GB | Copy site " 
   Write-Host $TaskName -ForegroundColor Green

   $SourceSiteUrl = $row.URL
   $TargetSiteUrl = $row.'Target URL'

   $sourceSite = Connect-Site -Url $SourceSiteUrl -UseCredentialsFrom $srcSite
   $TargetSite = Connect-Site -Url $TargetSiteUrl -UseCredentialsFrom $dstSite
   
   # ======================================================================= #
   # 1. COPY SITE. [⚠️ USE IT OR SKIP TO 2.A AND 2.B BELOW. BUT NOT BOTH.]
   # ======================================================================= #
   Copy-Site -Site $sourceSite -DestinationSite $TargetSite -Merge -Subsites  -CopySettings $copysettings -MappingSettings $mappings -VersionLimit 1 -NormalMode -TaskName $TaskName
   
   # ======================================================================= #
   # 2.A COPY SHARED DOCUMENTS ONLY
   # ======================================================================= #
   $TaskName = "$($i + 1) / $($FilteredRows.Count) | Documents |  $($row.'Target URL') Documents " 
   $srcList = Get-List -Site $sourceSite -Name "Documents"
   $dstList = Get-List -Site $TargetSite -Name "Documents"
   Copy-Content -SourceList $srcList -DestinationList $dstList -TaskName $TaskName -CopySettings $copysettings -NormalMode -MappingSettings $mappings -Template $propertyTemplate
   

   # ======================================================================= #
   # 2.B COPY PAGES ONLY
   # ======================================================================= #
   $TaskName = "$($i + 1) / $($FilteredRows.Count) | $($row.URL) | $($row.'Storage used (GB)') GB | PAGES " 
   $srcListPAGES = Get-List -Site $sourceSite -Name "Site Pages"
   $dstListPAGES = Get-List -Site $TargetSite -Name "Site Pages"
   
   Copy-Content -SourceList $srcListPAGES -DestinationList $dstListPAGES -TaskName $TaskName -CopySettings $copysettings -NormalMode -MappingSettings $mappings -Template $propertyTemplate

}




