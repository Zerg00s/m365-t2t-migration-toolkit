Connect-SPoService -Url https://Contoso-admin.sharepoint.com

$SiteUrl = "https://Contoso.sharepoint.com/sites/GVCA"
$Report = "https://Contoso.sharepoint.com/sites/GVCA/SharePointReports/VersionReport-BlockPlanningMove.csv"
New-SPOSiteFileVersionExpirationReportJob -Identity $SiteUrl -ReportUrl $Report  -Confirm:$false

Get-SPOSiteFileVersionExpirationReportJobProgress -Identity $SiteUrl -ReportUrl $Report

# New-SPOSiteFileVersionBatchDeleteJob -Identity $SiteUrl -Automatic -WhatIf



Connect-SPoService -Url https://fabrikam-admin.sharepoint.com


New-SPOSiteFileVersionBatchDeleteJob -Identity https://fabrikam.sharepoint.com/sites/PRJ-BlockPlanningMove -Automatic -WhatIf


New-SPOSiteFileVersionExpirationReportJob -Identity https://contoso.sharepoint.com/sites/site1 -ReportUrl "https://contoso.sharepoint.com/sites/sites1/reports/MyReports/VersionReport.csv"
Get-SPOSiteFileVersionExpirationReportJobProgress -Identity https://contoso.sharepoint.com/sites/site1 -ReportUrl "https://contoso.sharepoint.com/sites/sites1/reports/MyReports/VersionReport.csv"



