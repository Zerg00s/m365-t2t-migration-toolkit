
$array = Get-Clipboard
	
for($i = 0; $i -lt $array.Count; $i++){
    $SiteUrl = $array[$i]
    Write-Host "$($i+1) / $($array.Count) | $SiteUrl "
    Connect-PnPOnline -Url $SiteUrl -UseWebLogin
    $lists = Get-PnpList -Includes ItemCount,RootFolder
    $CustomLists = $lists | Where-Object {$_.BaseType -eq "GenericList"}
    $FilteredLists = $CustomLists  | Where-Object {$_.RootFolder.ServerRelativeUrl -notmatch "catalogs"}
    $FilteredLists = $FilteredLists  | Where-Object {$_.RootFolder.ServerRelativeUrl -notmatch "Reference"}
    $FilteredLists = $FilteredLists  | Where-Object {$_.RootFolder.ServerRelativeUrl -notmatch "SmartCache"}
    $FilteredLists = $FilteredLists  | Where-Object {$_.RootFolder.ServerRelativeUrl -notmatch "SharePointHomeCacheList"}
    $FilteredLists = $FilteredLists  | Where-Object {$_.RootFolder.ServerRelativeUrl -notmatch "Sharing Links"}
    $FilteredLists = $FilteredLists  | Where-Object {$_.RootFolder.ServerRelativeUrl -notmatch "SmartCache"}
    $FilteredLists = $FilteredLists  | Where-Object {$_.RootFolder.ServerRelativeUrl -notmatch "/Social"}
    $FilteredLists = $FilteredLists  | Where-Object {$_.RootFolder.ServerRelativeUrl -notmatch "FavoriteList"}
    $FilteredLists = $FilteredLists  | Where-Object {$_.RootFolder.ServerRelativeUrl -notmatch "microsoftListSyncEndpoints"}
    $FilteredLists = $FilteredLists  | Where-Object {$_.RootFolder.ServerRelativeUrl -notmatch "RecentLists"}
    $FilteredLists = $FilteredLists  | Where-Object {$_.RootFolder.ServerRelativeUrl -notmatch "TaxonomyHiddenList"}
    $FilteredLists = $FilteredLists  | Where-Object {$_.RootFolder.ServerRelativeUrl -notmatch "ContentTypeSyncLog"}
    $FilteredLists = $FilteredLists  | Where-Object {$_.RootFolder.ServerRelativeUrl -notmatch "DO_NOT_DELETE_ENTERPRISE_USER_CONTAINER_ENUM_LIST"}
    $FilteredLists = $FilteredLists  | Where-Object {$_.RootFolder.ServerRelativeUrl -notmatch "notificationSubscriptionHiddenList"}
    $FilteredLists = $FilteredLists  | Where-Object {$_.RootFolder.ServerRelativeUrl -notmatch "userActivityFeedHiddenLis"}
    $FilteredLists = $FilteredLists  | Where-Object {$_.RootFolder.ServerRelativeUrl -notmatch "Access Requests"}
    $FilteredLists = $FilteredLists  | Where-Object {$_.RootFolder.ServerRelativeUrl -notmatch "PersonalizedContent"}
    $FilteredLists = $FilteredLists  | Where-Object {$_.RootFolder.ServerRelativeUrl -notmatch "personal_wiki"}
    $FilteredLists = $FilteredLists  | Where-Object {$_.ItemCount -gt 0}
    If($FilteredLists.Count -gt 0){
        $FilteredLists | ft
    }
}
