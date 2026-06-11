if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
    Install-Module -Name ExchangeOnlineManagement -RequiredVersion 3.5.1 -Force -scope CurrentUser -AllowClobber
}

Import-Module ExchangeOnlineManagement

Connect-ExchangeOnline -UserPrincipalName admin@contoso.onmicrosoft.com

# Get all groups and select specific properties
$Groups = Get-UnifiedGroup -ResultSize Unlimited | Select-Object `
    DisplayName,
    PrimarySmtpAddress,
    Alias,
    Guid,
    AccessType,
    CalendarUrl,
    ExchangeGuid,
    InboxUrl,
    Language,
    Notes,
    SharePointSiteUrl,
    GroupMemberCount,
    GroupExternalMemberCount,
    AllowAddGuests,
    WhenChanged,
    WhenCreated,
    ExchangeObjectId,
    AlwaysSubscribeMembersToCalendarEvents,
    InformationBarrierMode,
    HiddenFromExchangeClientsEnabled,
    WhenSoftDeleted,
    ReportToOriginatorEnabled,
    HiddenFromAddressListsEnabled

$Groups | Export-Excel -Path "Source M365 Groups.xlsx" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow
