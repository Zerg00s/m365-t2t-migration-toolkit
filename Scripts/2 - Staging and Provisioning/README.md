# 2 - Staging and Provisioning

Pre-create the target containers and permissions so migration has somewhere to land: OneDrive sites, SharePoint sites, communication sites, staged Teams, shared channels, site collection admins, group and channel owners, licenses. Numbered scripts indicate run order. The `Identity/` subfolder builds ShareGate identity mappings and handles ImmutableID injection and guest-to-member conversion (SOP 03). Stage as late as practical; see SOP 11 on staging drift.
