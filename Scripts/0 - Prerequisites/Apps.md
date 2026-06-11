# Apps

## File Share Analysis

- WinDirStat: https://windirstat.net
- ShareGate: N/A
- SharePoint Migration Tool (SPMT): https://aka.ms/spmt-ga-page
- Microsoft 365 (Excel)

## Nice to have apps

- VSCode: https://code.visualstudio.com - for running PowerShell
- Notepad++: https://notepad-plus-plus.org

## PowerShell Modules

```Powershell
Install-Module Microsoft.Online.SharePoint.PowerShellForce -scope CurrentUser 
Install-Module PnP.PowerShell -RequiredVersion 1.12.0 -scope CurrentUser -Force
Install-Module ImportExcel -scope CurrentUser
Install-Module -Name Microsoft.PowerApps.Administration.PowerShell -Scope CurrentUser
Install-Module -Name Microsoft.PowerApps.PowerShell -AllowClobber -Scope CurrentUser
Install-Module Microsoft.Graph -Repository PSGallery -AllowClobber -Force
```
