# New Outlook vs. classic Outlook for Windows: what can be automated

*Research notes, December 2026. Verified on Windows 11 with Microsoft 365 Apps
(Outlook 16.0.20625, x64) and new Outlook 1.2026.210.300 installed side by side.*

## TL;DR

| | **Classic Outlook** | **New Outlook for Windows** |
| --- | --- | --- |
| Process / package | `OUTLOOK.EXE` (Win32, part of Microsoft 365 Apps / Office 2016–2024) | `olk.exe`, MSIX package `Microsoft.OutlookForWindows` (WebView2 shell around Outlook on the web) |
| COM object model (`Outlook.Application`) | **Yes** | **No** |
| VBA macros | Yes | No |
| COM / VSTO add-ins | Yes | No |
| MAPI (Extended MAPI, Redemption, PST/OST access) | Yes | No |
| PST files | Full read/write | Limited (import/open in recent builds, no programmatic access) |
| Office web add-ins (Office.js) | Yes | Yes (the only in-client extension model) |
| Microsoft Graph | Works against the mailbox regardless of client | Same; the only programmatic route for new Outlook |
| Works offline / without sign-in to a cloud tenant | Yes (POP/IMAP/PST, cached Exchange) | Account-dependent; consumer IMAP accounts are synced via Microsoft's cloud |
| Support horizon | Microsoft has committed to supporting classic Outlook until **at least 2029** | Microsoft's strategic client |

**Consequence for this project:** a local, no-cloud, no-app-registration
automation skill can only target **classic Outlook**. For new Outlook the options
are Microsoft Graph (needs an Entra app registration and consent, and doesn't
cover POP/PST data) or an Office.js add-in running inside the client.

## How to tell which one a machine has

Both can be installed at once (this is the default on many Microsoft 365
machines). `outlook-desktop doctor` checks these signals:

| Signal | Where | Meaning |
| --- | --- | --- |
| COM registration | `HKCR\CLSID\{0006F03A-0000-0000-C000-000000000046}\LocalServer32` → `...\Office16\OUTLOOK.EXE` | Classic is installed and automatable |
| Type library | `HKCR\TypeLib\{00062FFF-0000-0000-C000-000000000046}\9.6` | Outlook 2016+/365 object model |
| Click-to-Run version | `HKLM\SOFTWARE\Microsoft\Office\ClickToRun\Configuration` (`VersionToReport`, `Platform`) | Build and bitness |
| New Outlook package | `HKCU\Software\Classes\Local Settings\Software\Microsoft\Windows\CurrentVersion\AppModel\Repository\Packages\Microsoft.OutlookForWindows_*` (or `Get-AppxPackage Microsoft.OutlookForWindows`) | New Outlook installed for this user |
| App execution alias | `%LOCALAPPDATA%\Microsoft\WindowsApps\olk.exe` | Same |
| Toggle state | `HKCU\Software\Microsoft\Office\16.0\Outlook\Preferences\UseNewOutlook` (1 = launching classic switches to new) | Which client the *user* lands in |
| Admin migration policy | `HKCU\Software\Policies\Microsoft\Office\16.0\Outlook\Preferences\NewOutlookMigrationUserSetting` | Org is pushing users to new Outlook |
| Toggle hidden | `HKCU\Software\Microsoft\Office\16.0\Outlook\Options\General\HideNewOutlookToggle` | |
| Running process | `outlook.exe` vs `olk.exe` | Which one is open now |

## What happens when you automate a "new Outlook" user's machine

`CoCreateInstance("Outlook.Application")` always starts **classic** `OUTLOOK.EXE`
(that's what the CLSID points to), even when the toggle is on and the user
lives in new Outlook. Two practical problems follow, both observed on the test
machine:

1. **Stale data.** Classic keeps its own profile, OST/PST caches and sync state.
   If the user moved to new Outlook, classic may not have synced for months. On
   the test machine the default Gmail store's newest message was from
   2024-09-21 while new Outlook was current. `doctor` lists stores so an agent
   can check this before trusting results.
2. **Different account set.** New Outlook accounts (especially consumer
   Gmail/Outlook.com added through Microsoft's cloud sync) don't automatically
   exist in classic's MAPI profile, and vice versa.

So: before relying on results, confirm the user actually uses classic Outlook,
or that the relevant account is configured and syncing in classic.

## Extension models compared

| Need | Classic | New |
| --- | --- | --- |
| Script from outside the app (this repo) | COM via pywin32 / PowerShell / .NET interop | Graph REST API only |
| Run code inside the app | VBA, COM/VSTO add-ins, Office.js | Office.js only |
| Read/write PST | Yes (`AddStoreEx`, `RemoveStore`) | No |
| Raw MAPI properties | `PropertyAccessor` (any proptag) | Graph extended properties (subset) |
| Offline/local-only operation | Yes | No |

## Sources

- Microsoft: [Feature comparison between new Outlook and classic Outlook](https://support.microsoft.com/office/de453583-1e76-48bf-975a-2e9cd2ee16dd) (COM add-ins and VBA not supported in new Outlook)
- Microsoft Learn: [Develop Outlook add-ins for the new Outlook on Windows](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/one-outlook) (VSTO/COM add-ins unsupported in new Outlook, still supported in classic)
- Microsoft Tech Community: [Add-ins in the new Outlook for Windows](https://techcommunity.microsoft.com/blog/outlook/add-ins-in-the-new-outlook-for-windows/3954388)
- Directions on Microsoft: [Classic Outlook supported until at least 2029](https://www.directionsonmicrosoft.com/members/blog/2024-03-12/microsoft-support-classic-outlook-windows-some-until-least-2029)
- Microsoft: [Toggle out of the new Outlook for Windows](https://support.microsoft.com/office/toggle-out-of-the-new-outlook-for-windows-ec102b39-5727-418e-ae1f-a1805434640c)
- Microsoft Learn: [Policy for admin-controlled migration to new Outlook](https://learn.microsoft.com/microsoft-365-apps/outlook/manage/admin-controlled-migration-policy)
- Microsoft Learn: [Control the installation and use of new Outlook](https://learn.microsoft.com/en-us/deployoffice/outlook/get-started/control-install)
