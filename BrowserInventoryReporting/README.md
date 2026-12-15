# BrowserInventoryReporting

A daily, hands-off browser version report for Edge, Chrome, and Firefox. A runbook in Azure Automation reads your Intune Remediations results and Microsoft Defender software inventory, compares every browser to the real latest version from Microsoft, Google, and Mozilla, and writes CSV files to Azure Blob Storage. Power BI (or Excel) reads those files, and optionally an Azure Monitor workbook reads the same rows from Log Analytics.

Companion to these EmptyGarden posts:

- Browser Versions in Intune: https://emptygarden.info/browser-versions-in-intune/ (the Remediations detection script this kit reads)
- Browser Version Inventory: https://emptygarden.info/browser-version-inventory/ (the Defender query this kit runs)
- Stop Emailing Spreadsheets: A Browser Version Dashboard That Refreshes Itself (this kit)

## What's in the folder

| File | What it is |
|---|---|
| Setup-BrowserInventoryReporting.ps1 | One-time setup. Builds everything in Azure with one command, and is safe to run again. |
| Invoke-BrowserInventoryExport.ps1 | The runbook. Plain REST, no modules, managed identity. Also runs locally against demo data. |
| BrowserInventory-Workbook.json | Azure Monitor workbook (gallery template) for the optional Log Analytics table. |
| POWERBI-BUILD.md | Click-by-click steps to build the Power BI report and save it as a .pbit template. |
| demo/ | Sample Intune, Defender, and Discovered apps data for three CONTOSO devices and a Mac. |
| demo-output/ | The CSV files the runbook writes, built from demo/. Open them in Excel or point Power BI at them. |
| LICENSE | MIT |

## Before you start

- The [Remediations detection script](https://emptygarden.info/browser-versions-in-intune/) deployed and reporting (default name **D-BrowserInventory**). It needs Windows Enterprise E3 or E5, Windows Education A3 or A5, or Windows VDA per user.
- Optional: Microsoft Defender for Endpoint Plan 2 for the Defender data (it adds Macs and anything the script can't reach).
- PowerShell 7 with the Az and Microsoft Graph modules:

```powershell
Install-Module Az -Scope CurrentUser
Install-Module Microsoft.Graph.Authentication, Microsoft.Graph.Applications -Scope CurrentUser
```

- Roles for whoever runs setup:
  - Azure: **Owner** on the subscription, or **Contributor** plus **User Access Administrator**
  - Microsoft Entra: **Privileged Role Administrator** or **Global Administrator**, because setup grants Microsoft Graph application permissions to the managed identity. The Azure portal can't do that part, which is why there's a script.

## Quick start

```powershell
./Setup-BrowserInventoryReporting.ps1 -Subscription 'My Subscription' -RunNow
```

Add `-EnableLogAnalytics` for the workbook, and `-IncludeDiscoveredApps` to also read Intune Discovered apps.

Setup creates:

| Resource | Default name |
|---|---|
| Resource group | rg-browser-inventory |
| Storage account (private, no anonymous access) | stbrowserinv + 6 random digits |
| Blob container | browser-inventory |
| Automation account, system-assigned managed identity | aa-browser-inventory |
| PowerShell 7.4 runtime environment, runbook, and daily schedule | runs at 6:00 AM in your time zone |
| With -EnableLogAnalytics: workspace, custom table, and data collection rule | law-browser-inventory, BrowserInventory_CL, dcr-browser-inventory |

It grants the managed identity:

- **Storage Blob Data Contributor** on the container
- Microsoft Graph application permissions:
  - **DeviceManagementScripts.Read.All** (Remediations results)
  - **DeviceManagementManagedDevices.Read.All** (device details and Discovered apps)
  - **ThreatHunting.Read.All** (Defender advanced hunting through Microsoft Graph)
- With -EnableLogAnalytics: **Monitoring Metrics Publisher** on the data collection rule

It gives you (or the account in -PowerBIUser) **Storage Blob Data Reader** on the container, so Power BI can sign in with an organizational account instead of a storage key.

Everything is read-only against Intune and Defender.

## What the runbook writes

Each run overwrites the files at the root of the container and keeps a dated copy under `history/yyyy-MM-dd/`.

| File | One row per |
|---|---|
| Devices.csv | Device from Remediations, with every browser channel as columns (same columns as Convert-BrowserInventory.ps1, plus Entra Device ID, User, Model, and Join Type) |
| Browsers.csv | Browser channel per device from Remediations, plus Latest Version, Latest Major, Majors Behind, and Behind Latest Build |
| Defender.csv | Browser per device from Defender Vulnerability Management (Windows and macOS) |
| DiscoveredApps.csv | Browser per device from Intune Discovered apps (when turned on) |
| Latest.csv | Browser channel, with the latest version from the public Edge, Chrome, and Firefox feeds |
| Coverage.csv | Device, and which sources can see it |
| RunInfo.csv | Source, with row counts, status, and any warnings |

Every file always has its header row, even when a source is off or empty, so the Power BI queries never break. Dates are UTC (ISO 8601). The Last Run column is the time the detection script ran on the device, also in UTC.

"Latest" comes from:

- Edge: https://edgeupdates.microsoft.com/api/products
- Chrome: https://versionhistory.googleapis.com (the highest version Google serves to at least 10% of devices, so an early 0.5% rollout doesn't flag everyone)
- Firefox: https://product-details.mozilla.org/1.0/firefox_versions.json
- Edge Extended Stable: calculated, because the Edge feed doesn't list it. It's the current Stable major rounded down to a multiple of 4 (every fourth major since 152). If the feed has no Stable build of that major, Latest Version holds the major only, and Edge Stable rows with Target Channel **Extended** are compared on the major.

## Try it without Azure

```powershell
pwsh ./Invoke-BrowserInventoryExport.ps1 -DemoFolder ./demo -OutFolder ./out -IncludeDiscoveredApps $true
```

The latest-version feeds are public, so the demo still calls them. Everything else comes from the demo folder.

## Power BI

Follow [POWERBI-BUILD.md](POWERBI-BUILD.md). Power BI Desktop runs on Windows only. Publishing and scheduled refresh need Power BI Pro (included in Microsoft 365 E5) or Premium Per User, and so does everyone who views the report, unless the workspace is on Fabric F64 or larger capacity.

## Azure Monitor workbook

1. In the Azure portal, open **Monitor > Workbooks** and select **New**.
2. Select the **Advanced Editor** button (</>) on the toolbar.
3. Set Template Type to **Gallery Template**, replace the JSON with the contents of BrowserInventory-Workbook.json, and select **Apply**.
4. Pick the **law-browser-inventory** workspace in the parameter at the top.
5. Select **Save**, give the workbook a name, and save it to rg-browser-inventory.

Viewers need **Log Analytics Reader** (or Reader) on the workspace. Saving a shared workbook needs **Workbook Contributor**.

## Cost

In a small tenant, it's pennies:

- **Azure Automation:** 500 job minutes free per month.
- **Storage:** a few MB.
- **Log Analytics:** the first 5 GB per billing account per month is free.

## Run it again

Running setup again is safe. It reuses what exists, uploads the current runbook, and resets the schedule. To remove everything, delete the resource group. That deletes the Automation account and its managed identity, and the Graph permissions go with it.

## License

MIT. Provided as is. Try it in a lab first.
