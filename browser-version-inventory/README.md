# Browser inventory with Intune Remediations

Collect the browsers installed on your Windows devices, with versions, channels, update policies, pending restarts, and extension counts, using an Intune Remediations script package that only detects. Then turn the export into a readable Excel workbook with one PowerShell command.

Blog post: https://emptygarden.info/browser-versions-in-intune/

## What it does

1. **Detect-BrowserInventory.ps1** runs on each Windows device through Intune Remediations (detection only, it always exits 0). It looks for Microsoft Edge, Google Chrome, and Mozilla Firefox on every channel, including per-user installs, and records:
   - the installed version and whether the install is machine-wide or per-user
   - for Edge and Chrome, whether an update is staged and waiting for a restart
   - update policies from HKLM (TargetChannel, update policy, UpdateDefault, RelaunchNotification) and whether all extensions are blocked
   - how many user-installed extensions each browser has

   Intune keeps at most 2,048 characters of script output, so the script writes one compact line of JSON with short keys. With every channel and flag present, the output is about 1,073 characters.

   If you run the script by hand in a console, it also prints a readable table before the JSON line. Intune only ever receives the JSON line.

2. **Convert-BrowserInventory.ps1** reads the Device status CSV export from Intune and writes friendly tables. You never need to decode the short keys.
   - **Devices**: one row per device.
   - **Browsers**: one row per device, browser, and channel. This one is handy for PivotTables and filters.

   If the [ImportExcel](https://github.com/dfinke/ImportExcel) module is installed, the converter writes one **BrowserInventory.xlsx** with both tables as formatted Excel worksheets. If it isn't, it writes **BrowserInventory-Devices.csv** and **BrowserInventory-Browsers.csv** instead.

3. **Demo-IntuneExport.csv** is a sample export with fake CONTOSO devices, so you can try the converter before you deploy anything. **BrowserInventory-Sample.xlsx** is an example workbook from a lab run.

4. **BrowserInventory-PowerQuery.m** is an optional Power Query version of the same conversion, for anyone who prefers Excel's Get Data.

## Files

| File | Where it goes |
| --- | --- |
| Detect-BrowserInventory.ps1 | Uploaded to Intune as the detection script |
| Convert-BrowserInventory.ps1 | Your admin workstation (Windows or Mac) |
| Demo-IntuneExport.csv | Sample input for the converter |
| BrowserInventory-Sample.xlsx | Example output |
| BrowserInventory-PowerQuery.m | Optional |

## Requirements

**Licensing for Intune Remediations.** The users of the devices need one of these licenses:

- Windows Enterprise E3 or E5 (included in Microsoft 365 F3, E3, or E5)
- Windows Education A3 or A5 (included in Microsoft 365 A3 or A5)
- Windows Virtual Desktop Access (VDA) per user

Source: [Use Remediations to detect and fix support issues](https://learn.microsoft.com/en-us/intune/device-management/tools/deploy-remediations)

**Devices.** Windows devices that are Microsoft Entra joined or Microsoft Entra hybrid joined and enrolled in Intune (or co-managed). The detection script is Windows-only.

**Roles.** Your Intune role needs these Device configurations permissions: Read, View reports, Create, and Assign. Built-in roles that include them are listed in [Role-based access control for Microsoft Intune](https://learn.microsoft.com/en-us/intune/fundamentals/role-based-access-control/overview).

**Converter.** Windows PowerShell 5.1 or PowerShell 7, on Windows or macOS. For the single formatted workbook, install ImportExcel once:

```powershell
Install-Module ImportExcel -Scope CurrentUser
```

## Steps

### 1. Deploy the detection script

1. In the Intune admin center, go to **Devices > Scripts and remediations > Create**.
2. Give the package a name, for example **D-BrowserInventory**.
3. Upload **Detect-BrowserInventory.ps1** as the detection script. Leave the remediation script empty.
4. On the Settings page:
   - Run this script using the logged-on credentials: **No**
   - Enforce script signature check: **No**
   - Run script in 64-bit PowerShell: **Yes**
5. Assign it to your devices or groups and choose a schedule.

### 2. Export Device status

After the devices have run the script, open the script package, go to **Device status**, and choose **Export**. Save the CSV.

### 3. Run the converter

```powershell
.\Convert-BrowserInventory.ps1 -Path .\DeviceStatus.csv
```

On macOS with PowerShell 7:

```powershell
pwsh ./Convert-BrowserInventory.ps1 -Path ~/Downloads/DeviceStatus.csv
```

Options:

- `-OutFolder <folder>` writes the output somewhere other than the export's folder.
- `-NoExcel` always writes the two CSV files, even when ImportExcel is installed.

Try it on the demo file first:

```powershell
.\Convert-BrowserInventory.ps1 -Path .\Demo-IntuneExport.csv
```

### 4. Open the workbook

Open **BrowserInventory.xlsx** and look at the **Devices** and **Browsers** worksheets. Each is an Excel table with a frozen header row, and the converter colors the header row Cornflower Blue (#6495ED) with white bold text. Without ImportExcel, open the two CSV files instead.

## Columns

### Devices (one row per device)

| Column | Meaning |
| --- | --- |
| Device | Device name from the export |
| Model, Join Type | From the export, if it includes those columns |
| OS Build | Windows build, for example 26300.10188 |
| Default Browser | Microsoft Edge, Google Chrome, Mozilla Firefox, or Other browser |
| Last Run (Local) | When the script ran, in the time zone of the computer that ran the converter |
| Edge Version | Installed version of the Edge Stable install. It isn't called Edge Stable Version, because a Stable install keeps the name Microsoft Edge when a TargetChannel policy moves it to another channel |
| Edge Target Channel | TargetChannel update policy for Edge, for example Stable or Beta |
| Edge Update Policy | Updates disabled, Always allow updates, Manual updates only, or Automatic silent updates only |
| Chrome Version | Installed version of the Chrome Stable install |
| Chrome Target Channel | Target Channel update policy for Chrome, for example Stable or Beta |
| Chrome Update Policy | Same values as Edge Update Policy |
| Firefox Version | Installed version of the Firefox Release install |
| Edge Relaunch Notification, Chrome Relaunch Notification | Recommended, Required, or Smart (Smart is Edge only) |
| Edge, Chrome, Firefox Blocks All Extensions | Yes if a block-all policy for extensions was found |
| Edge, Chrome, Firefox Extensions | User-installed extensions, all profiles and channels |
| Script Error | Only present if the detection script hit an error on at least one device |
| Output Note | Only present if the script had to drop data to stay under the output limit on at least one device ("Columns dropped (size limit)") |

The other channels (Edge and Chrome Beta, Dev, and Canary; Firefox ESR, Beta, Developer Edition, and Nightly) are on the Browsers sheet, one row per channel.

### Browsers (one row per device, browser, and channel)

Device, Browser, Channel, Version, Major Version (number), Scope (Machine or User), Restart Pending (Yes if the browser was running and an update was staged, otherwise blank; Edge and Chrome only), Target Channel, Update Policy, Last Run (Local).

## Notes

- The detection script reads machine policies (HKLM) and scans every user profile on the device. It runs as SYSTEM.
- Restart-pending detection has been tested with sample data only. Check it on a test device before you rely on that column.
- Both scripts are provided as is. Test in a lab before you deploy.

## License

MIT License. See the [LICENSE](../LICENSE) file.
