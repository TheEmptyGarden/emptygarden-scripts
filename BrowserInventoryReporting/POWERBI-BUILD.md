# Build the Power BI template (.pbit)

This builds **BrowserInventory.pbit** in Power BI Desktop on Windows. It takes about 30 minutes the first time. When you're done, anyone can open the .pbit, type in their storage account name, and get the same four-page report over their own data.

You need:

- Power BI Desktop (free, from the Microsoft Store or https://www.microsoft.com/power-platform/products/power-bi/desktop)
- **Storage Blob Data Reader** on the container. Setup-BrowserInventoryReporting.ps1 grants it to the account that runs setup, or to the account you pass in `-PowerBIUser`. A new role can take a few minutes to start working.
- The storage account name and container that the setup script printed at the end (for example `stbrowserinv123456` and `browser-inventory`)
- A **Power BI Pro** (or Premium Per User) license to publish and schedule refresh. Building the file in Desktop needs no license.

## 1. Create the two parameters

1. Open Power BI Desktop and start a **Blank report**.
2. Select **Home > Transform data**. Power Query Editor opens.
3. Select **Home > Manage Parameters > New Parameter**.
4. Fill in the first parameter:
   - Name: `StorageAccount`
   - Description: `Storage account name only, not the URL`
   - Required: checked
   - Type: **Text**
   - Suggested Values: **Any value**
   - Current Value: your storage account name
5. Select **New** and add the second parameter:
   - Name: `Container`
   - Type: **Text**
   - Current Value: `browser-inventory`
6. Select **OK**.

## 2. Add the queries

For each query below, select **Home > New Source > Blank Query**, then **Home > Advanced Editor**, delete what's there, paste the M code, and select **Done**. Rename the query (right-click it in the Queries pane, then **Rename**) to the name in the heading.

### Files (helper, not loaded)

```
let
    Account = AzureStorage.Blobs(StorageAccount),
    Files = Account{[Name = Container]}[Data]
in
    Files
```

The first time, Power BI asks how to connect. Pick **Microsoft account** (Power BI calls this an organizational account), select **Sign in**, and then **Connect**. Don't use the account key. It's a password for the whole storage account, and anyone who opens the file would inherit it.

Right-click **Files** and clear **Enable load**. It's plumbing, not a table for the report.

### LoadCsv (helper function, not loaded)

```
(FileName as text) as table =>
let
    Content  = Files{[Name = FileName]}[Content],
    Csv      = Csv.Document(Content, [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),
    Promoted = Table.PromoteHeaders(Csv, [PromoteAllScalars = true])
in
    Promoted
```

The runbook writes the current files at the root of the container and dated copies under `history/`. This function reads the root copies only.

### Browsers

```
let
    Source = LoadCsv("Browsers.csv"),
    Typed  = Table.TransformColumnTypes(Source, {
        {"Major Version", Int64.Type}, {"Latest Major", Int64.Type}, {"Majors Behind", Int64.Type},
        {"Last Run", type datetimezone}}, "en-US")
in
    Typed
```

### Devices

```
let
    Source = LoadCsv("Devices.csv"),
    Typed  = Table.TransformColumnTypes(Source, {
        {"Last Run", type datetimezone}, {"Intune Reported (UTC)", type datetimezone}}, "en-US")
in
    Typed
```

### Defender

```
let
    Source = LoadCsv("Defender.csv"),
    Typed  = Table.TransformColumnTypes(Source, {
        {"Major Version", Int64.Type}, {"Latest Major", Int64.Type}, {"Majors Behind", Int64.Type}}, "en-US")
in
    Typed
```

### DiscoveredApps

```
let
    Source = LoadCsv("DiscoveredApps.csv"),
    Typed  = Table.TransformColumnTypes(Source, {
        {"Major Version", Int64.Type}, {"Latest Major", Int64.Type}, {"Majors Behind", Int64.Type}}, "en-US")
in
    Typed
```

If you didn't turn on discovered apps, this file still exists with headers only, so the query never breaks.

### Latest

```
let
    Source = LoadCsv("Latest.csv"),
    Typed  = Table.TransformColumnTypes(Source, {
        {"Latest Major", Int64.Type}, {"Released (UTC)", type datetimezone}, {"Checked (UTC)", type datetimezone}}, "en-US")
in
    Typed
```

### Coverage

```
let
    Source = LoadCsv("Coverage.csv")
in
    Source
```

### RunInfo

```
let
    Source = LoadCsv("RunInfo.csv"),
    Typed  = Table.TransformColumnTypes(Source, {{"Run Time (UTC)", type datetimezone}, {"Rows", Int64.Type}}, "en-US")
in
    Typed
```

Select **Home > Close & Apply**.

## 3. Relationships

**Coverage** has one row per device from every source, so it's the device table everything hangs off. In T-SQL terms, it's the dimension table, and the others are fact tables with a foreign key on Device.

1. Select the **Model view** icon on the left.
2. Delete any relationships Power BI guessed (right-click the line, then **Delete**).
3. Drag **Coverage[Device]** onto each of these. Each should show **Many to one (*:1)**, with cross filter direction **Single**:
   - **Browsers[Device]**
   - **Defender[Device]**
   - **DiscoveredApps[Device]**
4. Drag **Coverage[Device]** onto **Devices[Device]**. Power BI picks **One to one (1:1)**. That's correct.
5. Leave **Latest** and **RunInfo** on their own. The latest-version columns are already stamped onto every row.

## 4. Measures (DAX for T-SQL people)

A measure is an aggregate that runs at query time. Think of it as the SELECT list of a query whose GROUP BY and WHERE come from whatever visual it sits in. Put a measure in a bar chart by Browser, and it's computed once per browser, as if the chart added `GROUP BY Browser`.

- `DISTINCTCOUNT(col)` is `COUNT(DISTINCT col)`.
- `CALCULATE(expr, filter)` runs expr with filter added to the WHERE clause.
- `DIVIDE(a, b)` is `a / NULLIF(b, 0)`, so you never get a divide-by-zero error.

Select **Home > Enter data**, name the table **Measures**, and select **Load**. Then, for each measure, select the Measures table, choose **Home > New measure**, paste the line, and press Enter.

```
Devices = DISTINCTCOUNT(Browsers[Device])
```
```
Devices Behind = CALCULATE([Devices], Browsers[Behind Latest Build] = "Yes")
```
```
% Behind = DIVIDE([Devices Behind], [Devices])
```
```
Devices a Major Behind = CALCULATE([Devices], Browsers[Majors Behind] >= 1)
```
```
Max Majors Behind = MAX(Browsers[Majors Behind])
```
```
Restart Pending Devices = CALCULATE([Devices], Browsers[Restart Pending] = "Yes")
```
```
Defender Devices Behind = CALCULATE(DISTINCTCOUNT(Defender[Device]), Defender[Behind Latest Build] = "Yes")
```
```
End of Support Devices = CALCULATE(DISTINCTCOUNT(Defender[Device]), Defender[End Of Support Status] <> "")
```
```
Missing From Intune = CALCULATE(COUNTROWS(Coverage), Coverage[In Defender] = "Yes", Coverage[In Remediations] = "No")
```
```
Last Refresh (UTC) = MAX(RunInfo[Run Time (UTC)])
```
```
Data Age (Hours) = DATEDIFF([Last Refresh (UTC)], UTCNOW(), HOUR)
```

Format **% Behind** as a percentage: select it, then **Measure tools > Format > Percentage**.

Delete the empty **Column1** that Enter data created in the Measures table. The table stays as a folder for measures.

## 5. The four pages

Select the **Report view** icon. Rename each page by double-clicking its tab.

### Page 1: Overview

1. Add a **Card** visual for each of these measures, across the top: **Devices**, **Devices Behind**, **% Behind**, **Restart Pending Devices**, and **Last Refresh (UTC)**.
2. Add a **Slicer** with **Browsers[Browser]**, and another with **Browsers[Channel]**. In Format visual, set Slicer settings > Style to **Tile**.
3. Add a **Stacked bar chart** for the version spread:
   - Y-axis: **Browsers[Browser]**, then **Browsers[Major Version]**
   - X-axis: **Devices**
   - Legend: **Browsers[Channel]**
4. Add a **Donut chart**: Legend **Browsers[Majors Behind]**, Values **Devices**.

### Page 2: Devices Behind

1. Add a **Table** with these Browsers columns: Device, Browser, Channel, Version, Latest Version, Majors Behind, Restart Pending, Target Channel, and Update Policy.
2. In the **Filters** pane, drag **Behind Latest Build** to Filters on this page and check **Yes**.
3. Color the Majors Behind column. Select the table, open **Format visual > Cell elements**, choose **Majors Behind**, and turn on **Background color**. Set rules: 0 is green, 1 is orange, and 2 or more is red.
4. Sort by **Majors Behind**, descending.

### Page 3: Policy and Restarts

1. Add a **Clustered bar chart**: Y-axis **Browsers[Update Policy]**, X-axis **Devices**, Legend **Browsers[Browser]**.
2. Add a **Clustered bar chart**: Y-axis **Browsers[Target Channel]**, X-axis **Devices**.
3. Add a **Table** with Browsers columns Device, Browser, Channel, Version, and Latest Version. Filter it to **Restart Pending** is **Yes**. These devices already have the update and need a browser restart.
4. Add a **Table** with Devices columns Device, Edge Update Default, Chrome Update Default, Edge Relaunch Notification, and Chrome Relaunch Notification.

### Page 4: Coverage and Defender

1. Add **Card** visuals for **Missing From Intune**, **Defender Devices Behind**, and **End of Support Devices**.
2. Add a **Table** with all Coverage columns. Under **Format visual > Cell elements**, set a background color rule on each In column so "No" shows red.
3. Add a **Stacked bar chart**: Y-axis **Defender[Browser]**, X-axis **Defender Devices Behind**, Legend **Defender[OS Platform]**.
4. Add a **Table** with Defender columns Device, OS Platform, Browser, Version, End Of Support Status, and End Of Support Date, filtered to End Of Support Status **is not blank**.

## 6. Save, publish, and schedule

1. Select **File > Save** and save the report as **BrowserInventory.pbix**.
2. Select **Home > Publish**, choose **My workspace** (or a team workspace), and select **Select**.
3. In the Power BI service (https://app.powerbi.com), open the workspace. Find the **BrowserInventory** semantic model, select the three dots (...), and choose **Settings**.
4. Expand **Data source credentials**, select **Edit credentials** next to Azure Blob Storage, and set:
   - Authentication method: **OAuth2**
   - Privacy level: **Organizational**
   Then select **Sign in**.
5. Expand **Refresh**, turn on **Configure a refresh schedule**, and set:
   - Refresh frequency: **Daily**
   - Time zone: yours
   - Time: one hour after the runbook schedule (the default runbook time is 6:00 AM, so pick 7:00 AM)
   Then select **Apply**.

Power BI Pro allows up to 8 scheduled refreshes a day. Once a day is plenty, because the data only changes when the runbook runs.

## 7. Export the template

1. Back in Power BI Desktop, select **File > Export > Power BI template**.
2. Enter a description, such as `Browser version inventory. Enter the storage account name and container from Setup-BrowserInventoryReporting.ps1.`
3. Select **OK** and save the file as **BrowserInventory.pbit**.

A .pbit holds the queries, parameters, model, measures, and pages, but no data. When someone opens it, Power BI asks for **StorageAccount** and **Container**, signs them in, and loads their own data.

## Troubleshooting

- **403 or "not authorized" on refresh:** the signed-in account doesn't have Storage Blob Data Reader on the container, or the role hasn't kicked in yet. Wait a few minutes and refresh again.
- **"Key didn't match any rows in the table":** the container is empty because the runbook hasn't run yet. Run it once in the Automation account (**Runbooks > Invoke-BrowserInventoryExport > Start**), then refresh.
- **Blank Latest Version column:** a public version feed was down during that run. RunInfo.csv has the details, and the next run fills it in.
- **Latest Version shows just a major, such as 156:** that's Edge Extended Stable. Microsoft's Edge feed doesn't list Extended Stable, and it usually lists only the current Stable build, so the runbook records the Extended Stable major alone. Those devices are compared on the major, so Behind Latest Build means behind the Extended Stable major.
