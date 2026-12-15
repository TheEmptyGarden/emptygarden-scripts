<#
.SYNOPSIS
    Azure Automation runbook: pulls browser version data from Intune and Defender, adds the latest
    public versions of Edge, Chrome, and Firefox, and writes clean CSV files to Azure Blob Storage
    (and, optionally, to a Log Analytics custom table).

.DESCRIPTION
    Part of the EmptyGarden BrowserInventoryReporting kit. It reads:

      1  Intune Remediations results for the D-BrowserInventory script package
         (Graph beta: deviceHealthScripts/{id}/deviceRunStates). Each device's detection output is
         the compact JSON from Detect-BrowserInventory.ps1. It's decoded with the same logic and
         the same column names as Convert-BrowserInventory.ps1, so the Power BI report and the
         Excel workbook speak the same language.
      2  Defender for Endpoint software inventory for Edge, Chrome, and Firefox
         (Graph v1.0: security/runHuntingQuery). Optional, on by default.
      3  Intune Discovered apps for the three browsers (Graph v1.0: detectedApps). Optional, off by default.
      4  The latest version of every browser channel from the vendors' public feeds.

    It writes these files to the container, every run, always with the same columns:

      Devices.csv         one row per device (Remediations)
      Browsers.csv        one row per device, browser, and channel (Remediations)
      Defender.csv        one row per device and browser (Defender)
      DiscoveredApps.csv  one row per device and browser (Discovered apps)
      Latest.csv          the latest version of each browser channel
      Coverage.csv        which source sees which device
      RunInfo.csv         when the run happened and how many rows each source returned

    A copy also goes to history/yyyy-MM-dd/ so you can chart trends later.

    Authentication is the Automation account's system-assigned managed identity. No modules are
    needed: it uses plain REST for Graph, Blob Storage, and the Logs Ingestion API.

    Graph application permissions the identity needs (Setup-BrowserInventoryReporting.ps1 grants them):
      DeviceManagementScripts.Read.All          Remediations run states
      DeviceManagementManagedDevices.Read.All   device names and Discovered apps
      ThreatHunting.Read.All                    Defender advanced hunting
    Azure roles: Storage Blob Data Contributor on the container, and Monitoring Metrics Publisher
    on the data collection rule if you send to Log Analytics.

    Try it with no Azure at all:  pwsh ./Invoke-BrowserInventoryExport.ps1 -DemoFolder ./demo -OutFolder ./out

.PARAMETER StorageAccount
    Storage account name, for example stbrowserinv4821.

.PARAMETER Container
    Blob container name. Default: browser-inventory.

.PARAMETER ScriptPackageId
    ID of the D-BrowserInventory Remediations script package. If empty, ScriptPackageName is looked up.

.PARAMETER ScriptPackageName
    Display name of the Remediations script package. Default: D-BrowserInventory.

.PARAMETER IncludeDefender
    Run the Defender software inventory query. Default: true.

.PARAMETER IncludeDiscoveredApps
    Pull Intune Discovered apps for the three browsers. Default: false (it takes one Graph call per app version).

.PARAMETER LogsIngestionEndpoint
    Optional. The logs ingestion endpoint of the data collection rule. With DcrImmutableId, also sends rows to Log Analytics.

.PARAMETER DcrImmutableId
    Optional. The immutable ID of the data collection rule (dcr-...).

.PARAMETER StreamName
    Stream in the data collection rule. Default: Custom-BrowserInventory_CL.

.PARAMETER KeepHistory
    Also write a dated copy under history/. Default: true.

.PARAMETER OutFolder
    Local testing: write the CSV files to this folder instead of Blob Storage.

.PARAMETER DemoFolder
    Local testing: read RemediationsExport.csv, DefenderResults.json, and DiscoveredApps.json from this
    folder instead of calling Graph. Latest versions still come from the public feeds unless Latest.json is there.

.NOTES
    Version 1.0 (December 2026). PowerShell 7.4 or later. Provided as is. Test in a lab first.
    https://github.com/TheEmptyGarden/emptygarden-scripts/tree/main/BrowserInventoryReporting
    License: MIT.
#>
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseSingularNouns', '', Justification = 'Helper names read better plural')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', '', Justification = 'Used inside helper functions at script scope')]
[CmdletBinding()]
param(
    [string]$StorageAccount,
    [string]$Container = 'browser-inventory',
    [string]$ScriptPackageId,
    [string]$ScriptPackageName = 'D-BrowserInventory',
    [bool]$IncludeDefender = $true,
    [bool]$IncludeDiscoveredApps = $false,
    [string]$LogsIngestionEndpoint,
    [string]$DcrImmutableId,
    [string]$StreamName = 'Custom-BrowserInventory_CL',
    [bool]$KeepHistory = $true,
    [string]$OutFolder,
    [string]$DemoFolder
)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$RunTimeUtc = [DateTime]::UtcNow
$GraphRoot = 'https://graph.microsoft.com'
$Warnings = New-Object System.Collections.Generic.List[string]

function Write-Step { param([string]$Text) Write-Output ('[{0:HH:mm:ss}] {1}' -f [DateTime]::UtcNow, $Text) }

# ================================================================== tokens and REST helpers

$script:TokenCache = @{}
function Get-AccessToken {
    # Managed identity inside Azure Automation; your own Az sign-in when you test locally.
    param([Parameter(Mandatory)][string]$Resource)
    $cached = $script:TokenCache[$Resource]
    if ($cached -and $cached.Expires -gt [DateTime]::UtcNow.AddMinutes(5)) { return $cached.Token }
    if ($env:IDENTITY_ENDPOINT -and $env:IDENTITY_HEADER) {
        $uri = '{0}?resource={1}' -f $env:IDENTITY_ENDPOINT, [Uri]::EscapeDataString($Resource)
        $r = Invoke-RestMethod -Uri $uri -Method Get -Headers @{ 'X-IDENTITY-HEADER' = $env:IDENTITY_HEADER; 'Metadata' = 'True' }
        $token = $r.access_token
        $expires = [DateTime]::UtcNow.AddMinutes(50)
    } elseif (Get-Command -Name Get-AzAccessToken -ErrorAction SilentlyContinue) {
        $t = Get-AzAccessToken -ResourceUrl $Resource
        # Newer Az.Accounts returns a SecureString; older returns plain text. Handle both.
        if ($t.Token -is [System.Security.SecureString]) {
            $token = [System.Net.NetworkCredential]::new('', $t.Token).Password
        } else { $token = [string]$t.Token }
        $expires = [DateTime]::UtcNow.AddMinutes(30)
    } else {
        throw 'No managed identity found and Az.Accounts is not loaded. Run this in Azure Automation, or Connect-AzAccount first for a local test.'
    }
    $script:TokenCache[$Resource] = @{ Token = $token; Expires = $expires }
    return $token
}

function Invoke-WithRetry {
    # Retries throttling (429) and transient 5xx responses, honoring Retry-After.
    param([Parameter(Mandatory)][scriptblock]$Call, [int]$MaxTry = 5)
    for ($i = 1; $i -le $MaxTry; $i++) {
        try { return (& $Call) } catch {
            $code = 0
            try { $code = [int]$_.Exception.Response.StatusCode } catch { $code = 0 }
            if (($code -eq 429 -or $code -ge 500) -and $i -lt $MaxTry) {
                $wait = [Math]::Min(60, [Math]::Pow(2, $i) * 2)
                try {
                    $ra = $_.Exception.Response.Headers.RetryAfter.Delta.TotalSeconds
                    if ($ra -gt 0) { $wait = [Math]::Ceiling($ra) }
                } catch { Write-Verbose 'No Retry-After header.' }
                Write-Warning ("HTTP $code, waiting $wait seconds (try $i of $MaxTry)")
                Start-Sleep -Seconds $wait
                continue
            }
            throw
        }
    }
}

function Invoke-GraphGetAll {
    # GET with paging (@odata.nextLink). Returns every item in value.
    param([Parameter(Mandatory)][string]$Uri)
    $items = New-Object System.Collections.Generic.List[object]
    $next = $Uri
    while ($next) {
        $headers = @{ Authorization = 'Bearer ' + (Get-AccessToken $GraphRoot) }
        $u = $next
        $page = Invoke-WithRetry { Invoke-RestMethod -Uri $u -Headers $headers -Method Get }
        if ($page.value) { foreach ($v in $page.value) { $items.Add($v) } }
        $next = $page.'@odata.nextLink'
    }
    return $items
}

# ================================================================== decoding (same logic and names as Convert-BrowserInventory.ps1)

function ConvertFrom-InventoryJson {
    param($Value)
    if ($null -eq $Value) { return $null }
    $s = [string]$Value
    $a = $s.IndexOf('{'); $b = $s.LastIndexOf('}')
    if ($a -lt 0 -or $b -le $a) { return $null }
    try {
        $o = ConvertFrom-Json -InputObject $s.Substring($a, $b - $a + 1) -ErrorAction Stop
        if ($o -is [System.Management.Automation.PSCustomObject]) { return $o }
        return $null
    } catch { return $null }
}
function Get-JsonValue {
    param($Data, [string]$Key)
    if ($null -eq $Data) { return $null }
    foreach ($p in $Data.PSObject.Properties) { if ($p.Name -ceq $Key) { return $p.Value } }
    return $null
}
function ConvertTo-Number {
    param($Value)
    if ($null -eq $Value) { return $null }
    $n = 0.0
    if ([double]::TryParse([string]$Value, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$n)) { return $n }
    return $null
}
function ConvertTo-Flag { param($Value) if ((ConvertTo-Number $Value) -eq 1) { return 'Yes' } return $null }
function ConvertTo-YesNo {
    param($Value)
    if ($null -eq $Value) { return $null }
    $n = ConvertTo-Number $Value
    if ($n -eq 1) { return 'Yes' }
    if ($n -eq 0) { return 'No' }
    return $null
}
function ConvertTo-ScopeName {
    param($Value)
    if ($Value -ceq 'M') { return 'Machine' }
    if ($Value -ceq 'U') { return 'User' }
    return $Value
}
function ConvertTo-Proper {
    param($Value)
    if ($null -eq $Value) { return $null }
    return [System.Globalization.CultureInfo]::InvariantCulture.TextInfo.ToTitleCase(([string]$Value).ToLowerInvariant())
}
function ConvertTo-UpdatePolicyName {
    param($Value)
    if ($null -eq $Value) { return $null }
    $n = ConvertTo-Number $Value
    if ($n -eq 0) { return 'Updates disabled' }
    if ($n -eq 1) { return 'Always allow updates' }
    if ($n -eq 2) { return 'Manual updates only' }
    if ($n -eq 3) { return 'Automatic silent updates only' }
    return ('Unknown ({0})' -f $Value)
}
function ConvertTo-RelaunchName {
    param($Value)
    if ($null -eq $Value) { return $null }
    $n = ConvertTo-Number $Value
    if ($n -eq 1) { return 'Recommended' }
    if ($n -eq 2) { return 'Required' }
    if ($n -eq 5) { return 'Smart' }
    return ('Unknown ({0})' -f $Value)
}
function ConvertTo-DefaultBrowserName {
    param($Value)
    if ($null -eq $Value) { return $null }
    switch -CaseSensitive ([string]$Value) {
        'E' { return 'Microsoft Edge' }
        'C' { return 'Google Chrome' }
        'F' { return 'Mozilla Firefox' }
        'O' { return 'Other browser' }
    }
    return $null
}
function ConvertTo-Stamp {
    # t is yyMMddHHmm in UTC. Returned as ISO 8601 text so every CSV reader agrees on it.
    param($Value)
    if ($null -eq $Value) { return $null }
    $s = [string]$Value
    if ($s -notmatch '^\d{10}$') { return $null }
    try {
        $dt = [DateTime]::new(2000 + [int]$s.Substring(0, 2), [int]$s.Substring(2, 2), [int]$s.Substring(4, 2), [int]$s.Substring(6, 2), [int]$s.Substring(8, 2), 0, [DateTimeKind]::Utc)
        return $dt.ToString('yyyy-MM-ddTHH:mm:ssZ')
    } catch { return $null }
}
function ConvertTo-MajorVersion {
    param($Value)
    if ($null -eq $Value) { return $null }
    $first = ([string]$Value).Split('.')[0]
    $n = 0
    if ([int]::TryParse($first, [ref]$n)) { return $n }
    return $null
}
function ConvertTo-VersionObject {
    # 162.0, 163.0b3, 153.9.0esr, 164.0a1, 159.0.4402.55: keep the leading numbers.
    param($Value)
    if ($null -eq $Value) { return $null }
    $parts = @()
    foreach ($p in ([string]$Value).Split('.')) {
        if ($p -match '^(\d+)') { $parts += [int]$Matches[1] } else { break }
        if ($p -notmatch '^\d+$') { break }
    }
    if ($parts.Count -eq 0) { return $null }
    while ($parts.Count -lt 4) { $parts += 0 }
    try { return [Version]::new($parts[0], $parts[1], $parts[2], $parts[3]) } catch { return $null }
}

$Channels = @(
    @{ Code = 'E';  Browser = 'Edge';    Channel = 'Stable';            Family = 'E' }
    @{ Code = 'EB'; Browser = 'Edge';    Channel = 'Beta';              Family = 'E' }
    @{ Code = 'ED'; Browser = 'Edge';    Channel = 'Dev';               Family = 'E' }
    @{ Code = 'EC'; Browser = 'Edge';    Channel = 'Canary';            Family = 'E' }
    @{ Code = 'C';  Browser = 'Chrome';  Channel = 'Stable';            Family = 'C' }
    @{ Code = 'CB'; Browser = 'Chrome';  Channel = 'Beta';              Family = 'C' }
    @{ Code = 'CD'; Browser = 'Chrome';  Channel = 'Dev';               Family = 'C' }
    @{ Code = 'CC'; Browser = 'Chrome';  Channel = 'Canary';            Family = 'C' }
    @{ Code = 'F';  Browser = 'Firefox'; Channel = 'Release';           Family = 'F' }
    @{ Code = 'FE'; Browser = 'Firefox'; Channel = 'ESR';               Family = 'F' }
    @{ Code = 'FB'; Browser = 'Firefox'; Channel = 'Beta';              Family = 'F' }
    @{ Code = 'FD'; Browser = 'Firefox'; Channel = 'Developer Edition'; Family = 'F' }
    @{ Code = 'FN'; Browser = 'Firefox'; Channel = 'Nightly';           Family = 'F' }
)

# Fixed column lists. Power BI and Log Analytics need the same columns on every run, so nothing is dropped when empty.
$DeviceColumns = @('Device', 'Entra Device ID', 'User', 'Model', 'Join Type', 'OS Build', 'Default Browser', 'Last Run', 'Intune Reported (UTC)')
foreach ($c in $Channels) {
    $n = $c.Browser + ' ' + $c.Channel
    $DeviceColumns += @("$n Version", "$n Scope", "$n Restart Pending")
    if ($c.Family -ne 'F') { $DeviceColumns += @("$n Target Channel", "$n Update Policy") }
}
$DeviceColumns += @('Edge Update Default', 'Chrome Update Default', 'Edge Relaunch Notification', 'Chrome Relaunch Notification',
    'Edge Blocks All Extensions', 'Chrome Blocks All Extensions', 'Firefox Blocks All Extensions',
    'Edge Extensions', 'Chrome Extensions', 'Firefox Extensions', 'Script Error', 'Output Note')

# The first columns match the Browsers sheet of the Excel workbook; the rest are added for reporting.
# Last Run is the device's run time as ISO 8601 UTC (with Z), like the other timestamps here.
$BrowserColumns = @('Device', 'Browser', 'Channel', 'Version', 'Major Version', 'Scope', 'Restart Pending',
    'Target Channel', 'Update Policy', 'Last Run',
    'Entra Device ID', 'Latest Version', 'Latest Major', 'Majors Behind', 'Behind Latest Build')
$DefenderColumns = @('Device', 'Entra Device ID', 'Defender Device ID', 'OS Platform', 'Browser', 'Channel', 'Software Name', 'Version', 'Major Version',
    'End Of Support Status', 'End Of Support Date', 'Latest Version', 'Latest Major', 'Majors Behind', 'Behind Latest Build')
$DiscoveredColumns = @('Device', 'Entra Device ID', 'OS', 'Browser', 'Channel', 'App Name', 'Version', 'Major Version', 'Publisher', 'Platform',
    'Latest Version', 'Latest Major', 'Majors Behind', 'Behind Latest Build')
$LatestColumns = @('Browser', 'Channel', 'Latest Version', 'Latest Major', 'Released (UTC)', 'Source', 'Checked (UTC)')
$CoverageColumns = @('Device', 'Entra Device ID', 'In Remediations', 'In Defender', 'In Discovered Apps')
$RunInfoColumns = @('Run Time (UTC)', 'Source', 'Rows', 'Status', 'Note')

function ConvertFrom-RunState {
    # One Remediations result (device name, user, Entra ID, model, join type, output) -> device row + browser rows.
    param($Rec)
    $d = ConvertFrom-InventoryJson $Rec.Output
    if ($null -eq $d) { return $null }
    $dev = $Rec.DeviceName
    if ([string]::IsNullOrEmpty($dev)) { $dev = Get-JsonValue $d 'n' }
    $row = [ordered]@{}
    foreach ($col in $DeviceColumns) { $row[$col] = $null }
    $row['Device'] = $dev
    $row['Entra Device ID'] = $Rec.EntraDeviceId
    $row['User'] = $Rec.User
    $row['Model'] = $Rec.Model
    $row['Join Type'] = $Rec.JoinType
    $row['OS Build'] = Get-JsonValue $d 'b'
    $row['Default Browser'] = ConvertTo-DefaultBrowserName (Get-JsonValue $d 'db')
    $row['Last Run'] = ConvertTo-Stamp (Get-JsonValue $d 't')
    $row['Intune Reported (UTC)'] = $Rec.Reported
    foreach ($c in $Channels) {
        $n = $c.Browser + ' ' + $c.Channel; $k = $c.Code
        $row["$n Version"] = Get-JsonValue $d $k
        $row["$n Scope"] = ConvertTo-ScopeName (Get-JsonValue $d ($k + 's'))
        $row["$n Restart Pending"] = ConvertTo-Flag (Get-JsonValue $d ($k + 'RR'))
        if ($c.Family -ne 'F') {
            $row["$n Target Channel"] = ConvertTo-Proper (Get-JsonValue $d ($k + 'TC'))
            $row["$n Update Policy"] = ConvertTo-UpdatePolicyName (Get-JsonValue $d ($k + 'U'))
        }
    }
    $row['Edge Update Default'] = ConvertTo-UpdatePolicyName (Get-JsonValue $d 'EUdef')
    $row['Chrome Update Default'] = ConvertTo-UpdatePolicyName (Get-JsonValue $d 'CUdef')
    $row['Edge Relaunch Notification'] = ConvertTo-RelaunchName (Get-JsonValue $d 'ERN')
    $row['Chrome Relaunch Notification'] = ConvertTo-RelaunchName (Get-JsonValue $d 'CRN')
    $row['Edge Blocks All Extensions'] = ConvertTo-YesNo (Get-JsonValue $d 'EBlk')
    $row['Chrome Blocks All Extensions'] = ConvertTo-YesNo (Get-JsonValue $d 'CBlk')
    $row['Firefox Blocks All Extensions'] = ConvertTo-YesNo (Get-JsonValue $d 'FBlk')
    $row['Edge Extensions'] = Get-JsonValue $d 'EX'
    $row['Chrome Extensions'] = Get-JsonValue $d 'CX'
    $row['Firefox Extensions'] = Get-JsonValue $d 'FX'
    $row['Script Error'] = Get-JsonValue $d 'err'
    if ($null -ne (Get-JsonValue $d 'tr')) { $row['Output Note'] = 'Columns dropped (size limit)' }

    $browsers = New-Object System.Collections.Generic.List[object]
    foreach ($c in $Channels) {
        $k = $c.Code
        $v = Get-JsonValue $d $k
        if ($null -eq $v) { continue }
        $tc = $null; $up = $null
        if ($c.Family -ne 'F') {
            $tc = ConvertTo-Proper (Get-JsonValue $d ($k + 'TC'))
            $up = ConvertTo-UpdatePolicyName (Get-JsonValue $d ($k + 'U'))
        }
        $b = [ordered]@{}
        foreach ($col in $BrowserColumns) { $b[$col] = $null }
        $b['Device'] = $dev
        $b['Browser'] = $c.Browser
        $b['Channel'] = $c.Channel
        $b['Version'] = $v
        $b['Major Version'] = ConvertTo-MajorVersion $v
        $b['Scope'] = ConvertTo-ScopeName (Get-JsonValue $d ($k + 's'))
        $b['Restart Pending'] = ConvertTo-Flag (Get-JsonValue $d ($k + 'RR'))
        $b['Target Channel'] = $tc
        $b['Update Policy'] = $up
        $b['Last Run'] = ConvertTo-Stamp (Get-JsonValue $d 't')
        $b['Entra Device ID'] = $Rec.EntraDeviceId
        $browsers.Add($b)
    }
    return @{ Device = $row; Browsers = $browsers }
}

# ================================================================== latest versions (public feeds, no sign-in)

$script:LatestList = New-Object System.Collections.Generic.List[object]
function ConvertTo-EdgeReleaseStamp {
    param($Value)
    if (-not $Value) { return $null }
    try { return ([DateTime]$Value).ToString('yyyy-MM-ddTHH:mm:ssZ') } catch { return [string]$Value }
}
function Add-Latest {
    param($Browser, $Channel, $Version, $Released, $Source)
    if ([string]::IsNullOrEmpty($Version)) { return }
    $script:LatestList.Add([ordered]@{ 'Browser' = $Browser; 'Channel' = $Channel; 'Latest Version' = $Version; 'Latest Major' = (ConvertTo-MajorVersion $Version)
            'Released (UTC)' = $Released; 'Source' = $Source; 'Checked (UTC)' = $RunTimeUtc.ToString('yyyy-MM-ddTHH:mm:ssZ') })
}

function Get-LatestVersions {
    # Edge: every channel, Windows x64, highest version listed
    try {
        $edge = Invoke-WithRetry { Invoke-RestMethod -Uri 'https://edgeupdates.microsoft.com/api/products' -Method Get }
        $stableReleases = @()
        foreach ($p in $edge) {
            if ($p.Product -notin @('Stable', 'Beta', 'Dev', 'Canary')) { continue }
            $win = @($p.Releases | Where-Object { $_.Platform -eq 'Windows' -and $_.Architecture -eq 'x64' })
            if ($p.Product -eq 'Stable') { $stableReleases = $win }
            $best = $win | Sort-Object -Property @{ Expression = { ConvertTo-VersionObject $_.ProductVersion } } -Descending | Select-Object -First 1
            if ($best) {
                Add-Latest 'Edge' $p.Product $best.ProductVersion (ConvertTo-EdgeReleaseStamp $best.PublishedTime) 'edgeupdates.microsoft.com'
            }
        }
        # Edge Extended Stable isn't in the feed (only Stable, Beta, Dev, Canary, and EdgeUpdate are listed), so calculate it.
        # Since 152, Extended Stable ships every fourth Stable major (152, 156, 160, ...), on the same day as that Stable major.
        # Extended Stable is the Stable app with TargetChannel = extended, so the Remediations rows say Channel Stable and
        # Target Channel Extended. Add-LatestColumns compares those rows with this entry.
        $stableRow = $script:LatestList | Where-Object { $_['Browser'] -eq 'Edge' -and $_['Channel'] -eq 'Stable' } | Select-Object -First 1
        if ($stableRow) {
            $stableMajor = [int]$stableRow['Latest Major']
            if ($stableMajor -lt 152) {
                $Warnings.Add("Edge Extended Stable not calculated: Stable is $stableMajor, and the every-fourth-major rule only holds from 152 on.")
            } else {
                $esMajor = [int]([math]::Floor($stableMajor / 4) * 4)
                $esBest = $stableReleases | Where-Object { (ConvertTo-MajorVersion $_.ProductVersion) -eq $esMajor } |
                    Sort-Object -Property @{ Expression = { ConvertTo-VersionObject $_.ProductVersion } } -Descending | Select-Object -First 1
                $esSource = 'calculated from edgeupdates.microsoft.com Stable (every 4th major since 152)'
                if ($esBest) {
                    Add-Latest 'Edge' 'Extended Stable' $esBest.ProductVersion (ConvertTo-EdgeReleaseStamp $esBest.PublishedTime) $esSource
                } else {
                    # The feed lists only the current Stable build, so older Extended Stable majors usually aren't there.
                    # Record the major only; Add-LatestColumns then compares on the major.
                    Add-Latest 'Edge' 'Extended Stable' ([string]$esMajor) $null $esSource
                    $Warnings.Add("Edge Extended Stable: the Edge feed has no Windows x64 Stable release for major $esMajor, so Latest.csv records the major only ($esMajor) and Extended Stable devices are compared on the major.")
                }
            }
        }
    } catch { $Warnings.Add('Edge latest-version feed failed: ' + $_.Exception.Message) }
    # Chrome: Version History API, Windows 64-bit, releases still being served. Latest = highest version
    # served to at least 10% of devices, so a 0.5% early rollout of the next major doesn't flag everyone.
    foreach ($ch in @(@('stable', 'Stable'), @('beta', 'Beta'), @('dev', 'Dev'), @('canary', 'Canary'))) {
        try {
            $u = 'https://versionhistory.googleapis.com/v1/chrome/platforms/win64/channels/{0}/versions/all/releases?filter=endtime=none' -f $ch[0]
            $res = Invoke-WithRetry { Invoke-RestMethod -Uri $u -Method Get }
            $cand = @($res.releases | Where-Object { [double]$_.fraction -ge 0.1 })
            if ($cand.Count -eq 0) { $cand = @($res.releases) }
            $best = $cand | Sort-Object -Property @{ Expression = { ConvertTo-VersionObject $_.version } } -Descending | Select-Object -First 1
            if ($best) {
                $rel = $null
                try { $rel = ([DateTime]$best.serving.startTime).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ') } catch { $rel = [string]$best.serving.startTime }
                Add-Latest 'Chrome' $ch[1] $best.version $rel 'versionhistory.googleapis.com'
            }
        } catch { $Warnings.Add("Chrome $($ch[1]) latest-version feed failed: " + $_.Exception.Message) }
    }
    # Firefox: product-details
    try {
        $ff = Invoke-WithRetry { Invoke-RestMethod -Uri 'https://product-details.mozilla.org/1.0/firefox_versions.json' -Method Get }
        Add-Latest 'Firefox' 'Release' $ff.LATEST_FIREFOX_VERSION ([string]$ff.LAST_RELEASE_DATE) 'product-details.mozilla.org'
        Add-Latest 'Firefox' 'ESR' $ff.FIREFOX_ESR $null 'product-details.mozilla.org'
        Add-Latest 'Firefox' 'Beta' $ff.LATEST_FIREFOX_DEVEL_VERSION $null 'product-details.mozilla.org'
        Add-Latest 'Firefox' 'Developer Edition' $ff.FIREFOX_DEVEDITION $null 'product-details.mozilla.org'
        Add-Latest 'Firefox' 'Nightly' $ff.FIREFOX_NIGHTLY $null 'product-details.mozilla.org'
    } catch { $Warnings.Add('Firefox latest-version feed failed: ' + $_.Exception.Message) }
}

function Add-LatestColumns {
    # Fills Latest Version, Latest Major, Majors Behind, and Behind Latest Build on a row that has Browser, Channel, Version.
    param($Row, $LatestIndex)
    $channel = $Row['Channel']
    # An Edge Stable install that follows Extended Stable (TargetChannel = extended) is compared with Extended Stable.
    if ($Row['Browser'] -eq 'Edge' -and $channel -eq 'Stable' -and ([string]$Row['Target Channel']).Trim() -in @('Extended', 'Extended Stable', 'Extendedstable')) {
        $channel = 'Extended Stable'
    }
    $l = $LatestIndex[('{0}|{1}' -f $Row['Browser'], $channel)]
    if (-not $l) { return }
    $Row['Latest Version'] = $l['Latest Version']
    $Row['Latest Major'] = $l['Latest Major']
    $maj = ConvertTo-MajorVersion $Row['Version']
    if ($null -ne $maj -and $null -ne $l['Latest Major']) { $Row['Majors Behind'] = [Math]::Max(0, [int]$l['Latest Major'] - $maj) }
    $have = ConvertTo-VersionObject $Row['Version']; $want = ConvertTo-VersionObject $l['Latest Version']
    if ($have -and $want) { $Row['Behind Latest Build'] = $(if ($have -lt $want) { 'Yes' } else { 'No' }) }
}

# ================================================================== source 1: Intune Remediations

function Get-RemediationsRecords {
    if ($DemoFolder) {
        $f = Join-Path $DemoFolder 'RemediationsExport.csv'
        if (-not (Test-Path -LiteralPath $f)) { return @() }
        return @(Import-Csv -LiteralPath $f | ForEach-Object {
                [pscustomobject]@{ DeviceName = $_.DeviceName; User = $_.UserName; EntraDeviceId = $_.EntraDeviceId; Model = $_.Model; JoinType = $_.JoinType
                    Reported = $_.Reported; Output = $_.PreRemediationDetectionScriptOutput }
            })
    }
    $id = $ScriptPackageId
    if ([string]::IsNullOrEmpty($id)) {
        $all = Invoke-GraphGetAll ($GraphRoot + '/beta/deviceManagement/deviceHealthScripts?$select=id,displayName')
        $hit = @($all | Where-Object { $_.displayName -eq $ScriptPackageName })
        if ($hit.Count -eq 0) { throw "No Remediations script package named '$ScriptPackageName' was found." }
        if ($hit.Count -gt 1) { throw "More than one script package is named '$ScriptPackageName'. Pass -ScriptPackageId instead." }
        $id = $hit[0].id
    }
    $base = "$GraphRoot/beta/deviceManagement/deviceHealthScripts/$id/deviceRunStates"
    $states = $null
    try {
        $states = Invoke-GraphGetAll ($base + '?$expand=managedDevice($select=id,deviceName,azureADDeviceId,userPrincipalName,model,joinType)')
    } catch {
        $Warnings.Add('deviceRunStates with expand failed, so devices were looked up separately: ' + $_.Exception.Message)
        $states = Invoke-GraphGetAll $base
    }
    $lookup = $null
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($s in $states) {
        $md = $s.managedDevice
        if (-not $md) {
            if ($null -eq $lookup) {
                $lookup = @{}
                foreach ($m in (Invoke-GraphGetAll ($GraphRoot + '/v1.0/deviceManagement/managedDevices?$select=id,deviceName,azureADDeviceId,userPrincipalName,model'))) { $lookup[$m.id] = $m }
            }
            # The run state id is {scriptId}:{managedDeviceId}
            $mid = ([string]$s.id).Split(':')[-1]
            $md = $lookup[$mid]
        }
        $reported = $null
        if ($s.lastStateUpdateDateTime) { $reported = ([DateTime]$s.lastStateUpdateDateTime).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ') }
        $out.Add([pscustomobject]@{
                DeviceName = $md.deviceName; User = $md.userPrincipalName; EntraDeviceId = $md.azureADDeviceId; Model = $md.model; JoinType = $md.joinType
                Reported = $reported; Output = $s.preRemediationDetectionScriptOutput
            })
    }
    return $out
}

# ================================================================== source 2: Defender advanced hunting (Graph runHuntingQuery)

$DefenderQuery = @'
let Browsers = DeviceTvmSoftwareInventory
| extend Browser = case(
    SoftwareVendor =~ "microsoft" and SoftwareName startswith "edge_chromium", "Edge",
    SoftwareVendor =~ "google" and SoftwareName in~ ("chrome", "chrome_for_mac"), "Chrome",
    SoftwareVendor =~ "mozilla" and SoftwareName startswith "firefox_esr", "Firefox ESR",
    SoftwareVendor =~ "mozilla" and SoftwareName in~ ("firefox", "firefox_for_mac"), "Firefox",
    "")
| where Browser != ""
| project DeviceId, DeviceName, OSPlatform, Browser, SoftwareName, SoftwareVersion, EndOfSupportStatus, EndOfSupportDate;
let Entra = DeviceInfo
| where Timestamp > ago(30d)
| summarize arg_max(Timestamp, AadDeviceId) by DeviceId
| project DeviceId, AadDeviceId;
Browsers
| join kind=leftouter Entra on DeviceId
| project DeviceId, DeviceName, AadDeviceId, OSPlatform, Browser, SoftwareName, SoftwareVersion, EndOfSupportStatus, EndOfSupportDate
'@

function Get-DefenderRows {
    $results = $null
    if ($DemoFolder) {
        $f = Join-Path $DemoFolder 'DefenderResults.json'
        if (-not (Test-Path -LiteralPath $f)) { return @() }
        $results = (Get-Content -LiteralPath $f -Raw | ConvertFrom-Json).results
    } else {
        $headers = @{ Authorization = 'Bearer ' + (Get-AccessToken $GraphRoot) }
        $body = @{ Query = $DefenderQuery } | ConvertTo-Json
        $resp = Invoke-WithRetry { Invoke-RestMethod -Uri "$GraphRoot/v1.0/security/runHuntingQuery" -Method Post -Headers $headers -Body $body -ContentType 'application/json; charset=utf-8' }
        $results = $resp.results
    }
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($r in $results) {
        $browser = [string]$r.Browser; $channel = 'Stable'
        if ($browser -eq 'Firefox') { $channel = 'Release' }
        if ($browser -eq 'Firefox ESR') { $browser = 'Firefox'; $channel = 'ESR' }
        $name = [string]$r.DeviceName
        $row = [ordered]@{}
        foreach ($col in $DefenderColumns) { $row[$col] = $null }
        # Defender often reports the FQDN in lower case; Intune shows the short name. Keep the short name in upper case.
        $row['Device'] = $name.Split('.')[0].ToUpperInvariant()
        $row['Entra Device ID'] = $r.AadDeviceId
        $row['Defender Device ID'] = $r.DeviceId
        $row['OS Platform'] = $r.OSPlatform
        $row['Browser'] = $browser
        $row['Channel'] = $channel
        $row['Software Name'] = $r.SoftwareName
        $row['Version'] = $r.SoftwareVersion
        $row['Major Version'] = ConvertTo-MajorVersion $r.SoftwareVersion
        $row['End Of Support Status'] = $r.EndOfSupportStatus
        $eos = $r.EndOfSupportDate
        if ($eos) { try { $eos = ([DateTime]$eos).ToUniversalTime().ToString('yyyy-MM-dd') } catch { $eos = [string]$r.EndOfSupportDate } }
        $row['End Of Support Date'] = $eos
        $out.Add($row)
    }
    return $out
}

# ================================================================== source 3: Intune Discovered apps (Graph detectedApps)

function Get-BrowserFromAppName {
    param([string]$Name)
    if ($Name -match 'Update|WebView|Helper|Maintenance|Installer') { return $null }
    if ($Name -match '^Microsoft Edge') {
        foreach ($ch in 'Beta', 'Dev', 'Canary') { if ($Name -match "\b$ch\b") { return @('Edge', $ch) } }
        return @('Edge', 'Stable')
    }
    if ($Name -match '^Google Chrome') {
        foreach ($ch in 'Beta', 'Dev', 'Canary') { if ($Name -match "\b$ch\b") { return @('Chrome', $ch) } }
        return @('Chrome', 'Stable')
    }
    if ($Name -match '^(Mozilla )?Firefox') {
        if ($Name -match '\bESR\b') { return @('Firefox', 'ESR') }
        if ($Name -match 'Developer Edition') { return @('Firefox', 'Developer Edition') }
        if ($Name -match '\bNightly\b') { return @('Firefox', 'Nightly') }
        if ($Name -match '\bBeta\b') { return @('Firefox', 'Beta') }
        return @('Firefox', 'Release')
    }
    return $null
}

function Get-EdgeTargetChannelByDevice {
    # The Edge Target Channel that Remediations reported for each device, keyed by Entra device ID and by device name.
    # Only the Edge Stable row carries it: a device switched with TargetChannel still runs the Stable app.
    param([object[]]$BrowserRows)
    $byId = @{}
    $byName = @{}
    foreach ($b in $BrowserRows) {
        if ($b['Browser'] -ne 'Edge' -or $b['Channel'] -ne 'Stable') { continue }
        $target = ([string]$b['Target Channel']).Trim()
        if (-not $target) { continue }
        $id = ([string]$b['Entra Device ID']).Trim().ToLowerInvariant()
        $name = ([string]$b['Device']).Trim().ToUpperInvariant()
        if ($id) { $byId[$id] = $target }
        if ($name) { $byName[$name] = $target }
    }
    return @{ ById = $byId; ByName = $byName }
}

function Get-PlainEdgeChannel {
    # Channel for a Discovered apps row named plain "Microsoft Edge". A device switched with TargetChannel
    # (Beta, Dev, Canary, or Extended Stable) keeps that name, so the name alone doesn't say Stable.
    # 1. If Remediations reported the device's Edge Target Channel, use it.
    # 2. Otherwise go by version: above the current Stable major is Beta; the Extended Stable major
    #    (4 x floor(Stable major / 4), since 152) while Stable is ahead of it is Extended Stable; the rest is Stable.
    param($TargetChannel, $Version, $StableMajor)
    $target = ([string]$TargetChannel).Trim()
    if ($target -in @('Stable', 'Beta', 'Dev', 'Canary')) { return $target }
    if ($target -in @('Extended', 'Extended Stable', 'Extendedstable')) { return 'Extended Stable' }
    $major = ConvertTo-MajorVersion $Version
    if ($null -eq $major -or $null -eq $StableMajor) { return 'Stable' }
    if ($major -gt $StableMajor) { return 'Beta' }
    $extendedStableMajor = [int]([math]::Floor($StableMajor / 4) * 4)
    if ($StableMajor -ge 152 -and $major -eq $extendedStableMajor -and $major -lt $StableMajor) { return 'Extended Stable' }
    return 'Stable'
}

function Get-DiscoveredRows {
    $apps = $null
    if ($DemoFolder) {
        $f = Join-Path $DemoFolder 'DiscoveredApps.json'
        if (-not (Test-Path -LiteralPath $f)) { return @() }
        $apps = Get-Content -LiteralPath $f -Raw | ConvertFrom-Json
    } else {
        $apps = Invoke-GraphGetAll ($GraphRoot + '/v1.0/deviceManagement/detectedApps?$select=id,displayName,version,publisher,platform')
    }
    # Plain "Microsoft Edge" rows are labeled with the device's Edge Target Channel from Remediations when there is one.
    $edgeTargets = Get-EdgeTargetChannelByDevice $browserRows
    $stableMajor = $null
    if ($latestIndex.ContainsKey('Edge|Stable')) { $stableMajor = $latestIndex['Edge|Stable']['Latest Major'] }

    $out = New-Object System.Collections.Generic.List[object]
    foreach ($a in $apps) {
        $bc = Get-BrowserFromAppName ([string]$a.displayName)
        if (-not $bc) { continue }
        $devs = $a.managedDevices
        if (-not $DemoFolder) {
            $devs = Invoke-GraphGetAll ($GraphRoot + '/v1.0/deviceManagement/detectedApps/' + $a.id + '/managedDevices?$select=id,deviceName,azureADDeviceId,operatingSystem')
        }
        foreach ($m in $devs) {
            $row = [ordered]@{}
            foreach ($col in $DiscoveredColumns) { $row[$col] = $null }
            $row['Device'] = $m.deviceName
            $row['Entra Device ID'] = $m.azureADDeviceId
            $row['OS'] = $m.operatingSystem
            $row['Browser'] = $bc[0]
            $row['Channel'] = $bc[1]
            if (([string]$a.displayName).Trim() -eq 'Microsoft Edge') {
                $target = $null
                $id = ([string]$m.azureADDeviceId).Trim().ToLowerInvariant()
                $name = ([string]$m.deviceName).Trim().ToUpperInvariant()
                if ($id -and $edgeTargets.ById.ContainsKey($id)) { $target = $edgeTargets.ById[$id] }
                elseif ($name -and $edgeTargets.ByName.ContainsKey($name)) { $target = $edgeTargets.ByName[$name] }
                $row['Channel'] = Get-PlainEdgeChannel $target $a.version $stableMajor
            }
            $row['App Name'] = $a.displayName
            $row['Version'] = $a.version
            $row['Major Version'] = ConvertTo-MajorVersion $a.version
            $row['Publisher'] = $a.publisher
            $row['Platform'] = $a.platform
            $out.Add($row)
        }
    }
    return $out
}

# ================================================================== output helpers

function ConvertTo-CsvText {
    # Always writes the header, even with zero rows, so Power BI never loses a column.
    param([object[]]$Rows, [string[]]$Columns)
    $sb = [System.Text.StringBuilder]::new()
    $q = { param($v) if ($null -eq $v) { '' } else { '"' + ([string]$v).Replace('"', '""') + '"' } }
    [void]$sb.AppendLine((($Columns | ForEach-Object { & $q $_ }) -join ','))
    foreach ($r in $Rows) {
        $vals = foreach ($c in $Columns) { & $q $r[$c] }
        [void]$sb.AppendLine(($vals -join ','))
    }
    return $sb.ToString()
}

function Save-Output {
    param([string]$Name, [string]$Text)
    $bytes = [System.Text.UTF8Encoding]::new($false).GetBytes($Text)
    if ($OutFolder) {
        $p = Join-Path $OutFolder $Name
        $dir = Split-Path -Parent $p
        if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        [System.IO.File]::WriteAllBytes($p, $bytes)
        return
    }
    $uri = 'https://{0}.blob.core.windows.net/{1}/{2}' -f $StorageAccount, $Container, $Name
    $headers = @{
        Authorization    = 'Bearer ' + (Get-AccessToken 'https://storage.azure.com/')
        'x-ms-version'   = '2023-11-03'
        'x-ms-blob-type' = 'BlockBlob'
    }
    Invoke-WithRetry { Invoke-RestMethod -Uri $uri -Method Put -Headers $headers -Body $bytes -ContentType 'text/csv; charset=utf-8' } | Out-Null
}

function Send-ToLogAnalytic {
    param([object[]]$Rows)
    $endpoint = $LogsIngestionEndpoint.TrimEnd('/')
    $uri = '{0}/dataCollectionRules/{1}/streams/{2}?api-version=2023-01-01' -f $endpoint, $DcrImmutableId, $StreamName
    $sent = 0
    for ($i = 0; $i -lt $Rows.Count; $i += 400) {
        $chunk = $Rows[$i..([Math]::Min($i + 399, $Rows.Count - 1))]
        $json = ConvertTo-Json -InputObject @($chunk) -Depth 4 -Compress
        $headers = @{ Authorization = 'Bearer ' + (Get-AccessToken 'https://monitor.azure.com/') }
        $body = [System.Text.UTF8Encoding]::new($false).GetBytes($json)
        Invoke-WithRetry { Invoke-RestMethod -Uri $uri -Method Post -Headers $headers -Body $body -ContentType 'application/json' } | Out-Null
        $sent += $chunk.Count
    }
    return $sent
}

function ConvertTo-LogRow {
    param([string]$Source, $Row, [string]$OS, [string]$Stamp)
    return [ordered]@{
        TimeGenerated = $Stamp; Source = $Source; Device = $Row['Device']; EntraDeviceId = [string]$Row['Entra Device ID']; OSPlatform = $OS
        Browser = $Row['Browser']; Channel = $Row['Channel']; Version = [string]$Row['Version']; MajorVersion = $Row['Major Version']
        Scope = $Row['Scope']; RestartPending = ($Row['Restart Pending'] -eq 'Yes')
        TargetChannel = $Row['Target Channel']; UpdatePolicy = $Row['Update Policy']; EndOfSupportStatus = $Row['End Of Support Status']
        LatestVersion = [string]$Row['Latest Version']; LatestMajor = $Row['Latest Major']; MajorsBehind = $Row['Majors Behind']
        BehindLatestBuild = ($Row['Behind Latest Build'] -eq 'Yes')
    }
}

# ================================================================== main

if (-not $OutFolder -and -not $StorageAccount) { throw 'Pass -StorageAccount (Azure) or -OutFolder (local test).' }
$dest = "$StorageAccount/$Container"
if ($OutFolder) { $dest = $OutFolder }
Write-Step ('Browser inventory export started. Destination: {0}' -f $dest)
$runInfo = New-Object System.Collections.Generic.List[object]
$stamp = $RunTimeUtc.ToString('yyyy-MM-ddTHH:mm:ssZ')
function Add-RunInfo {
    param($Source, $Rows, $Status, $Note)
    $runInfo.Add([ordered]@{ 'Run Time (UTC)' = $stamp; 'Source' = $Source; 'Rows' = $Rows; 'Status' = $Status; 'Note' = $Note })
}

# Latest versions
if ($DemoFolder -and (Test-Path -LiteralPath (Join-Path $DemoFolder 'Latest.json'))) {
    foreach ($l in (Get-Content -LiteralPath (Join-Path $DemoFolder 'Latest.json') -Raw | ConvertFrom-Json -AsHashtable)) { $script:LatestList.Add($l) }
} else { Get-LatestVersions }
$latest = $script:LatestList.ToArray()
$latestIndex = @{}
foreach ($l in $latest) { $latestIndex[('{0}|{1}' -f $l['Browser'], $l['Channel'])] = $l }
Add-RunInfo 'Latest versions' $latest.Count 'OK' $null
Write-Step ("Latest versions: {0} browser channels" -f $latest.Count)

# Remediations
$deviceRows = New-Object System.Collections.Generic.List[object]
$browserRows = New-Object System.Collections.Generic.List[object]
try {
    $recs = @(Get-RemediationsRecords)
    $skipped = 0
    foreach ($rec in $recs) {
        $res = ConvertFrom-RunState $rec
        if ($null -eq $res) { $skipped++; continue }
        $deviceRows.Add($res.Device)
        foreach ($b in $res.Browsers) { Add-LatestColumns $b $latestIndex; $browserRows.Add($b) }
    }
    $note = $null
    if ($skipped) { $note = "$skipped results had no readable JSON (not run yet, or an error)" }
    Add-RunInfo 'Intune Remediations' $deviceRows.Count 'OK' $note
    Write-Step ("Remediations: {0} devices, {1} browser rows, {2} skipped" -f $deviceRows.Count, $browserRows.Count, $skipped)
} catch {
    Add-RunInfo 'Intune Remediations' 0 'Failed' $_.Exception.Message
    Write-Warning ('Remediations failed: ' + $_.Exception.Message)
}

# Defender
$defenderRows = New-Object System.Collections.Generic.List[object]
if ($IncludeDefender) {
    try {
        foreach ($r in (Get-DefenderRows)) { Add-LatestColumns $r $latestIndex; $defenderRows.Add($r) }
        Add-RunInfo 'Defender' $defenderRows.Count 'OK' $null
        Write-Step ("Defender: {0} rows" -f $defenderRows.Count)
    } catch {
        Add-RunInfo 'Defender' 0 'Failed' $_.Exception.Message
        Write-Warning ('Defender failed: ' + $_.Exception.Message)
    }
} else { Add-RunInfo 'Defender' 0 'Skipped' 'IncludeDefender is false' }

# Discovered apps
$discoveredRows = New-Object System.Collections.Generic.List[object]
if ($IncludeDiscoveredApps) {
    try {
        foreach ($r in (Get-DiscoveredRows)) { Add-LatestColumns $r $latestIndex; $discoveredRows.Add($r) }
        Add-RunInfo 'Discovered apps' $discoveredRows.Count 'OK' $null
        Write-Step ("Discovered apps: {0} rows" -f $discoveredRows.Count)
    } catch {
        Add-RunInfo 'Discovered apps' 0 'Failed' $_.Exception.Message
        Write-Warning ('Discovered apps failed: ' + $_.Exception.Message)
    }
} else { Add-RunInfo 'Discovered apps' 0 'Skipped' 'IncludeDiscoveredApps is false' }

# Coverage: which source sees which device (matched on Entra device ID, then on device name)
$cov = [ordered]@{}
$nameIndex = @{}
function Add-Coverage {
    param($Name, $EntraId, $Flag)
    $upper = ([string]$Name).ToUpperInvariant()
    $key = $null
    if ($EntraId) { $key = ([string]$EntraId).ToLowerInvariant() }
    elseif ($upper -and $nameIndex.ContainsKey($upper)) { $key = $nameIndex[$upper] }
    else { $key = 'name:' + $upper }
    if (-not $cov.Contains($key)) {
        $cov[$key] = [ordered]@{ 'Device' = $Name; 'Entra Device ID' = $EntraId; 'In Remediations' = 'No'; 'In Defender' = 'No'; 'In Discovered Apps' = 'No' }
    }
    if ($upper -and -not $nameIndex.ContainsKey($upper)) { $nameIndex[$upper] = $key }
    $cov[$key][$Flag] = 'Yes'
}
foreach ($d in $deviceRows) { Add-Coverage $d['Device'] $d['Entra Device ID'] 'In Remediations' }
foreach ($d in $defenderRows) { Add-Coverage $d['Device'] $d['Entra Device ID'] 'In Defender' }
foreach ($d in $discoveredRows) { Add-Coverage $d['Device'] $d['Entra Device ID'] 'In Discovered Apps' }
$coverageRows = @($cov.Values)

foreach ($w in $Warnings) { Add-RunInfo 'Warning' 0 'Warning' $w; Write-Warning $w }

# Write files
$sortKey = @{ Expression = { $_['Device'] } }
$files = [ordered]@{
    'Devices.csv'        = (ConvertTo-CsvText @($deviceRows | Sort-Object $sortKey -Stable) $DeviceColumns)
    'Browsers.csv'       = (ConvertTo-CsvText @($browserRows | Sort-Object $sortKey -Stable) $BrowserColumns)
    'Defender.csv'       = (ConvertTo-CsvText @($defenderRows | Sort-Object $sortKey -Stable) $DefenderColumns)
    'DiscoveredApps.csv' = (ConvertTo-CsvText @($discoveredRows | Sort-Object $sortKey -Stable) $DiscoveredColumns)
    'Latest.csv'         = (ConvertTo-CsvText $latest $LatestColumns)
    'Coverage.csv'       = (ConvertTo-CsvText @($coverageRows | Sort-Object $sortKey -Stable) $CoverageColumns)
    'RunInfo.csv'        = (ConvertTo-CsvText $runInfo.ToArray() $RunInfoColumns)
}
foreach ($name in $files.Keys) {
    Save-Output $name $files[$name]
    if ($KeepHistory) { Save-Output ('history/{0}/{1}' -f $RunTimeUtc.ToString('yyyy-MM-dd'), $name) $files[$name] }
}
$extra = ''
if ($KeepHistory) { $extra = ' (plus a dated copy under history/)' }
Write-Step ("Wrote {0} files{1}" -f $files.Count, $extra)

# Optional: Log Analytics
if ($LogsIngestionEndpoint -and $DcrImmutableId) {
    try {
        $la = New-Object System.Collections.Generic.List[object]
        foreach ($r in $browserRows) { $la.Add((ConvertTo-LogRow 'Intune Remediations' $r 'Windows' $stamp)) }
        foreach ($r in $defenderRows) { $la.Add((ConvertTo-LogRow 'Defender' $r $r['OS Platform'] $stamp)) }
        foreach ($r in $discoveredRows) { $la.Add((ConvertTo-LogRow 'Discovered apps' $r $r['OS'] $stamp)) }
        $n = 0
        if ($la.Count -gt 0) { $n = Send-ToLogAnalytic $la.ToArray() }
        Write-Step ("Log Analytics: sent {0} rows to {1}" -f $n, $StreamName)
    } catch { Write-Warning ('Log Analytics send failed: ' + $_.Exception.Message) }
}

Write-Step 'Done.'
