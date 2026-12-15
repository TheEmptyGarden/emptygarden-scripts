<#
.SYNOPSIS
    Turns an Intune Remediations Device status export from Detect-BrowserInventory.ps1 into
    readable Devices and Browsers tables, as one Excel workbook or two CSV files.

.DESCRIPTION
    Detect-BrowserInventory.ps1 writes one line of compact JSON per device with short keys,
    because Intune keeps at most 2,048 characters of script output. This converter reads the
    Device status export (CSV), parses that JSON, and writes friendly tables. You never need
    the key list.

    Devices   One row per device: OS build, default browser, last run, the Edge and Chrome
              Stable versions and the Firefox Release version, the Edge and Chrome target
              channel and update policy, relaunch notification, extension blocking, and
              extension counts. The other channels are on the Browsers sheet.
    Browsers  One row per device, browser, and channel, with scope and restart pending.
              Handy for PivotTables and filters.

    Output
      If the ImportExcel module is available (and -NoExcel is not used), it writes one
      BrowserInventory.xlsx with two worksheets, Devices and Browsers, formatted as Excel
      tables, and prints the path.
      Otherwise it writes BrowserInventory-Devices.csv and BrowserInventory-Browsers.csv
      (UTF-8) and prints a one-line tip to install ImportExcel.

    Times: the detection script stamps each run in UTC. "Last Run (Local)" converts that stamp
    to the time zone of the computer running this script.

    Runs in Windows PowerShell 5.1 and PowerShell 7 on Windows and macOS.

    Version 1.0 (December 2026). Provided as is. Test in a lab before you rely on it.

.PARAMETER Path
    The Intune Remediations Device status export (.csv).

.PARAMETER OutFolder
    Folder for the output files. Defaults to the folder that holds the export.

.PARAMETER NoExcel
    Always write the two CSV files, even when the ImportExcel module is available.

.EXAMPLE
    .\Convert-BrowserInventory.ps1 -Path .\DeviceStatus.csv

    Reads the export and writes BrowserInventory.xlsx (or the two CSV files) next to it.

.EXAMPLE
    pwsh ./Convert-BrowserInventory.ps1 -Path ~/Downloads/DeviceStatus.csv -OutFolder ~/Downloads/Inventory

    macOS or PowerShell 7, writing the output to another folder.

.EXAMPLE
    .\Convert-BrowserInventory.ps1 -Path .\DeviceStatus.csv -NoExcel

    Forces the two CSV files.

.NOTES
    Companion scripts: Detect-BrowserInventory.ps1 (Intune Remediations, detection only).
    Install ImportExcel with: Install-Module ImportExcel -Scope CurrentUser
    License: MIT.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true, Position = 0)]
    [ValidateNotNullOrEmpty()]
    [string]$Path,

    [string]$OutFolder,

    [switch]$NoExcel
)

$ErrorActionPreference = 'Stop'

# ------------------------------------------------------------------ helpers

function Get-NormName {
    # Header names differ a little between exports: ignore case, spaces, underscores, and dashes.
    param([string]$Name)
    if ($null -eq $Name) { return '' }
    return ($Name -replace '[\s_\-]', '').ToLowerInvariant()
}

function ConvertFrom-InventoryJson {
    # Takes everything from the first { to the last }, so output wrapped in quotes, [ ], or other text still parses.
    param($Value)
    if ($null -eq $Value) { return $null }
    $s = [string]$Value
    $a = $s.IndexOf('{')
    $b = $s.LastIndexOf('}')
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
    # Case-sensitive on purpose: the indexer is case-insensitive, and 'err' would match 'ERR'
    # (Edge Stable restart pending). The detection script writes keys in exact case.
    foreach ($p in $Data.PSObject.Properties) {
        if ($p.Name -ceq $Key) { return $p.Value }
    }
    return $null
}

function ConvertTo-Number {
    param($Value)
    if ($null -eq $Value) { return $null }
    $n = 0.0
    $ok = [double]::TryParse([string]$Value, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$n)
    if ($ok) { return $n }
    return $null
}

function ConvertTo-Flag {
    # 1 becomes Yes, anything else stays blank
    param($Value)
    if ((ConvertTo-Number $Value) -eq 1) { return 'Yes' }
    return $null
}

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

function ConvertTo-LocationName {
    param($Value)
    switch -CaseSensitive ([string]$Value) {
        'PF'  { return 'Program Files' }
        'P86' { return 'Program Files (x86)' }
        'LA'  { return 'Local AppData' }
    }
    return $Value
}

function ConvertTo-Proper {
    # Same as Text.Proper: first letter of each word upper, the rest lower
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
    # t is yyMMddHHmm in UTC
    param($Value)
    if ($null -eq $Value) { return $null }
    $s = [string]$Value
    if ($s -notmatch '^\d{10}$') { return $null }
    try {
        $dt = New-Object System.DateTime (2000 + [int]$s.Substring(0, 2)), ([int]$s.Substring(2, 2)), ([int]$s.Substring(4, 2)), ([int]$s.Substring(6, 2)), ([int]$s.Substring(8, 2)), 0
        return [System.DateTime]::SpecifyKind($dt, [System.DateTimeKind]::Utc)
    } catch { return $null }
}

function ConvertTo-LocalStamp {
    param($Utc)
    if ($null -eq $Utc) { return $null }
    return [System.DateTime]::SpecifyKind($Utc.ToLocalTime(), [System.DateTimeKind]::Unspecified)
}

function ConvertTo-MajorVersion {
    param($Value)
    if ($null -eq $Value) { return $null }
    $first = ([string]$Value).Split('.')[0]
    $n = 0
    if ([int]::TryParse($first, [ref]$n)) { return $n }
    return $null
}

function Test-IsEmptyValue {
    param($Value)
    return ($null -eq $Value -or ([string]$Value) -eq '')
}

# Every browser and channel the detection script can report (Code = the short key in the JSON)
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

# ------------------------------------------------------------------ read the export

$inFile = $null
try { $inFile = (Resolve-Path -LiteralPath $Path -ErrorAction Stop).ProviderPath } catch {
    throw "File not found: $Path"
}
if ([System.IO.Path]::GetExtension($inFile) -match '^\.xlsx?$') {
    throw 'This converter reads the CSV export. In Excel, save the .xlsx as CSV (CSV UTF-8) and pass that file, or export Device status again as CSV.'
}

if ([string]::IsNullOrWhiteSpace($OutFolder)) {
    $outDir = Split-Path -Parent $inFile
} else {
    if (-not (Test-Path -LiteralPath $OutFolder)) { New-Item -ItemType Directory -Path $OutFolder -Force | Out-Null }
    $outDir = (Resolve-Path -LiteralPath $OutFolder).ProviderPath
}

$rows = @(Import-Csv -LiteralPath $inFile -Encoding UTF8)
if ($rows.Count -eq 0) { throw "The export has no data rows: $inFile" }

$headers = @($rows[0].PSObject.Properties.Name)
function Find-Column {
    param([string[]]$Candidates)
    foreach ($h in $headers) {
        if ($Candidates -contains (Get-NormName $h)) { return $h }
    }
    return $null
}
$outCol   = Find-Column @('preremediationdetectionscriptoutput', 'preremediationdetectionoutput')
$nameCol  = Find-Column @('devicename')
$modelCol = Find-Column @('model')
$joinCol  = Find-Column @('jointype')
if (-not $outCol) {
    throw ("The export has no PreRemediationDetectionScriptOutput column. Columns found: " + ($headers -join ', '))
}

$inventory = New-Object System.Collections.Generic.List[object]
$skipped = 0
foreach ($r in $rows) {
    $data = ConvertFrom-InventoryJson $r.$outCol
    if ($null -eq $data) { $skipped++; continue }
    $dev = $null
    if ($nameCol) { $dev = $r.$nameCol }
    if (Test-IsEmptyValue $dev) { $dev = Get-JsonValue $data 'n' }
    $model = $null; if ($modelCol) { $model = $r.$modelCol }
    $join  = $null; if ($joinCol)  { $join  = $r.$joinCol }
    $inventory.Add([pscustomobject]@{ DeviceName = $dev; Model = $model; JoinType = $join; Data = $data })
}
if ($inventory.Count -eq 0) { throw 'No rows in the export had browser inventory JSON that could be read.' }

# ------------------------------------------------------------------ Devices (one row per device)

$devices = New-Object System.Collections.Generic.List[object]
$seq = 0
foreach ($rec in $inventory) {
    $d = $rec.Data
    $row = [ordered]@{}
    $row['Device']           = $rec.DeviceName
    $row['Model']            = $rec.Model
    $row['Join Type']        = $rec.JoinType
    $row['OS Build']         = Get-JsonValue $d 'b'
    $row['Default Browser']  = ConvertTo-DefaultBrowserName (Get-JsonValue $d 'db')
    $utc = ConvertTo-Stamp (Get-JsonValue $d 't')
    $row['Last Run (Local)'] = ConvertTo-LocalStamp $utc

    # The Edge and Chrome Stable installs and the Firefox Release install. A Stable install keeps
    # its name when TargetChannel moves it to another channel, so the columns don't say Stable.
    $row['Edge Version']         = Get-JsonValue $d 'E'
    $row['Edge Target Channel']  = ConvertTo-Proper (Get-JsonValue $d 'ETC')
    $row['Edge Update Policy']   = ConvertTo-UpdatePolicyName (Get-JsonValue $d 'EU')
    $row['Chrome Version']        = Get-JsonValue $d 'C'
    $row['Chrome Target Channel'] = ConvertTo-Proper (Get-JsonValue $d 'CTC')
    $row['Chrome Update Policy']  = ConvertTo-UpdatePolicyName (Get-JsonValue $d 'CU')
    $row['Firefox Version']       = Get-JsonValue $d 'F'

    $row['Edge Relaunch Notification']     = ConvertTo-RelaunchName (Get-JsonValue $d 'ERN')
    $row['Chrome Relaunch Notification']   = ConvertTo-RelaunchName (Get-JsonValue $d 'CRN')
    $row['Edge Blocks All Extensions']     = ConvertTo-YesNo (Get-JsonValue $d 'EBlk')
    $row['Chrome Blocks All Extensions']   = ConvertTo-YesNo (Get-JsonValue $d 'CBlk')
    $row['Firefox Blocks All Extensions']  = ConvertTo-YesNo (Get-JsonValue $d 'FBlk')
    $row['Edge Extensions']                = Get-JsonValue $d 'EX'
    $row['Chrome Extensions']              = Get-JsonValue $d 'CX'
    $row['Firefox Extensions']             = Get-JsonValue $d 'FX'
    $row['Script Error']                   = Get-JsonValue $d 'err'
    $note = $null
    if ($null -ne (Get-JsonValue $d 'tr')) { $note = 'Columns dropped (size limit)' }
    $row['Output Note']                    = $note

    $row['_Seq'] = $seq; $seq++
    $devices.Add([pscustomobject]$row)
}

$deviceCols = @($devices[0].PSObject.Properties.Name | Where-Object { $_ -ne '_Seq' })
# Script Error and Output Note only appear when at least one device has them
foreach ($col in @('Script Error', 'Output Note')) {
    $any = $false
    foreach ($x in $devices) { if (-not (Test-IsEmptyValue $x.$col)) { $any = $true } }
    if (-not $any) { $deviceCols = @($deviceCols | Where-Object { $_ -ne $col }) }
}
# Sort by device, keeping the export's order for ties (Sort-Object is not stable in Windows PowerShell 5.1)
$devicesOut = @($devices | Sort-Object -Property @{ Expression = 'Device'; Ascending = $true }, @{ Expression = '_Seq'; Ascending = $true } | Select-Object -Property $deviceCols)

# ------------------------------------------------------------------ Browsers (one row per device, browser, channel)

$browserCols = @('Device', 'Browser', 'Channel', 'Version', 'Major Version', 'Scope', 'Restart Pending', 'Target Channel', 'Update Policy', 'Last Run (Local)')
$browsers = New-Object System.Collections.Generic.List[object]
$seq = 0
foreach ($rec in $inventory) {
    $d = $rec.Data
    foreach ($c in $Channels) {
        $k = $c.Code
        $v = Get-JsonValue $d $k
        if ($null -eq $v) { continue }
        $tc = $null; $up = $null
        if ($c.Family -ne 'F') {
            $tc = ConvertTo-Proper (Get-JsonValue $d ($k + 'TC'))
            $up = ConvertTo-UpdatePolicyName (Get-JsonValue $d ($k + 'U'))
        }
        $browsers.Add([pscustomobject][ordered]@{
            '_Seq'                      = $seq
            'Device'                    = $rec.DeviceName
            'Browser'                   = $c.Browser
            'Channel'                   = $c.Channel
            'Version'                   = $v
            'Major Version'             = ConvertTo-MajorVersion $v
            'Scope'                     = ConvertTo-ScopeName (Get-JsonValue $d ($k + 's'))
            'Restart Pending'           = ConvertTo-Flag (Get-JsonValue $d ($k + 'RR'))
            'Target Channel'            = $tc
            'Update Policy'             = $up
            'Last Run (Local)'          = ConvertTo-LocalStamp (ConvertTo-Stamp (Get-JsonValue $d 't'))
        })
        $seq++
    }
}
$browsersOut = @($browsers | Sort-Object -Property @{ Expression = 'Device'; Ascending = $true }, @{ Expression = '_Seq'; Ascending = $true } | Select-Object -Property $browserCols)

# ------------------------------------------------------------------ write output

$useExcel = $false
if (-not $NoExcel) {
    $useExcel = [bool](Get-Module -ListAvailable -Name ImportExcel)
}

Write-Host ("Devices read: {0}   rows skipped (no readable JSON): {1}" -f $inventory.Count, $skipped)

if ($useExcel) {
    Import-Module ImportExcel -ErrorAction Stop
    $xlsx = Join-Path $outDir 'BrowserInventory.xlsx'
    if (Test-Path -LiteralPath $xlsx) { Remove-Item -LiteralPath $xlsx -Force }
    # NoNumberConversion keeps versions such as 162.0 as text instead of turning them into the number 162
    # Header row in Cornflower Blue (#6495ED), with white bold text.
    $devicesOut  | Export-Excel -Path $xlsx -WorksheetName 'Devices'  -TableName 'Devices'  -TableStyle Light1 -AutoSize -FreezeTopRow -BoldTopRow -NoNumberConversion *
    $browsersOut | Export-Excel -Path $xlsx -WorksheetName 'Browsers' -TableName 'Browsers' -TableStyle Light1 -AutoSize -FreezeTopRow -BoldTopRow -NoNumberConversion *
    $pkg = Open-ExcelPackage -Path $xlsx
    foreach ($ws in $pkg.Workbook.Worksheets) {
        if (-not $ws.Dimension) { continue }
        $header = $ws.Cells[1, 1, 1, $ws.Dimension.End.Column]
        $header.Style.Fill.PatternType = [OfficeOpenXml.Style.ExcelFillStyle]::Solid
        $header.Style.Fill.BackgroundColor.SetColor([System.Drawing.Color]::FromArgb(100, 149, 237))
        $header.Style.Font.Color.SetColor([System.Drawing.Color]::White)
        $header.Style.Font.Bold = $true
    }
    Close-ExcelPackage $pkg
    Write-Host ("Workbook written: {0}" -f $xlsx)
} else {
    $devCsv = Join-Path $outDir 'BrowserInventory-Devices.csv'
    $brCsv  = Join-Path $outDir 'BrowserInventory-Browsers.csv'
    $utf8Bom = New-Object System.Text.UTF8Encoding $true
    if ($PSVersionTable.PSVersion.Major -le 5) {
        $devicesOut  | Export-Csv -LiteralPath $devCsv -NoTypeInformation -Encoding UTF8
        $browsersOut | Export-Csv -LiteralPath $brCsv  -NoTypeInformation -Encoding UTF8
    } else {
        $devicesOut  | Export-Csv -LiteralPath $devCsv -Encoding UTF8
        $browsersOut | Export-Csv -LiteralPath $brCsv  -Encoding UTF8
    }
    foreach ($f in @($devCsv, $brCsv)) {
        $txt = [System.IO.File]::ReadAllText($f)
        [System.IO.File]::WriteAllText($f, $txt, $utf8Bom)
    }
    Write-Host ("CSV written: {0}" -f $devCsv)
    Write-Host ("CSV written: {0}" -f $brCsv)
    if (-not $NoExcel) {
        Write-Host 'Tip: Install-Module ImportExcel -Scope CurrentUser   (then run again for a single formatted workbook)'
    }
}
