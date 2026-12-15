<#
.SYNOPSIS
    Intune Remediations detection script (detection only). Writes ONE line of compact JSON
    with the browser inventory of this device, and always exits 0.

.DESCRIPTION
    Intune keeps at most 2,048 characters of script output, so the object is flat, uses short
    fixed column names, and is built in priority order. A length guard drops the lowest
    priority groups first and adds "tr":N (N = number of groups dropped) if it had to.

    Priority order (highest first)
      1  n device name, b OS build, db default browser (E, C, F, or O), t UTC timestamp yyMMddHHmm
      2  browsers: one version column per install plus a scope column (M machine, U user)
         E EB ED EC           Edge Stable, Beta, Dev, Canary
         C CB CD CC           Chrome Stable, Beta, Dev, Canary
         F FE FB FD FN        Firefox Release, ESR, Beta, Developer Edition, Nightly
         Es, EBs, ...         scope of that install
      3  flags, emitted only when true (saves space): one per install that was found
         ERR EBRR EDRR ECRR, CRR CBRR CDRR CCRR               1 = restart pending: the browser is running and Chromium has
                                                              staged an update (new_msedge.exe or new_chrome.exe sits in the
                                                              Application folder, or a newer version folder than the running
                                                              exe exists). Firefox is running-only: it has no reliable
                                                              staged-update marker.
      4  policies (HKLM only, when set):
         ETC EBTC EDTC ECTC   Edge Update TargetChannel per channel
         EU EBU EDU ECU, CU CBU CDU CCU   Update policy per channel (Edge Update, Google Update)
         EUdef CUdef          UpdateDefault
         CTC CBTC CDTC CCTC   Google Update TargetChannel per channel
         ERN CRN              RelaunchNotification (Edge, Chrome)
         EBlk CBlk FBlk       1 = all extensions blocked, 0 = not (always present)
      5  extension counts: EX CX FX (user-installed, all profiles, all channels)

    Not in the output: whether a browser is running, and where it is installed. Restart pending
    still checks whether the browser is running, but only the restart-pending flag is written.

    Interactive runs: when you run it by hand in a console (not as SYSTEM, output not redirected) it first
    prints a readable table (Browser, Channel, Version, Scope, Running, Restart pending, Install path) and then
    the JSON line. Intune runs it as SYSTEM or with redirected output, so Intune only ever sees the JSON line.
    Detection scripts cannot take parameters, so the mode is picked automatically.

    The t value is UTC (yyMMddHHmm).

    Intune settings: Run this script using the logged-on credentials = No (system context),
    Enforce script signature check = No, Run script in 64-bit PowerShell = Yes.
    Per-user installs and extensions are found by scanning every profile on the device.
.EXAMPLE
    Upload this file as the detection script of an Intune Remediations script package
    (detection only, no remediation script). After the devices report, export Device status
    and run:  .\Convert-BrowserInventory.ps1 -Path .\DeviceStatus.csv

.EXAMPLE
    powershell.exe -ExecutionPolicy Bypass -File .\Detect-BrowserInventory.ps1

    Run it by hand to see the readable table followed by the JSON line.

.NOTES
    Version 2.0 (December 2026): adds running and restart-pending flags and the readable table
    for interactive runs. Companion script: Convert-BrowserInventory.ps1.
    Provided as is. Test in a lab before you deploy it.
    License: MIT.
#>

$ErrorActionPreference = 'SilentlyContinue'
$LimitChars = 2000

# Interactive (human at a console) or Intune (SYSTEM, or output captured)?
$IsSystem = $false
try { $IsSystem = [Security.Principal.WindowsIdentity]::GetCurrent().IsSystem } catch { }
$ShowTable = $false
try {
    if ($env:EG_BI_TABLE -eq '1') { $ShowTable = $true }
    elseif ((-not $IsSystem) -and [Environment]::UserInteractive -and (-not [Console]::IsOutputRedirected)) { $ShowTable = $true }
} catch { }

# Make sure we run in 64-bit PowerShell, so registry and Program Files are not redirected
try {
    if ([Environment]::Is64BitOperatingSystem -and -not [Environment]::Is64BitProcess) {
        $sn = Join-Path $env:windir 'sysnative\WindowsPowerShell\v1.0\powershell.exe'
        if ((Test-Path -LiteralPath $sn) -and $PSCommandPath) {
            if ($ShowTable) { $env:EG_BI_TABLE = '1' }
            & $sn -NoProfile -ExecutionPolicy Bypass -File $PSCommandPath
            exit 0
        }
    }
} catch { }

function ConvertTo-GuardedJson {
    param([object[]]$Groups, [int]$Limit)
    $n = $Groups.Count
    for ($keep = $n; $keep -ge 1; $keep--) {
        $o = [ordered]@{}
        for ($i = 0; $i -lt $keep; $i++) {
            foreach ($k in $Groups[$i].Keys) { $o[$k] = $Groups[$i][$k] }
        }
        if ($keep -lt $n) { $o['tr'] = ($n - $keep) }
        $j = $o | ConvertTo-Json -Compress -Depth 2
        if ($j.Length -le $Limit) { return $j }
    }
    return ('{"tr":' + $n + '}')
}

function Get-BrowserSuffix {
    param([string]$FolderName)
    if ($FolderName -match 'SxS|Canary') { return 'C' }
    if ($FolderName -match 'Beta')       { return 'B' }
    if ($FolderName -match 'Dev')        { return 'D' }
    return ''
}

function Get-RegValue {
    param([string]$Path, [string]$Name)
    $p = Get-ItemProperty -LiteralPath $Path -ErrorAction SilentlyContinue
    if ($null -eq $p) { return $null }
    $prop = $p.PSObject.Properties[$Name]
    if ($null -eq $prop) { return $null }
    return $prop.Value
}

function Test-BlockAll {
    # 1 if the registry policy key blocks every extension, else 0
    param([string]$PolicyKey)
    if (-not (Test-Path -LiteralPath $PolicyKey)) { return 0 }
    $bl = Join-Path $PolicyKey 'ExtensionInstallBlocklist'
    if (Test-Path -LiteralPath $bl) {
        $vals = Get-ItemProperty -LiteralPath $bl -ErrorAction SilentlyContinue
        foreach ($p in $vals.PSObject.Properties) {
            if ($p.Name -notmatch '^PS' -and ([string]$p.Value) -eq '*') { return 1 }
        }
    }
    $es = Get-RegValue $PolicyKey 'ExtensionSettings'
    if ($es -and (([string]$es) -match '"\*"\s*:\s*\{[^{}]*"installation_mode"\s*:\s*"blocked"')) { return 1 }
    return 0
}

function Test-RunningUnder {
    # True when a running process image sits under the install folder (trailing separator keeps Edge and Edge Beta apart)
    param([string]$Dir)
    if (-not $Dir) { return $false }
    $sep = [string][IO.Path]::DirectorySeparatorChar
    $d = ($Dir.TrimEnd($sep) + $sep).ToLowerInvariant()
    foreach ($pp in $script:procPaths) { if ($pp.StartsWith($d)) { return $true } }
    return $false
}

function Test-StagedUpdate {
    # Chromium stages an update as new_msedge.exe / new_chrome.exe plus a newer version folder in the Application
    # folder, and swaps them in the next time the browser starts.
    param([string]$Dir, [string]$Version, [string]$NewExe)
    if (-not $Dir) { return $false }
    if (Test-Path -LiteralPath (Join-Path $Dir $NewExe)) { return $true }
    try {
        $cur = [version]$Version
        foreach ($d in (Get-ChildItem -LiteralPath $Dir -Directory -ErrorAction SilentlyContinue)) {
            if ($d.Name -match '^\d+\.\d+\.\d+\.\d+$' -and ([version]$d.Name) -gt $cur) { return $true }
        }
    } catch { }
    return $false
}

try {
    # ------------------------------------------------------------ running processes
    $procPaths = @()
    foreach ($p in @(Get-Process -Name msedge, chrome, firefox -ErrorAction SilentlyContinue)) {
        try { if ($p.Path) { $procPaths += $p.Path.ToLowerInvariant() } } catch { }
    }
    $procPaths = @($procPaths | Sort-Object -Unique)

    # ------------------------------------------------------------ profiles
    $profiles = New-Object System.Collections.ArrayList
    $seen = @{}
    foreach ($k in (Get-ChildItem -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList' -ErrorAction SilentlyContinue)) {
        if ($k.PSChildName -match '^S-1-(5-21|12-1)-') {
            $pp = Get-RegValue $k.PSPath 'ProfileImagePath'
            if ($pp) {
                $pp = [Environment]::ExpandEnvironmentVariables($pp)
                if ((Test-Path -LiteralPath $pp) -and -not $seen.ContainsKey($pp.ToLower())) {
                    $seen[$pp.ToLower()] = $true
                    [void]$profiles.Add(@{ Sid = $k.PSChildName; Path = $pp })
                }
            }
        }
    }

    # ------------------------------------------------------------ base
    $cv = Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -ErrorAction SilentlyContinue
    $base = [ordered]@{}
    $base['n'] = $env:COMPUTERNAME
    if ($cv) { $base['b'] = ('{0}.{1}' -f $cv.CurrentBuild, $cv.UBR) }
    foreach ($pr in $profiles) {
        $pid2 = Get-RegValue ('Registry::HKEY_USERS\' + $pr.Sid + '\SOFTWARE\Microsoft\Windows\Shell\Associations\UrlAssociations\https\UserChoice') 'ProgId'
        if ($pid2) {
            if     ($pid2 -match '^MSEdge') { $base['db'] = 'E' }
            elseif ($pid2 -match '^Chrome') { $base['db'] = 'C' }
            elseif ($pid2 -match '^Firefox') { $base['db'] = 'F' }
            else { $base['db'] = 'O' }
            break
        }
    }
    $base['t'] = (Get-Date).ToUniversalTime().ToString('yyMMddHHmm')

    # ------------------------------------------------------------ installs
    $pf   = $env:ProgramW6432; if (-not $pf) { $pf = $env:ProgramFiles }
    $pf86 = [Environment]::GetEnvironmentVariable('ProgramFiles(x86)')
    $roots = New-Object System.Collections.ArrayList
    if ($pf)   { [void]$roots.Add(@{ Path = $pf;   Label = 'PF';  Scope = 'M' }) }
    if ($pf86 -and $pf86 -ne $pf) { [void]$roots.Add(@{ Path = $pf86; Label = 'P86'; Scope = 'M' }) }
    foreach ($pr in $profiles) { [void]$roots.Add(@{ Path = (Join-Path $pr.Path 'AppData\Local'); Label = 'LA'; Scope = 'U' }) }

    $installs = @{}   # code -> @{ Ver; Scope; Label }
    function Add-Install {
        param([string]$Code, [string]$Exe, [string]$Scope, [string]$Label)
        $vi = $null
        try { $vi = (Get-Item -LiteralPath $Exe -ErrorAction Stop).VersionInfo } catch { }
        $ver = $null
        if ($vi) { $ver = $vi.ProductVersion; if (-not $ver) { $ver = $vi.FileVersion } }
        if (-not $ver) { $ver = '?' }
        $cur = $script:installs[$Code]
        $better = $false
        if ($null -eq $cur) { $better = $true }
        elseif ($cur.Scope -eq 'U' -and $Scope -eq 'M') { $better = $true }
        elseif ($cur.Scope -eq $Scope) {
            try { if ([version]$ver -gt [version]$cur.Ver) { $better = $true } } catch { }
        }
        if ($better) { $script:installs[$Code] = @{ Ver = $ver; Scope = $Scope; Label = $Label; Dir = [System.IO.Path]::GetDirectoryName($Exe) } }
    }

    $ffBlockViaJson = 0
    foreach ($r in $roots) {
        foreach ($e in (Get-ChildItem -Path (Join-Path $r.Path 'Microsoft\Edge*\Application\msedge.exe') -ErrorAction SilentlyContinue)) {
            $folder = Split-Path (Split-Path (Split-Path $e.FullName -Parent) -Parent) -Leaf
            Add-Install ('E' + (Get-BrowserSuffix $folder)) $e.FullName $r.Scope $r.Label
        }
        foreach ($e in (Get-ChildItem -Path (Join-Path $r.Path 'Google\Chrome*\Application\chrome.exe') -ErrorAction SilentlyContinue)) {
            $folder = Split-Path (Split-Path (Split-Path $e.FullName -Parent) -Parent) -Leaf
            Add-Install ('C' + (Get-BrowserSuffix $folder)) $e.FullName $r.Scope $r.Label
        }
        foreach ($pat in @('Mozilla Firefox*', 'Firefox*', 'Nightly*')) {
            foreach ($e in (Get-ChildItem -Path (Join-Path $r.Path ($pat + '\firefox.exe')) -ErrorAction SilentlyContinue)) {
                $dir = Split-Path $e.FullName -Parent
                $raw = $null
                $cp = Join-Path $dir 'defaults\pref\channel-prefs.js'
                if (Test-Path -LiteralPath $cp) {
                    $txt = [System.IO.File]::ReadAllText($cp)
                    if ($txt -match 'app\.update\.channel"\s*,\s*"([^"]+)"') { $raw = $Matches[1] }
                }
                $leaf = Split-Path $dir -Leaf
                $code = 'F'
                if     ($raw -eq 'esr')     { $code = 'FE' }
                elseif ($raw -eq 'beta')    { $code = 'FB' }
                elseif ($raw -eq 'aurora')  { $code = 'FD' }
                elseif ($raw -eq 'nightly') { $code = 'FN' }
                elseif ($raw -eq 'release') { $code = 'F' }
                elseif ($leaf -match 'Developer') { $code = 'FD' }
                elseif ($leaf -match 'Nightly')   { $code = 'FN' }
                Add-Install $code $e.FullName $r.Scope $r.Label
                # Firefox policies.json: ExtensionSettings "*" blocked?
                $pj = Join-Path $dir 'distribution\policies.json'
                if (Test-Path -LiteralPath $pj) {
                    try {
                        $j = [System.IO.File]::ReadAllText($pj) | ConvertFrom-Json
                        $star = $j.policies.ExtensionSettings.'*'
                        if ($star -and $star.installation_mode -eq 'blocked') { $ffBlockViaJson = 1 }
                    } catch { }
                }
            }
        }
    }

    $order = @('E', 'EB', 'ED', 'EC', 'C', 'CB', 'CD', 'CC', 'F', 'FE', 'FB', 'FD', 'FN')
    $gBrowsers = [ordered]@{}
    $gFlags = [ordered]@{}
    $tableRows = New-Object System.Collections.ArrayList
    $labels = @{
        'E' = 'Edge|Stable'; 'EB' = 'Edge|Beta'; 'ED' = 'Edge|Dev'; 'EC' = 'Edge|Canary'
        'C' = 'Chrome|Stable'; 'CB' = 'Chrome|Beta'; 'CD' = 'Chrome|Dev'; 'CC' = 'Chrome|Canary'
        'F' = 'Firefox|Release'; 'FE' = 'Firefox|ESR'; 'FB' = 'Firefox|Beta'; 'FD' = 'Firefox|Developer Edition'; 'FN' = 'Firefox|Nightly'
    }
    $locNames = @{ 'PF' = 'Program Files'; 'P86' = 'Program Files (x86)'; 'LA' = 'Local AppData' }
    foreach ($c in $order) {
        if ($installs.ContainsKey($c)) {
            $in = $installs[$c]
            $gBrowsers[$c] = $in.Ver
            $gBrowsers[$c + 's'] = $in.Scope
            $running = Test-RunningUnder $in.Dir
            $pending = $false
            if ($running) {
                # Running itself is not written; it only decides whether to check for a staged update.
                if ($c -like 'E*') { $pending = Test-StagedUpdate $in.Dir $in.Ver 'new_msedge.exe' }
                elseif ($c -like 'C*') { $pending = Test-StagedUpdate $in.Dir $in.Ver 'new_chrome.exe' }
                if ($pending) { $gFlags[$c + 'RR'] = 1 }
            }
            $lab = $labels[$c].Split('|')
            [void]$tableRows.Add([pscustomobject][ordered]@{
                Browser = $lab[0]; Channel = $lab[1]; Version = $in.Ver
                Scope = $(if ($in.Scope -eq 'M') { 'Machine' } else { 'User' })
                Running = $(if ($running) { 'Yes' } else { '' })
                'Restart pending' = $(if ($pending) { 'Yes' } else { '' })
                'Install path' = $in.Dir
            })
        }
    }

    # ------------------------------------------------------------ policies (HKLM)
    $edgeGuid = [ordered]@{
        'E'  = '{56EB18F8-B008-4CBD-B6D2-8C97FE7E9062}'
        'EB' = '{2CD8A007-E189-409D-A2C8-9AF4EF3C72AA}'
        'ED' = '{0D50BFEC-CD6A-4F9A-964C-C7416E3ACB10}'
        'EC' = '{65C35B14-6C1D-4122-AC46-7148CC9D6497}'
    }
    $chromeGuid = [ordered]@{
        'C'  = '{8A69D345-D564-463C-AFF1-A69D9E530F96}'
        'CB' = '{8237E44A-0054-442C-B6B6-EA0509993955}'
        'CD' = '{401C381F-E0DE-4B85-8BD8-3F3F14FBDA57}'
        'CC' = '{4EA16AC7-FD5A-47C3-875B-DBF4A2008C20}'
    }
    $edgeUpd   = 'HKLM:\SOFTWARE\Policies\Microsoft\EdgeUpdate'
    $googleUpd = 'HKLM:\SOFTWARE\Policies\Google\Update'
    $edgePol   = 'HKLM:\SOFTWARE\Policies\Microsoft\Edge'
    $chromePol = 'HKLM:\SOFTWARE\Policies\Google\Chrome'
    $ffPol     = 'HKLM:\SOFTWARE\Policies\Mozilla\Firefox'

    $gPol = [ordered]@{}
    foreach ($c in $edgeGuid.Keys) {
        $v = Get-RegValue $edgeUpd ('TargetChannel' + $edgeGuid[$c]); if ($null -ne $v) { $gPol[$c + 'TC'] = $v }
    }
    foreach ($c in $chromeGuid.Keys) {
        $v = Get-RegValue $googleUpd ('TargetChannel' + $chromeGuid[$c]); if ($null -ne $v) { $gPol[$c + 'TC'] = $v }
    }
    foreach ($c in $edgeGuid.Keys) {
        $v = Get-RegValue $edgeUpd ('Update' + $edgeGuid[$c]); if ($null -ne $v) { $gPol[$c + 'U'] = $v }
    }
    foreach ($c in $chromeGuid.Keys) {
        $v = Get-RegValue $googleUpd ('Update' + $chromeGuid[$c]); if ($null -ne $v) { $gPol[$c + 'U'] = $v }
    }
    $v = Get-RegValue $edgeUpd 'UpdateDefault';   if ($null -ne $v) { $gPol['EUdef'] = $v }
    $v = Get-RegValue $googleUpd 'UpdateDefault'; if ($null -ne $v) { $gPol['CUdef'] = $v }
    $v = Get-RegValue $edgePol 'RelaunchNotification';   if ($null -ne $v) { $gPol['ERN'] = $v }
    $v = Get-RegValue $chromePol 'RelaunchNotification'; if ($null -ne $v) { $gPol['CRN'] = $v }
    $gPol['EBlk'] = Test-BlockAll $edgePol
    $gPol['CBlk'] = Test-BlockAll $chromePol
    $ffBlk = Test-BlockAll $ffPol
    if ($ffBlockViaJson -eq 1) { $ffBlk = 1 }
    $gPol['FBlk'] = $ffBlk

    # ------------------------------------------------------------ extension counts
    $ex = @{ E = 0; C = 0; F = 0 }
    foreach ($pr in $profiles) {
        $local = Join-Path $pr.Path 'AppData\Local'
        $roam  = Join-Path $pr.Path 'AppData\Roaming'
        foreach ($pair in @(@{ K = 'E'; P = 'Microsoft\Edge*\User Data' }, @{ K = 'C'; P = 'Google\Chrome*\User Data' })) {
            foreach ($ud in (Get-ChildItem -Path (Join-Path $local $pair.P) -Directory -ErrorAction SilentlyContinue)) {
                foreach ($pd in (Get-ChildItem -LiteralPath $ud.FullName -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -eq 'Default' -or $_.Name -like 'Profile *' })) {
                    $cnt = @(Get-ChildItem -LiteralPath (Join-Path $pd.FullName 'Extensions') -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -ne 'Temp' }).Count
                    $ex[$pair.K] = $ex[$pair.K] + $cnt
                }
            }
        }
        foreach ($fp in (Get-ChildItem -LiteralPath (Join-Path $roam 'Mozilla\Firefox\Profiles') -Directory -ErrorAction SilentlyContinue)) {
            $ej = Join-Path $fp.FullName 'extensions.json'
            if (Test-Path -LiteralPath $ej) {
                try {
                    $d = [System.IO.File]::ReadAllText($ej) | ConvertFrom-Json
                    foreach ($a in $d.addons) {
                        if ($a.type -eq 'extension' -and $a.location -notmatch '^app-(builtin|system-defaults|system-addons)') { $ex['F'] = $ex['F'] + 1 }
                    }
                } catch { }
            }
        }
    }
    $gExt = [ordered]@{ EX = $ex['E']; CX = $ex['C']; FX = $ex['F'] }

    if ($ShowTable) {
        $dbName = @{ 'E' = 'Edge'; 'C' = 'Chrome'; 'F' = 'Firefox'; 'O' = 'Other' }[[string]$base['db']]
        Write-Host ''
        Write-Host ('Computer {0}   OS build {1}   Default browser {2}   UTC {3}' -f $base['n'], $base['b'], $dbName, $base['t'])
        if ($tableRows.Count -gt 0) {
            Write-Host (($tableRows | Format-Table -AutoSize | Out-String -Width 250).TrimEnd())
        } else { Write-Host 'No browsers found.' }
        Write-Host ('Extensions (user-installed): Edge {0}, Chrome {1}, Firefox {2}' -f $gExt['EX'], $gExt['CX'], $gExt['FX'])
        Write-Host ('Block-all extensions policy: Edge {0}, Chrome {1}, Firefox {2}' -f $gPol['EBlk'], $gPol['CBlk'], $gPol['FBlk'])
        Write-Host ''
        Write-Host 'JSON line (this is what Intune collects):'
    }

    $groups = @($base, $gBrowsers, $gFlags, $gPol, $gExt)
    Write-Output (ConvertTo-GuardedJson -Groups $groups -Limit $LimitChars)
}
catch {
    $m = [string]$_.Exception.Message
    if ($m.Length -gt 120) { $m = $m.Substring(0, 120) }
    Write-Output (([ordered]@{ n = $env:COMPUTERNAME; err = $m } | ConvertTo-Json -Compress))
}
exit 0
