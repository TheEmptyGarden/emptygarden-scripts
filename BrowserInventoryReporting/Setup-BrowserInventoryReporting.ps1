<#
.SYNOPSIS
    One-time setup for the browser inventory reporting kit. Builds everything in Azure with one command:
    resource group, storage account and container, Automation account with a managed identity, the
    runbook and its daily schedule, the storage roles, and the Microsoft Graph permissions.

.DESCRIPTION
    Run it from PowerShell 7 on your admin workstation, in the same folder as
    Invoke-BrowserInventoryExport.ps1. It's safe to run again: anything that already exists is
    reused, and the runbook code and schedule are refreshed.

    What it creates (default names):
      Resource group        rg-browser-inventory
      Storage account       stbrowserinv + 6 random digits (reused on later runs)
      Blob container        browser-inventory
      Automation account    aa-browser-inventory, with a system-assigned managed identity
      Runtime environment   PowerShell 7.4
      Runbook               Invoke-BrowserInventoryExport
      Schedule              Daily-BrowserInventory, every day at 6:00 AM in your time zone

    Permissions it grants:
      Managed identity  Storage Blob Data Contributor on the container
                        Microsoft Graph: DeviceManagementScripts.Read.All,
                        DeviceManagementManagedDevices.Read.All, ThreatHunting.Read.All
      You (Power BI)    Storage Blob Data Reader on the container

    With -EnableLogAnalytics it also creates:
      Log Analytics workspace  law-browser-inventory
      Custom table             BrowserInventory_CL
      Data collection rule     dcr-browser-inventory (kind Direct, so no data collection endpoint is needed)
      Managed identity         Monitoring Metrics Publisher on the data collection rule

    Who can run it:
      Azure: Owner on the subscription (or Contributor plus User Access Administrator).
      Microsoft Entra: Privileged Role Administrator or Global Administrator, because it grants
      Microsoft Graph application permissions to the managed identity.

    Modules (one time):
      Install-Module Az -Scope CurrentUser
      Install-Module Microsoft.Graph.Authentication, Microsoft.Graph.Applications -Scope CurrentUser

.EXAMPLE
    ./Setup-BrowserInventoryReporting.ps1 -Subscription 'EmptyGardenMSDN' -RunNow

.EXAMPLE
    ./Setup-BrowserInventoryReporting.ps1 -Subscription 'EmptyGardenMSDN' -EnableLogAnalytics -IncludeDiscoveredApps -RunNow

.NOTES
    Version 1.0 (December 2026). Provided as is. Test in a lab first. License: MIT.
    https://github.com/TheEmptyGarden/emptygarden-scripts/tree/main/BrowserInventoryReporting
#>
#Requires -Version 7.2
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingWriteHost', '', Justification = 'Interactive setup output with color')]
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Subscription,
    [string]$Location = 'centralus',
    [string]$ResourceGroup = 'rg-browser-inventory',
    [string]$AutomationAccount = 'aa-browser-inventory',
    [string]$StorageAccount,
    [string]$Container = 'browser-inventory',
    [string]$ScriptPackageName = 'D-BrowserInventory',
    [string]$ScriptPackageId,
    [string]$RunbookPath = (Join-Path $PSScriptRoot 'Invoke-BrowserInventoryExport.ps1'),
    [string]$RunbookName = 'Invoke-BrowserInventoryExport',
    [ValidateSet('7.4', '7.6')][string]$PowerShellVersion = '7.4',
    [ValidatePattern('^\d{2}:\d{2}$')][string]$DailyAt = '06:00',
    [string]$TimeZone = (Get-TimeZone).Id,
    [string]$PowerBIUser,
    [switch]$IncludeDiscoveredApps,
    [switch]$SkipDefender,
    [switch]$EnableLogAnalytics,
    [string]$WorkspaceName = 'law-browser-inventory',
    [switch]$RunNow
)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$Summary = New-Object System.Collections.Generic.List[object]

function Write-Done {
    param([string]$Item, [string]$Name, [string]$State)
    $Summary.Add([pscustomobject]@{ Item = $Item; Name = $Name; Result = $State })
    $color = 'Green'
    if ($State -eq 'Already there') { $color = 'DarkGray' }
    Write-Host ('  {0,-34} {1,-40} {2}' -f $Item, $Name, $State) -ForegroundColor $color
}
function Write-Section { param([string]$Text) Write-Host ''; Write-Host $Text -ForegroundColor Cyan }

function Invoke-Arm {
    # ARM REST call through your Az sign-in. Returns the parsed JSON (or nothing).
    param([string]$Method, [string]$Path, $Body, [string]$ContentType = 'application/json')
    $t = Get-AzAccessToken -ResourceUrl 'https://management.azure.com/'
    $token = $t.Token
    if ($token -is [System.Security.SecureString]) { $token = [System.Net.NetworkCredential]::new('', $token).Password }
    $params = @{ Uri = ('https://management.azure.com' + $Path); Method = $Method; Headers = @{ Authorization = "Bearer $token" } }
    if ($null -ne $Body) {
        if ($Body -isnot [string]) { $Body = $Body | ConvertTo-Json -Depth 20 }
        $params.Body = [System.Text.Encoding]::UTF8.GetBytes($Body)
        $params.ContentType = $ContentType
    }
    return Invoke-RestMethod @params
}

function Grant-Role {
    param([string]$ObjectId, [string]$SignInName, [string]$Role, [string]$Scope, [string]$Label)
    $existing = $null
    if ($ObjectId) { $existing = Get-AzRoleAssignment -ObjectId $ObjectId -RoleDefinitionName $Role -Scope $Scope -ErrorAction SilentlyContinue }
    else { $existing = Get-AzRoleAssignment -SignInName $SignInName -RoleDefinitionName $Role -Scope $Scope -ErrorAction SilentlyContinue }
    if ($existing | Where-Object Scope -eq $Scope) { Write-Done $Role $Label 'Already there'; return }
    if ($ObjectId) { New-AzRoleAssignment -ObjectId $ObjectId -RoleDefinitionName $Role -Scope $Scope -ObjectType ServicePrincipal | Out-Null }
    else { New-AzRoleAssignment -SignInName $SignInName -RoleDefinitionName $Role -Scope $Scope | Out-Null }
    Write-Done $Role $Label 'Granted'
}

# ------------------------------------------------------------------ 0. Check the basics

Write-Section 'Checking prerequisites'
$needed = @('Az.Accounts', 'Az.Resources', 'Az.Storage', 'Az.Automation', 'Microsoft.Graph.Authentication', 'Microsoft.Graph.Applications')
if ($EnableLogAnalytics) { $needed += 'Az.OperationalInsights' }
$missing = @($needed | Where-Object { -not (Get-Module -ListAvailable -Name $_) })
if ($missing.Count -gt 0) {
    Write-Host ('Missing modules: ' + ($missing -join ', ')) -ForegroundColor Yellow
    Write-Host 'Run these once, then run this script again:'
    Write-Host '  Install-Module Az -Scope CurrentUser'
    Write-Host '  Install-Module Microsoft.Graph.Authentication, Microsoft.Graph.Applications -Scope CurrentUser'
    throw 'Install the missing modules first.'
}
if (-not (Test-Path -LiteralPath $RunbookPath)) { throw "Can't find the runbook at $RunbookPath. Put Invoke-BrowserInventoryExport.ps1 in the same folder as this script." }
Write-Host '  Modules and runbook file found.'

# ------------------------------------------------------------------ 1. Sign in and pick the subscription

Write-Section 'Signing in to Azure'
if (-not (Get-AzContext)) { Connect-AzAccount | Out-Null }
$ctx = Set-AzContext -Subscription $Subscription
$subId = $ctx.Subscription.Id
$tenantId = $ctx.Tenant.Id
Write-Host ('  Subscription: {0} ({1})' -f $ctx.Subscription.Name, $subId)

$providers = @('Microsoft.Automation', 'Microsoft.Storage')
if ($EnableLogAnalytics) { $providers += @('Microsoft.OperationalInsights', 'Microsoft.Insights') }
foreach ($ns in $providers) {
    $p = Get-AzResourceProvider -ProviderNamespace $ns
    if (@($p | Where-Object RegistrationState -ne 'Registered').Count -gt 0) {
        Register-AzResourceProvider -ProviderNamespace $ns | Out-Null
        Write-Done 'Resource provider' $ns 'Registered'
    }
}

# ------------------------------------------------------------------ 2. Resource group

Write-Section 'Azure resources'
$rg = Get-AzResourceGroup -Name $ResourceGroup -ErrorAction SilentlyContinue
if ($rg) { Write-Done 'Resource group' $ResourceGroup 'Already there' }
else { New-AzResourceGroup -Name $ResourceGroup -Location $Location | Out-Null; Write-Done 'Resource group' $ResourceGroup 'Created' }

# ------------------------------------------------------------------ 3. Storage account and container

$sa = $null
if ($StorageAccount) { $sa = Get-AzStorageAccount -ResourceGroupName $ResourceGroup -Name $StorageAccount -ErrorAction SilentlyContinue }
else { $sa = Get-AzStorageAccount -ResourceGroupName $ResourceGroup | Where-Object StorageAccountName -like 'stbrowserinv*' | Select-Object -First 1 }
if ($sa) { Write-Done 'Storage account' $sa.StorageAccountName 'Already there' }
else {
    if (-not $StorageAccount) {
        do { $StorageAccount = 'stbrowserinv' + (Get-Random -Minimum 100000 -Maximum 999999) }
        until ((Get-AzStorageAccountNameAvailability -Name $StorageAccount).NameAvailable)
    }
    $saParams = @{
        ResourceGroupName = $ResourceGroup; Name = $StorageAccount; Location = $Location; SkuName = 'Standard_LRS'; Kind = 'StorageV2'
        AllowBlobPublicAccess = $false; MinimumTlsVersion = 'TLS1_2'; EnableHttpsTrafficOnly = $true
    }
    $sa = New-AzStorageAccount @saParams
    Write-Done 'Storage account' $sa.StorageAccountName 'Created'
}
$StorageAccount = $sa.StorageAccountName
$ct = Get-AzRmStorageContainer -ResourceGroupName $ResourceGroup -StorageAccountName $StorageAccount -Name $Container -ErrorAction SilentlyContinue
if ($ct) { Write-Done 'Blob container' $Container 'Already there' }
else { New-AzRmStorageContainer -ResourceGroupName $ResourceGroup -StorageAccountName $StorageAccount -Name $Container | Out-Null; Write-Done 'Blob container' $Container 'Created' }
$containerScope = '{0}/blobServices/default/containers/{1}' -f $sa.Id, $Container

# ------------------------------------------------------------------ 4. Automation account with a managed identity

$aa = Get-AzAutomationAccount -ResourceGroupName $ResourceGroup -Name $AutomationAccount -ErrorAction SilentlyContinue
if ($aa) { Write-Done 'Automation account' $AutomationAccount 'Already there' }
else {
    $aa = New-AzAutomationAccount -ResourceGroupName $ResourceGroup -Name $AutomationAccount -Location $Location -Plan Basic -AssignSystemIdentity
    Write-Done 'Automation account' $AutomationAccount 'Created'
}
if (-not $aa.Identity -or -not $aa.Identity.PrincipalId) {
    $aa = Set-AzAutomationAccount -ResourceGroupName $ResourceGroup -Name $AutomationAccount -AssignSystemIdentity
    Write-Done 'Managed identity' $AutomationAccount 'Turned on'
}
$miId = $aa.Identity.PrincipalId
Write-Host ('  Managed identity object ID: {0}' -f $miId)
$aaPath = "/subscriptions/$subId/resourceGroups/$ResourceGroup/providers/Microsoft.Automation/automationAccounts/$AutomationAccount"

# ------------------------------------------------------------------ 5. Runtime environment and runbook

$envName = ('PowerShell-' + $PowerShellVersion + '-BrowserInventory').Replace('.', '-')
$envBody = @{ name = $envName; properties = @{ runtime = @{ language = 'PowerShell'; version = $PowerShellVersion }; defaultPackages = @{ Az = '12.3.0' } } }
Invoke-Arm -Method PUT -Path ('{0}/runtimeEnvironments/{1}?api-version=2024-10-23' -f $aaPath, $envName) -Body $envBody | Out-Null
Write-Done 'Runtime environment' "PowerShell $PowerShellVersion" 'Ready'

$rbBody = @{
    location   = $Location
    properties = @{ runbookType = 'PowerShell'; runtimeEnvironment = $envName; logProgress = $false; logVerbose = $false
        description = 'Browser inventory export: Intune Remediations, Defender, and latest versions to Blob Storage.' }
}
Invoke-Arm -Method PUT -Path ('{0}/runbooks/{1}?api-version=2024-10-23' -f $aaPath, $RunbookName) -Body $rbBody | Out-Null
$code = Get-Content -LiteralPath $RunbookPath -Raw
Invoke-Arm -Method PUT -Path ('{0}/runbooks/{1}/draft/content?api-version=2023-11-01' -f $aaPath, $RunbookName) -Body $code -ContentType 'text/powershell' | Out-Null
Invoke-Arm -Method POST -Path ('{0}/runbooks/{1}/publish?api-version=2023-11-01' -f $aaPath, $RunbookName) | Out-Null
Write-Done 'Runbook (published)' $RunbookName 'Ready'

# ------------------------------------------------------------------ 6. Storage roles

Write-Section 'Permissions'
Grant-Role -ObjectId $miId -Role 'Storage Blob Data Contributor' -Scope $containerScope -Label "$AutomationAccount (container)"
if (-not $PowerBIUser) { $PowerBIUser = $ctx.Account.Id }
try { Grant-Role -SignInName $PowerBIUser -Role 'Storage Blob Data Reader' -Scope $containerScope -Label "$PowerBIUser (Power BI)" }
catch { Write-Warning ("Couldn't grant Storage Blob Data Reader to $PowerBIUser. Grant it on the container yourself: " + $_.Exception.Message) }

# ------------------------------------------------------------------ 7. Microsoft Graph permissions for the managed identity

Connect-MgGraph -TenantId $tenantId -Scopes 'Application.Read.All', 'AppRoleAssignment.ReadWrite.All', 'DeviceManagementScripts.Read.All' -NoWelcome
$graphSp = Get-MgServicePrincipal -Filter "appId eq '00000003-0000-0000-c000-000000000000'"
$have = @(Get-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $miId -All | Select-Object -ExpandProperty AppRoleId)
foreach ($perm in @('DeviceManagementScripts.Read.All', 'DeviceManagementManagedDevices.Read.All', 'ThreatHunting.Read.All')) {
    $role = $graphSp.AppRoles | Where-Object { $_.Value -eq $perm -and $_.AllowedMemberTypes -contains 'Application' }
    if (-not $role) { Write-Warning "Microsoft Graph has no application permission named $perm."; continue }
    if ($have -contains $role.Id) { Write-Done 'Graph permission' $perm 'Already there'; continue }
    New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $miId -PrincipalId $miId -ResourceId $graphSp.Id -AppRoleId $role.Id | Out-Null
    Write-Done 'Graph permission' $perm 'Granted'
}

# The script package ID, so the runbook doesn't have to look it up by name every day
if (-not $ScriptPackageId) {
    try {
        $all = Invoke-MgGraphRequest -Method GET -Uri 'https://graph.microsoft.com/beta/deviceManagement/deviceHealthScripts?$select=id,displayName'
        $hit = @($all.value | Where-Object { $_.displayName -eq $ScriptPackageName })
        if ($hit.Count -eq 1) { $ScriptPackageId = $hit[0].id; Write-Done 'Remediations script package' $ScriptPackageName 'Found' }
        else { Write-Warning "Found $($hit.Count) script packages named '$ScriptPackageName'. The runbook will look it up by name; pass -ScriptPackageId if that's wrong." }
    } catch { Write-Warning ("Couldn't read Remediations script packages (the runbook will look it up by name): " + $_.Exception.Message) }
}

# ------------------------------------------------------------------ 8. Optional: Log Analytics

$dcrEndpoint = $null; $dcrImmutableId = $null
if ($EnableLogAnalytics) {
    Write-Section 'Log Analytics'
    $ws = Get-AzOperationalInsightsWorkspace -ResourceGroupName $ResourceGroup -Name $WorkspaceName -ErrorAction SilentlyContinue
    if ($ws) { Write-Done 'Log Analytics workspace' $WorkspaceName 'Already there' }
    else {
        $ws = New-AzOperationalInsightsWorkspace -ResourceGroupName $ResourceGroup -Name $WorkspaceName -Location $Location -Sku PerGB2018 -RetentionInDays 30
        Write-Done 'Log Analytics workspace' $WorkspaceName 'Created'
    }
    $cols = @(
        @{ name = 'TimeGenerated'; type = 'datetime' }, @{ name = 'Source'; type = 'string' }, @{ name = 'Device'; type = 'string' },
        @{ name = 'EntraDeviceId'; type = 'string' }, @{ name = 'OSPlatform'; type = 'string' }, @{ name = 'Browser'; type = 'string' },
        @{ name = 'Channel'; type = 'string' }, @{ name = 'Version'; type = 'string' }, @{ name = 'MajorVersion'; type = 'int' },
        @{ name = 'Scope'; type = 'string' }, @{ name = 'RestartPending'; type = 'boolean' },
        @{ name = 'TargetChannel'; type = 'string' }, @{ name = 'UpdatePolicy'; type = 'string' }, @{ name = 'EndOfSupportStatus'; type = 'string' },
        @{ name = 'LatestVersion'; type = 'string' }, @{ name = 'LatestMajor'; type = 'int' }, @{ name = 'MajorsBehind'; type = 'int' },
        @{ name = 'BehindLatestBuild'; type = 'boolean' }
    )
    $tableCols = @($cols | ForEach-Object {
            $ty = $_.type
            if ($ty -eq 'datetime') { $ty = 'dateTime' }
            @{ name = $_.name; type = $ty; description = $_.name }
        })
    $tableBody = @{ properties = @{ schema = @{ name = 'BrowserInventory_CL'; columns = $tableCols }; retentionInDays = 30 } }
    Invoke-Arm -Method PUT -Path ($ws.ResourceId + '/tables/BrowserInventory_CL?api-version=2022-10-01') -Body $tableBody | Out-Null
    Write-Done 'Custom table' 'BrowserInventory_CL' 'Ready'
    # The table is created in the background; give it a moment before the rule points at it.
    Start-Sleep -Seconds 20

    $dcrId = "/subscriptions/$subId/resourceGroups/$ResourceGroup/providers/Microsoft.Insights/dataCollectionRules/dcr-browser-inventory"
    $dcrBody = @{
        location   = $Location
        kind       = 'Direct'
        properties = @{
            streamDeclarations = @{ 'Custom-BrowserInventory_CL' = @{ columns = $cols } }
            destinations       = @{ logAnalytics = @(@{ workspaceResourceId = $ws.ResourceId; name = 'browserInventoryWorkspace' }) }
            dataFlows          = @(@{ streams = @('Custom-BrowserInventory_CL'); destinations = @('browserInventoryWorkspace'); transformKql = 'source'; outputStream = 'Custom-BrowserInventory_CL' })
        }
    }
    $dcr = Invoke-Arm -Method PUT -Path ($dcrId + '?api-version=2024-03-11') -Body $dcrBody
    $dcrEndpoint = $dcr.properties.endpoints.logsIngestion
    $dcrImmutableId = $dcr.properties.immutableId
    if (-not $dcrEndpoint) { throw 'The data collection rule has no logs ingestion endpoint. Check that the API version supports kind Direct in your region.' }
    Write-Done 'Data collection rule' 'dcr-browser-inventory' 'Ready'
    Grant-Role -ObjectId $miId -Role 'Monitoring Metrics Publisher' -Scope $dcrId -Label "$AutomationAccount (rule)"
}

# ------------------------------------------------------------------ 9. Daily schedule

Write-Section 'Schedule'
$runParams = @{
    StorageAccount = $StorageAccount; Container = $Container; ScriptPackageName = $ScriptPackageName
    IncludeDefender = (-not $SkipDefender.IsPresent); IncludeDiscoveredApps = $IncludeDiscoveredApps.IsPresent
}
if ($ScriptPackageId) { $runParams.ScriptPackageId = $ScriptPackageId }
if ($dcrEndpoint) { $runParams.LogsIngestionEndpoint = $dcrEndpoint; $runParams.DcrImmutableId = $dcrImmutableId }

$scheduleName = 'Daily-BrowserInventory'
$aaArgs = @{ ResourceGroupName = $ResourceGroup; AutomationAccountName = $AutomationAccount }
$sched = Get-AzAutomationSchedule @aaArgs -Name $scheduleName -ErrorAction SilentlyContinue
if (-not $sched) {
    $tz = [System.TimeZoneInfo]::FindSystemTimeZoneById($TimeZone)
    $nowLocal = [System.TimeZoneInfo]::ConvertTime([DateTimeOffset]::UtcNow, $tz)
    $h = [int]$DailyAt.Substring(0, 2); $m = [int]$DailyAt.Substring(3, 2)
    $first = [DateTimeOffset]::new($nowLocal.Year, $nowLocal.Month, $nowLocal.Day, $h, $m, 0, $nowLocal.Offset)
    if ($first -lt $nowLocal.AddMinutes(10)) { $first = $first.AddDays(1) }
    New-AzAutomationSchedule @aaArgs -Name $scheduleName -StartTime $first -DayInterval 1 -TimeZone $TimeZone -Description 'Daily browser inventory export' | Out-Null
    Write-Done 'Schedule' "$scheduleName (daily $DailyAt)" 'Created'
} else { Write-Done 'Schedule' $scheduleName 'Already there' }
Get-AzAutomationScheduledRunbook @aaArgs -RunbookName $RunbookName -ErrorAction SilentlyContinue |
    Where-Object ScheduleName -eq $scheduleName |
    ForEach-Object { Unregister-AzAutomationScheduledRunbook @aaArgs -JobScheduleId $_.JobScheduleId -Force }
Register-AzAutomationScheduledRunbook @aaArgs -RunbookName $RunbookName -ScheduleName $scheduleName -Parameters $runParams | Out-Null
Write-Done 'Runbook linked to schedule' $RunbookName 'Ready'

# ------------------------------------------------------------------ 10. Optional first run

if ($RunNow) {
    Write-Section 'First run'
    Write-Host '  New permissions can take a few minutes to apply. Waiting 2 minutes before the first run...'
    Start-Sleep -Seconds 120
    $job = Start-AzAutomationRunbook @aaArgs -Name $RunbookName -Parameters $runParams
    do {
        Start-Sleep -Seconds 15
        $job = Get-AzAutomationJob @aaArgs -Id $job.JobId
        Write-Host ('  Job status: {0}' -f $job.Status)
    } while ($job.Status -in @('New', 'Activating', 'Running', 'Queued', 'Starting', 'Resuming'))
    Get-AzAutomationJobOutput @aaArgs -Id $job.JobId -Stream Any | ForEach-Object { Write-Host ('  ' + $_.Summary) }
    if ($job.Status -ne 'Completed') { Write-Warning 'The first run did not complete. If the output mentions 401 or 403, wait 10 minutes and start the runbook again from the portal.' }
}

# ------------------------------------------------------------------ Done

Write-Section 'All set'
Write-Host ''
Write-Host '  For Power BI, you need these two values:'
Write-Host ('    StorageAccount  {0}' -f $StorageAccount) -ForegroundColor Yellow
Write-Host ('    Container       {0}' -f $Container) -ForegroundColor Yellow
if ($dcrEndpoint) {
    Write-Host ''
    Write-Host ('  Log Analytics: workspace {0}, table BrowserInventory_CL. Import BrowserInventory-Workbook.json from the workspace Workbooks page.' -f $WorkspaceName)
}
Write-Host ''
Write-Host ('  The runbook runs every day at {0} ({1}). To run it now: Automation account > Runbooks > {2} > Start.' -f $DailyAt, $TimeZone, $RunbookName)
