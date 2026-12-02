<#
.SYNOPSIS
    Read-only Windows Update scan diagnostics, built for Teams Rooms on Windows.

.DESCRIPTION
    Collects in one pass the data needed to explain why Windows Update returns
    nothing on a device:

      - OS edition, version, build/UBR, last boot
      - Teams Rooms app (Microsoft.SkypeRoomSystem) version
      - Windows Update policy values from every place they can come from:
          Group Policy / local registry  HKLM\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate
          MDM / Intune                   HKLM\SOFTWARE\Microsoft\PolicyManager\current\device\Update
          Effective state / pause state  HKLM\SOFTWARE\Microsoft\WindowsUpdate\UpdatePolicy, UX\Settings
      - Registered update services and which one is the default AU service
      - Windows Update Agent searches run directly through the COM API
        (default source visible, default source hidden, Windows Update direct)
        with ResultCode and HRESULT, so silent scan failures become visible
      - Update history (WUA) with the program that installed each entry, a
        per-installer summary, failed entries, Store app installs summarized,
        and Get-HotFix
      - Defender definitions summarized: current signature version and age
        (Get-MpComputerStatus) plus counts and the last 3 from WUA history
      - WindowsUpdateClient operational events
      - WinHTTP proxy and BITS proxy for LocalSystem / NetworkService
      - TLS certificate issuer presented for Windows Update endpoints
        (a non-Microsoft issuer means something in the path is decrypting)
      - Clock offset against time.windows.com, free disk, pending reboot,
        service states
      - Decoded WindowsUpdate.log (Get-WindowsUpdateLog), unless skipped

    Makes no changes to the device.

.PARAMETER OutputPath
    Folder for the report and decoded log. Default: <SystemDrive>\Temp\BC-WUScanDiag

.PARAMETER SkipWindowsUpdateLog
    Skip Get-WindowsUpdateLog, which can take a minute or two.

.EXAMPLE
    powershell.exe -ExecutionPolicy Bypass -File .\Get-BCWUScanDiagnostics.ps1

.EXAMPLE
    .\Get-BCWUScanDiagnostics.ps1 -OutputPath D:\Diag -SkipWindowsUpdateLog

.NOTES
    Name     : Get-BCWUScanDiagnostics.ps1
    Version  : 1.4.0
    History  : 1.4.0 - failed-entry section, Store app installs summarized, Teams Rooms wording only on Teams Rooms
               1.3.0 - installer per history entry, per-installer summary, Defender definitions summarized
               1.2.0 - resolve the provider (Intune, ConfigMgr, WMI bridge) behind each MDM value
               1.1.0 - flag hotpatch-enrolled devices (AllowRebootlessUpdates)
               1.0.0 - initial release
    Author   : BriComp Computers, LLC
    Requires : Windows PowerShell 5.1, elevated session (Teams Rooms Admin mode)
#>
#Requires -Version 5.1
#Requires -RunAsAdministrator
[CmdletBinding()]
param(
    [string]$OutputPath = (Join-Path -Path $env:SystemDrive -ChildPath 'Temp\BC-WUScanDiag'),
    [switch]$SkipWindowsUpdateLog
)

$ErrorActionPreference = 'Continue'
$scriptVersion = '1.4.0'
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'

if (-not (Test-Path -Path $OutputPath)) {
    $null = New-Item -Path $OutputPath -ItemType Directory -Force
}
$reportFile = Join-Path -Path $OutputPath -ChildPath ('{0}_WUScanDiag_{1}.txt' -f $env:COMPUTERNAME, $stamp)

#region Helpers
function Write-Section {
    param([Parameter(Mandatory = $true)][string]$Title)
    $bar = '=' * 78
    $text = "`r`n{0}`r`n {1}`r`n{0}" -f $bar, $Title
    Write-Host $text -ForegroundColor Cyan
    Add-Content -Path $script:reportFile -Value $text -Encoding UTF8
}

function Write-Report {
    param([Parameter(Position = 0, ValueFromPipeline = $true)]$InputObject)
    begin   { $buffer = New-Object System.Collections.ArrayList }
    process { if ($null -ne $InputObject) { [void]$buffer.Add($InputObject) } }
    end {
        if ($buffer.Count -eq 0) { return }
        $text = ($buffer | Out-String -Width 300).TrimEnd()
        if ($text.Length -eq 0) { return }
        Write-Host $text
        Add-Content -Path $script:reportFile -Value $text -Encoding UTF8
    }
}

function Get-ErrorText {
    param($ErrorRecord)
    $ex = $ErrorRecord.Exception
    while ($null -ne $ex.InnerException) { $ex = $ex.InnerException }
    return ('0x{0:X8} {1}' -f $ex.HResult, ([string]$ex.Message).Trim())
}

function Get-ResultCodeText {
    param([int]$Code)
    switch ($Code) {
        0 { 'NotStarted' }
        1 { 'InProgress' }
        2 { 'Succeeded' }
        3 { 'SucceededWithErrors' }
        4 { 'Failed' }
        5 { 'Aborted' }
        default { 'Unknown' }
    }
}

function Format-RegValue {
    param($Value)
    if ($null -eq $Value) { return '' }
    if ($Value -is [byte[]]) { return (($Value | ForEach-Object { $_.ToString('X2') }) -join ' ') }
    if ($Value -is [string[]]) { return ($Value -join ' | ') }
    return [string]$Value
}
#endregion Helpers

$findings = New-Object System.Collections.ArrayList

Write-Section ('BriComp WU scan diagnostics v{0} - {1} - {2}' -f $scriptVersion, $env:COMPUTERNAME, (Get-Date -Format 'yyyy-MM-dd HH:mm:ss zzz'))
Write-Report ('Report file: {0}' -f $reportFile)

#region Operating system
Write-Section 'Operating system'
$cv = Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'
$os = Get-CimInstance -ClassName Win32_OperatingSystem
$osBuild = '{0}.{1}' -f $cv.CurrentBuild, $cv.UBR
[pscustomobject]@{
    Caption        = $os.Caption
    EditionID      = $cv.EditionID
    DisplayVersion = $cv.DisplayVersion
    Build          = $osBuild
    LastBoot       = $os.LastBootUpTime
} | Format-List | Write-Report

#endregion Operating system

#region Teams Rooms app
Write-Section 'Teams Rooms app'
$mtr = @(Get-AppxPackage -AllUsers -Name 'Microsoft.SkypeRoomSystem' -ErrorAction SilentlyContinue)
if ($mtr.Count -gt 0) {
    $mtr | Select-Object Name, Version, PackageFullName | Format-List | Write-Report
}
else {
    Write-Report 'Not a Teams Rooms device (Microsoft.SkypeRoomSystem is not installed).'
}

if ($cv.DisplayVersion -eq '23H2') {
    if ($mtr.Count -gt 0) {
        [void]$findings.Add('OS is 23H2. Microsoft no longer services 23H2 and Teams Rooms does not support it, so no further cumulative updates exist for it. The way forward is a feature update, which the Teams Rooms app version gates - update the app first.')
    }
    else {
        [void]$findings.Add('OS is 23H2. Microsoft no longer services 23H2, so no further cumulative updates exist for it. The way forward is a feature update to a serviced version.')
    }
}
#endregion Teams Rooms app

#region Policy and state registry
$policyLocations = [ordered]@{
    'Policy: Group Policy / local registry'       = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate'
    'Policy: Group Policy / local registry (AU)'  = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate\AU'
    'Policy: MDM (PolicyManager)'                 = 'HKLM:\SOFTWARE\Microsoft\PolicyManager\current\device\Update'
    'State: effective policy (PolicyState)'       = 'HKLM:\SOFTWARE\Microsoft\WindowsUpdate\UpdatePolicy\PolicyState'
    'State: pause status (UpdatePolicy\Settings)' = 'HKLM:\SOFTWARE\Microsoft\WindowsUpdate\UpdatePolicy\Settings'
    'State: Settings-app pause (UX\Settings)'     = 'HKLM:\SOFTWARE\Microsoft\WindowsUpdate\UX\Settings'
}

# Value names that change what Windows Update offers or where it scans.
$flagPattern = '^(NoAutoUpdate|AUOptions|UseWUServer|WUServer|WUStatusServer|UpdateServiceUrl|' +
               'DoNotConnectToWindowsUpdateInternetLocations|DisableWindowsUpdateAccess|SetDisableUXWUAccess|' +
               'AllowUpdateService|AllowAutoUpdate|NoAutoRebootWithLoggedOnUsers|ExcludeWUDriversInQualityUpdate|' +
               'DisableDualScan|UseUpdateClassPolicySource|TargetReleaseVersion|TargetReleaseVersionInfo|' +
               'ProductVersion|BranchReadinessLevel|AllowRebootlessUpdates)$' +
               '|^SetPolicyDrivenUpdateSourceFor|^DeferQuality|^PauseQuality|^PausedQuality|^QualityUpdatesDeferral|^PauseUpdates'

#region Policy source resolution
# PolicyManager records which provider set each MDM value in a <Name>_WinningProvider companion value.
# The provider GUID is an enrollment ID; HKLM\SOFTWARE\Microsoft\Enrollments\<GUID> holds its ProviderID.
$ccmPresent = [bool](Get-Service -Name 'CcmExec' -ErrorAction SilentlyContinue)
$providerCache = @{}

function Resolve-PolicyProvider {
    param([string]$Guid)
    if ([string]::IsNullOrWhiteSpace($Guid)) { return $null }
    $id = $Guid.Trim().ToUpperInvariant()
    if ($script:providerCache.ContainsKey($id)) { return $script:providerCache[$id] }

    $enrollPath = 'HKLM:\SOFTWARE\Microsoft\Enrollments\{0}' -f $id
    $hasEnrollment = Test-Path -Path $enrollPath
    $providerId = ''
    $upn = ''
    if ($hasEnrollment) {
        $e = Get-ItemProperty -Path $enrollPath -ErrorAction SilentlyContinue
        if ($e) {
            if ($e.PSObject.Properties.Name -contains 'ProviderID') { $providerId = [string]$e.ProviderID }
            if ($e.PSObject.Properties.Name -contains 'UPN') { $upn = [string]$e.UPN }
        }
    }

    $areasPath = 'HKLM:\SOFTWARE\Microsoft\PolicyManager\Providers\{0}\default\Device' -f $id
    $areas = @(Get-ChildItem -Path $areasPath -ErrorAction SilentlyContinue | Select-Object -ExpandProperty PSChildName)

    if ($providerId -eq 'MS DM Server') {
        $source = 'Intune (MDM enrollment)'
    }
    elseif ($providerId -eq 'WMI_Bridge_SCCM_Server') {
        if ($script:ccmPresent) { $source = 'ConfigMgr client (WMI bridge)' }
        else { $source = 'WMI bridge, ConfigMgr ID (no ConfigMgr client)' }
    }
    elseif ($providerId -eq 'WMI_Bridge_Server') {
        $source = 'WMI bridge (script or management agent)'
    }
    elseif (-not $hasEnrollment) {
        $source = 'Unknown (no enrollment key)'
    }
    elseif ($providerId -eq '') {
        $source = 'Unknown (enrollment has no ProviderID)'
    }
    else {
        $source = $providerId
    }

    $obj = [pscustomobject]@{
        Source     = $source
        Guid       = $id
        ProviderID = $providerId
        UPN        = $upn
        CspAreas   = ($areas -join ', ')
    }
    $script:providerCache[$id] = $obj
    return $obj
}
#endregion Policy source resolution

$flagged = New-Object System.Collections.ArrayList
$pmSourceByName = @{}

foreach ($label in $policyLocations.Keys) {
    $path = $policyLocations[$label]
    $isPolicyManager = ($path -like '*\PolicyManager\*')
    Write-Section $label
    Write-Report $path
    if (-not (Test-Path -Path $path)) {
        Write-Report '(key not present)'
        continue
    }
    $key = Get-Item -Path $path
    $names = @($key.GetValueNames())
    if ($names.Count -eq 0) {
        Write-Report '(no values)'
        continue
    }
    $hiddenCompanions = 0
    $rows = foreach ($n in ($names | Sort-Object)) {
        # PolicyManager companion values are resolved into the Source column instead of listed
        if ($isPolicyManager -and ($n -match '_(ProviderSet|WinningProvider)$')) {
            $hiddenCompanions++
            continue
        }
        $display = $n
        if ($n -eq '') { $display = '(Default)' }
        $val = Format-RegValue -Value $key.GetValue($n)
        $source = ''
        if ($isPolicyManager) {
            $wpName = '{0}_WinningProvider' -f $n
            if ($names -contains $wpName) {
                $prov = Resolve-PolicyProvider -Guid ([string]$key.GetValue($wpName))
                if ($prov) { $source = $prov.Source }
            }
            $pmSourceByName[$n] = $source
        }
        if (($n -match $flagPattern) -and ($n -notlike '*_*')) {
            [void]$flagged.Add([pscustomobject]@{ Location = $label; Name = $display; Value = $val; Source = $source })
        }
        if ($isPolicyManager) {
            [pscustomobject]@{ Name = $display; Type = $key.GetValueKind($n); Value = $val; Source = $source }
        }
        else {
            [pscustomobject]@{ Name = $display; Type = $key.GetValueKind($n); Value = $val }
        }
    }
    $rows | Format-Table -AutoSize -Wrap | Write-Report
    if ($hiddenCompanions -gt 0) {
        Write-Report ('({0} _ProviderSet / _WinningProvider companion values not listed; their providers are resolved in the Source column)' -f $hiddenCompanions)
    }
}

Write-Section 'Policy sources (who set the MDM Windows Update values)'
Write-Report ('ConfigMgr client (CcmExec service) installed: {0}' -f $ccmPresent)
if ($providerCache.Count -gt 0) {
    $providerCache.Values |
        Sort-Object -Property Source |
        Format-Table -Property Source, Guid, ProviderID, UPN, CspAreas -AutoSize -Wrap |
        Write-Report
}
else {
    Write-Report 'No _WinningProvider values found under PolicyManager\current\device\Update.'
}

$pmUpdate = Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\PolicyManager\current\device\Update' -ErrorAction SilentlyContinue
if ($pmUpdate -and ($pmUpdate.PSObject.Properties.Name -contains 'AllowRebootlessUpdates') -and ($pmUpdate.AllowRebootlessUpdates -eq 1)) {
    $hpSource = 'unknown'
    if ($pmSourceByName.ContainsKey('AllowRebootlessUpdates') -and $pmSourceByName['AllowRebootlessUpdates']) {
        $hpSource = $pmSourceByName['AllowRebootlessUpdates']
    }
    [void]$findings.Add(('Hotpatch is enabled (AllowRebootlessUpdates=1, source: {2}). In hotpatch months the device installs the hotpatch KB instead of the standard cumulative update, so build {0} will not match the standard Patch Tuesday build. Compare it against the hotpatch release notes for {1}, not the standard update history. If no Intune quality update policy is assigned to this device, the setting comes from the Windows Autopatch tenant-level hotpatch setting, which Microsoft turned on by default starting with the May 2026 security update.' -f $osBuild, $cv.DisplayVersion, $hpSource))
}

if ($mtr.Count -gt 0) {
    foreach ($fv in @('TargetReleaseVersion', 'ProductVersion')) {
        if ($pmSourceByName.ContainsKey($fv)) {
            $fvSource = $pmSourceByName[$fv]
            if (($fvSource -eq 'Intune (MDM enrollment)') -or ($fvSource -eq 'ConfigMgr client (WMI bridge)')) {
                [void]$findings.Add(('{0} is set by {1}. Teams Rooms guidance is that neither GPO nor MDM policies should manage feature updates; the Teams Rooms app limits the Windows feature version itself. Remove this setting for Teams Rooms devices.' -f $fv, $fvSource))
            }
        }
    }
}

Write-Section 'Summary: values that influence what Windows Update offers'
if ($flagged.Count -gt 0) {
    $flagged | Format-Table -AutoSize -Wrap | Write-Report
    if ($mtr.Count -gt 0) {
        Write-Report 'Note: the Teams Rooms app itself uses Windows Update for Business policy to hold feature updates, so some feature-related values are expected even with no GPO or Intune policy.'
    }
    Write-Report 'Focus on anything affecting quality updates, pause, scan source or access to Windows Update. The Source column shows which provider set each MDM value.'
}
else {
    Write-Report 'None found.'
}
#endregion Policy and state registry

#region Update services
Write-Section 'Update services registered with the Windows Update Agent'
$wuServiceIds = @('9482f4b4-e343-43b6-b170-9a65bc822c77', '7971f918-a847-4430-9279-4a52d1efe18d') # Windows Update, Microsoft Update
try {
    $sm = New-Object -ComObject Microsoft.Update.ServiceManager
    $services = @($sm.Services | Select-Object Name, ServiceID, IsManaged, IsRegisteredWithAU, IsDefaultAUService)
    $services | Format-Table -AutoSize -Wrap | Write-Report
    $defaultSvc = @($services | Where-Object { $_.IsDefaultAUService })
    if ($defaultSvc.Count -gt 0 -and ($wuServiceIds -notcontains $defaultSvc[0].ServiceID)) {
        [void]$findings.Add(('Default AU service is "{0}" ({1}), not Windows Update / Microsoft Update. Scans are going somewhere other than Microsoft.' -f $defaultSvc[0].Name, $defaultSvc[0].ServiceID))
    }
}
catch {
    Write-Report ('Could not query ServiceManager: {0}' -f (Get-ErrorText $_))
}
#endregion Update services

#region WUA searches
$session = New-Object -ComObject Microsoft.Update.Session
$session.ClientApplicationID = 'BriComp WU scan diagnostics'

$searchPlan = @(
    [pscustomobject]@{ Key = 'DefaultVisible'; Label = 'Search 1: default source, not installed, not hidden'; ServerSelection = 0; Criteria = 'IsInstalled=0 and IsHidden=0' }
    [pscustomobject]@{ Key = 'DefaultHidden';  Label = 'Search 2: default source, not installed, HIDDEN';     ServerSelection = 0; Criteria = 'IsInstalled=0 and IsHidden=1' }
    [pscustomobject]@{ Key = 'WUDirect';       Label = 'Search 3: Windows Update direct (ServerSelection=2), not installed, hidden or not'; ServerSelection = 2; Criteria = 'IsInstalled=0' }
)

$searchResults = @{}
foreach ($s in $searchPlan) {
    Write-Section $s.Label
    Write-Report ('Criteria: {0}   ServerSelection: {1}' -f $s.Criteria, $s.ServerSelection)
    $entry = [pscustomobject]@{ Count = $null; ResultCode = $null; Error = $null; Titles = @() }
    try {
        $searcher = $session.CreateUpdateSearcher()
        $searcher.ServerSelection = $s.ServerSelection
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $result = $searcher.Search($s.Criteria)
        $sw.Stop()
        $entry.Count = $result.Updates.Count
        $entry.ResultCode = $result.ResultCode
        Write-Report ('ResultCode: {0} ({1})   Updates: {2}   Elapsed: {3:N0}s' -f $result.ResultCode, (Get-ResultCodeText $result.ResultCode), $result.Updates.Count, $sw.Elapsed.TotalSeconds)

        try {
            foreach ($w in $result.Warnings) {
                Write-Report ('Warning: 0x{0:X8} {1}' -f $w.HResult, $w.Message)
            }
        }
        catch {
            Write-Report ('Could not read search warnings: {0}' -f (Get-ErrorText $_))
        }

        $rows = foreach ($u in $result.Updates) {
            $type = 'Software'
            if ($u.Type -eq 2) { $type = 'Driver' }
            $kbs = @($u.KBArticleIDs | ForEach-Object { 'KB' + $_ }) -join ','
            $cats = @($u.Categories | ForEach-Object { $_.Name }) -join '; '
            [pscustomobject]@{
                Title      = $u.Title
                KB         = $kbs
                Type       = $type
                Hidden     = $u.IsHidden
                Downloaded = $u.IsDownloaded
                Categories = $cats
            }
        }
        if ($rows) {
            $rows | Format-Table -AutoSize -Wrap | Write-Report
            $entry.Titles = @($rows | ForEach-Object { $_.Title })
        }
    }
    catch {
        $entry.Error = Get-ErrorText $_
        Write-Report ('Search threw: {0}' -f $entry.Error)
    }
    $searchResults[$s.Key] = $entry
}
#endregion WUA searches

#region History
# Defender security intelligence (definition) updates arrive several times a day and would
# drown out everything else, so they are summarized separately instead of listed.
$defPattern = '(Security Intelligence|Definition) Update for Microsoft Defender Antivirus|KB2267602'
$allHistory = @()
$historyError = $null
try {
    $hs = $session.CreateUpdateSearcher()
    $total = $hs.GetTotalHistoryCount()
    if ($total -gt 0) {
        $allHistory = @(foreach ($h in $hs.QueryHistory(0, $total)) {
            $op = 'Other'
            if ($h.Operation -eq 1) { $op = 'Install' }
            elseif ($h.Operation -eq 2) { $op = 'Uninstall' }
            $installer = ([string]$h.ClientApplicationID) -replace '^<<PROCESS>>:\s*', ''
            [pscustomobject]@{
                Date      = $h.Date.ToLocalTime()
                Operation = $op
                Result    = Get-ResultCodeText $h.ResultCode
                HResult   = ('0x{0:X8}' -f $h.HResult)
                Installer = $installer
                Title     = [string]$h.Title
            }
        })
    }
}
catch {
    $historyError = Get-ErrorText $_
}

# Microsoft Store app installs are recorded with an installer of 'Acquisition;...'
$defHistory   = @($allHistory | Where-Object { $_.Title -match $defPattern })
$storeHistory = @($allHistory | Where-Object { ($_.Title -notmatch $defPattern) -and ($_.Installer -like 'Acquisition*') })
$otherHistory = @($allHistory | Where-Object { ($_.Title -notmatch $defPattern) -and ($_.Installer -notlike 'Acquisition*') })

Write-Section 'Update history from WUA: Windows, driver and other updates (newest 40, local time)'
if ($historyError) {
    Write-Report ('Could not query history: {0}' -f $historyError)
}
else {
    Write-Report ('Total history entries: {0}   (Defender definitions: {1}, Store apps: {2}, everything else: {3}). Definitions and Store apps are summarized in their own sections.' -f $allHistory.Count, $defHistory.Count, $storeHistory.Count, $otherHistory.Count)
    if ($otherHistory.Count -gt 0) {
        $otherHistory |
            Sort-Object -Property Date -Descending |
            Select-Object -First 40 |
            Select-Object @{ n = 'Date'; e = { $_.Date.ToString('yyyy-MM-dd HH:mm') } }, Operation, Result, HResult, Installer, Title |
            Format-Table -AutoSize -Wrap | Write-Report
    }
}

Write-Section 'Update history from WUA: which program installs updates on this device'
if ($allHistory.Count -gt 0) {
    $byInstaller = foreach ($g in ($allHistory | Group-Object -Property Installer)) {
        $name = $g.Name
        if ([string]::IsNullOrEmpty($name)) { $name = '(not recorded)' }
        $sortedGroup = @($g.Group | Sort-Object -Property Date)
        [pscustomobject]@{
            Installer = $name
            Entries   = $g.Count
            Failed    = @($g.Group | Where-Object { $_.Result -eq 'Failed' }).Count
            Earliest  = $sortedGroup[0].Date.ToString('yyyy-MM-dd')
            Latest    = $sortedGroup[-1].Date.ToString('yyyy-MM-dd HH:mm')
        }
    }
    $byInstaller | Sort-Object -Property Entries -Descending | Format-Table -AutoSize | Write-Report
    Write-Report 'Note: Settings > Windows Update > Update history does not list updates installed by other programs through the Windows Update API (on Teams Rooms, the Pro agent ServicePortalAgent.exe). Use this report or Get-HotFix instead.'
}
else {
    Write-Report '(no history entries)'
}

Write-Section 'Update history from WUA: entries that did not succeed (newest 15, all update types)'
$problemHistory = @($allHistory | Where-Object { $_.Result -ne 'Succeeded' })
if ($problemHistory.Count -gt 0) {
    Write-Report ('{0} history entries did not succeed.' -f $problemHistory.Count)
    $problemHistory |
        Sort-Object -Property Date -Descending |
        Select-Object -First 15 |
        Select-Object @{ n = 'Date'; e = { $_.Date.ToString('yyyy-MM-dd HH:mm') } }, Operation, Result, HResult, Installer, Title |
        Format-Table -AutoSize -Wrap | Write-Report

    # Flag recent failures only when the same update has not installed successfully since
    $weekAgo = (Get-Date).AddDays(-7)
    $unresolved = @($problemHistory | Where-Object { $_.Date -ge $weekAgo } | Where-Object {
        $p = $_
        -not ($allHistory | Where-Object { ($_.Title -eq $p.Title) -and ($_.Result -eq 'Succeeded') -and ($_.Date -gt $p.Date) } | Select-Object -First 1)
    })
    if ($unresolved.Count -gt 0) {
        [void]$findings.Add(('{0} update(s) failed in the last 7 days with no later successful install: {1}' -f $unresolved.Count, (($unresolved | ForEach-Object { '{0} ({1})' -f $_.Title, $_.HResult }) -join ' | ')))
    }
}
else {
    Write-Report 'None.'
}

Write-Section 'Update history from WUA: Microsoft Store app installs (summarized)'
if ($storeHistory.Count -gt 0) {
    $sortedStore = @($storeHistory | Sort-Object -Property Date -Descending)
    [pscustomobject]@{
        TotalInHistory = $storeHistory.Count
        Failed         = @($storeHistory | Where-Object { $_.Result -eq 'Failed' }).Count
        DistinctApps   = @($storeHistory | Select-Object -ExpandProperty Title -Unique).Count
        Latest         = $sortedStore[0].Date.ToString('yyyy-MM-dd HH:mm')
    } | Format-List | Write-Report
    $storeApps = foreach ($g in ($storeHistory | Group-Object -Property Title)) {
        $sg = @($g.Group | Sort-Object -Property Date -Descending)
        [pscustomobject]@{ App = $g.Name; Installs = $g.Count; Latest = $sg[0].Date; LastResult = $sg[0].Result }
    }
    Write-Report 'Apps (most recently installed first, up to 10):'
    $storeApps |
        Sort-Object -Property Latest -Descending |
        Select-Object -First 10 App, Installs, @{ n = 'Latest'; e = { $_.Latest.ToString('yyyy-MM-dd HH:mm') } }, LastResult |
        Format-Table -AutoSize | Write-Report
}
else {
    Write-Report '(none in history)'
}

Write-Section 'Microsoft Defender security intelligence (definitions)'
Write-Report '--- Current state (Get-MpComputerStatus) ---'
try {
    $mp = Get-MpComputerStatus -ErrorAction Stop
    [pscustomobject]@{
        SignatureVersion     = $mp.AntivirusSignatureVersion
        SignatureLastUpdated = $mp.AntivirusSignatureLastUpdated
        SignatureAgeDays     = $mp.AntivirusSignatureAge
        EngineVersion        = $mp.AMEngineVersion
        PlatformVersion      = $mp.AMProductVersion
        RealTimeProtection   = $mp.RealTimeProtectionEnabled
    } | Format-List | Write-Report
    if ($mp.AntivirusSignatureLastUpdated) {
        $sigAgeHours = ((Get-Date) - $mp.AntivirusSignatureLastUpdated).TotalHours
        if ($sigAgeHours -gt 24) {
            [void]$findings.Add(('Defender security intelligence was last updated {0:N0} hours ago ({1}). Check how this device receives Defender updates.' -f $sigAgeHours, $mp.AntivirusSignatureLastUpdated))
        }
    }
}
catch {
    Write-Report ('Get-MpComputerStatus failed: {0}' -f (Get-ErrorText $_))
}

Write-Report '--- Delivered through Windows Update (WUA history) ---'
if ($defHistory.Count -gt 0) {
    $now = Get-Date
    $sortedDef = @($defHistory | Sort-Object -Property Date -Descending)
    [pscustomobject]@{
        TotalInHistory  = $defHistory.Count
        Succeeded       = @($defHistory | Where-Object { $_.Result -eq 'Succeeded' }).Count
        Failed          = @($defHistory | Where-Object { $_.Result -eq 'Failed' }).Count
        Last24Hours     = @($defHistory | Where-Object { $_.Date -ge $now.AddHours(-24) }).Count
        Last7Days       = @($defHistory | Where-Object { $_.Date -ge $now.AddDays(-7) }).Count
        OldestInHistory = $sortedDef[-1].Date.ToString('yyyy-MM-dd HH:mm')
        Installers      = (@($defHistory | Select-Object -ExpandProperty Installer -Unique) -join ', ')
    } | Format-List | Write-Report
    Write-Report 'Most recent 3:'
    $sortedDef |
        Select-Object -First 3 |
        Select-Object @{ n = 'Date'; e = { $_.Date.ToString('yyyy-MM-dd HH:mm') } },
                      Result,
                      @{ n = 'Version'; e = { if ($_.Title -match 'Version ([0-9.]+)') { $Matches[1] } else { '' } } },
                      Installer |
        Format-Table -AutoSize | Write-Report
    if ($sortedDef[0].Result -ne 'Succeeded') {
        [void]$findings.Add(('The most recent Defender definition update in WUA history ({0}) ended with result {1} ({2}).' -f $sortedDef[0].Date.ToString('yyyy-MM-dd HH:mm'), $sortedDef[0].Result, $sortedDef[0].HResult))
    }
}
else {
    Write-Report '(none in WUA history - definitions may be arriving another way; rely on the current state above)'
}

Write-Section 'Installed hotfixes (Get-HotFix, newest 10)'
Get-HotFix -ErrorAction SilentlyContinue |
    Sort-Object -Property InstalledOn -Descending |
    Select-Object -First 10 HotFixID, Description, InstalledOn |
    Format-Table -AutoSize | Write-Report
#endregion History

#region Events
Write-Section 'WindowsUpdateClient operational events (newest 50)'
try {
    Get-WinEvent -LogName 'Microsoft-Windows-WindowsUpdateClient/Operational' -MaxEvents 50 -ErrorAction Stop |
        Select-Object @{ n = 'Time'; e = { $_.TimeCreated.ToString('yyyy-MM-dd HH:mm:ss') } },
                      Id,
                      LevelDisplayName,
                      @{ n = 'Message'; e = { ([string]$_.Message -replace '\s+', ' ').Trim() } } |
        Format-Table -AutoSize -Wrap | Write-Report
}
catch {
    Write-Report ('Could not read event log: {0}' -f (Get-ErrorText $_))
}
#endregion Events

#region Proxy
Write-Section 'Proxy configuration'
Write-Report '--- netsh winhttp show proxy ---'
netsh.exe winhttp show proxy | Write-Report
Write-Report '--- BITS proxy, LocalSystem ---'
bitsadmin.exe /util /getieproxy LOCALSYSTEM | Write-Report
Write-Report '--- BITS proxy, NetworkService ---'
bitsadmin.exe /util /getieproxy NETWORKSERVICE | Write-Report
#endregion Proxy

#region TLS
Write-Section 'TLS certificate presented for Windows Update endpoints (direct TCP 443, bypasses any configured proxy)'
$tlsHosts = @('fe3cr.delivery.mp.microsoft.com', 'slscr.update.microsoft.com')
$tlsRows = foreach ($tlsHost in $tlsHosts) {
    $row = [pscustomobject]@{ Host = $tlsHost; Address = ''; Issuer = ''; Subject = ''; ChainErrors = ''; Error = '' }
    $tcp = $null
    $ssl = $null
    try {
        $addr = [System.Net.Dns]::GetHostAddresses($tlsHost) |
            Where-Object { $_.AddressFamily -eq [System.Net.Sockets.AddressFamily]::InterNetwork } |
            Select-Object -First 1
        if (-not $addr) { throw 'No IPv4 address resolved.' }
        $row.Address = $addr.IPAddressToString

        $tcp = New-Object System.Net.Sockets.TcpClient
        $iar = $tcp.BeginConnect($addr, 443, $null, $null)
        if (-not $iar.AsyncWaitHandle.WaitOne(5000)) { throw 'TCP connect timed out after 5 seconds.' }
        $tcp.EndConnect($iar)

        $script:tlsPolicyErrors = $null
        $callback = [System.Net.Security.RemoteCertificateValidationCallback]{
            param($cbSender, $cbCertificate, $cbChain, $cbPolicyErrors)
            $script:tlsPolicyErrors = $cbPolicyErrors
            return $true
        }
        $ssl = [System.Net.Security.SslStream]::new($tcp.GetStream(), $false, $callback)
        $ssl.AuthenticateAsClient($tlsHost, $null, [System.Security.Authentication.SslProtocols]::Tls12, $false)
        $cert = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($ssl.RemoteCertificate)
        $row.Issuer = $cert.Issuer
        $row.Subject = $cert.Subject
        $row.ChainErrors = [string]$script:tlsPolicyErrors
    }
    catch {
        $row.Error = Get-ErrorText $_
    }
    finally {
        if ($ssl) { $ssl.Dispose() }
        if ($tcp) { $tcp.Close() }
    }
    $row
}
$tlsRows | Format-List | Write-Report

foreach ($r in $tlsRows) {
    if ($r.Issuer -and ($r.Issuer -notmatch 'Microsoft')) {
        [void]$findings.Add(('TLS to {0} was issued by "{1}" - not a Microsoft CA. Something in the path (firewall decryption, proxy) is intercepting Windows Update traffic.' -f $r.Host, $r.Issuer))
    }
    if ($r.Error) {
        [void]$findings.Add(('Could not complete a TLS handshake to {0}: {1}' -f $r.Host, $r.Error))
    }
}
#endregion TLS

#region Time, disk, reboot, services
Write-Section 'Time'
w32tm.exe /query /status | Write-Report
Write-Report '--- Offset vs time.windows.com (3 samples) ---'
w32tm.exe /stripchart /computer:time.windows.com /samples:3 /dataonly | Write-Report

Write-Section 'System drive'
Get-CimInstance -ClassName Win32_LogicalDisk -Filter ("DeviceID='{0}'" -f $env:SystemDrive) |
    Select-Object DeviceID,
                  @{ n = 'FreeGB'; e = { [Math]::Round($_.FreeSpace / 1GB, 1) } },
                  @{ n = 'SizeGB'; e = { [Math]::Round($_.Size / 1GB, 1) } } |
    Format-Table -AutoSize | Write-Report

Write-Section 'Pending reboot indicators'
$pfro = Get-ItemProperty -Path 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager' -Name 'PendingFileRenameOperations' -ErrorAction SilentlyContinue
[pscustomobject]@{
    WURebootRequired            = Test-Path -Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired'
    CBSRebootPending            = Test-Path -Path 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending'
    PendingFileRenameOperations = [bool]$pfro
} | Format-List | Write-Report

Write-Section 'Update-related services'
$svcRows = foreach ($svcName in @('wuauserv', 'UsoSvc', 'WaaSMedicSvc', 'BITS', 'DoSvc', 'CryptSvc', 'TrustedInstaller')) {
    try {
        $svc = Get-Service -Name $svcName -ErrorAction Stop
        [pscustomobject]@{ Name = $svc.Name; Status = [string]$svc.Status; StartType = [string]$svc.StartType }
    }
    catch {
        [pscustomobject]@{ Name = $svcName; Status = 'Not found / no access'; StartType = '' }
    }
}
$svcRows | Format-Table -AutoSize | Write-Report
#endregion Time, disk, reboot, services

#region WindowsUpdate.log
if (-not $SkipWindowsUpdateLog) {
    Write-Section 'Decoded WindowsUpdate.log'
    $wuLog = Join-Path -Path $OutputPath -ChildPath ('{0}_WindowsUpdate_{1}.log' -f $env:COMPUTERNAME, $stamp)
    try {
        Get-WindowsUpdateLog -LogPath $wuLog -ErrorAction Stop | Out-Null
        if (Test-Path -Path $wuLog) {
            Write-Report ('Written to: {0}' -f $wuLog)
        }
        else {
            Write-Report 'Get-WindowsUpdateLog completed but no log file was written.'
        }
    }
    catch {
        Write-Report ('Get-WindowsUpdateLog failed: {0}' -f (Get-ErrorText $_))
    }
}
#endregion WindowsUpdate.log

#region Findings
$dv = $searchResults['DefaultVisible']
$dh = $searchResults['DefaultHidden']
$wd = $searchResults['WUDirect']

foreach ($k in @('DefaultVisible', 'DefaultHidden', 'WUDirect')) {
    $e = $searchResults[$k]
    if ($e -and $e.Error) {
        [void]$findings.Add(('{0} search failed with {1}. A scan error usually points at connectivity, TLS, proxy, clock or a damaged WU component rather than at what is being offered.' -f $k, $e.Error))
    }
}

if ($dh -and ($dh.Count -gt 0)) {
    [void]$findings.Add(('{0} update(s) are HIDDEN and will never show in Settings > Windows Update: {1}' -f $dh.Count, ($dh.Titles -join ' | ')))
}

if ($dv -and $dh -and $wd -and ($null -ne $dv.Count) -and ($null -ne $dh.Count) -and ($null -ne $wd.Count)) {
    if ($wd.Count -gt ($dv.Count + $dh.Count)) {
        [void]$findings.Add(('Windows Update direct found {0} update(s); the default source found {1} (+{2} hidden). The default AU service or scan-source policy is steering scans away from Windows Update.' -f $wd.Count, $dv.Count, $dh.Count))
    }
    if (($dv.Count -eq 0) -and ($dh.Count -eq 0) -and ($wd.Count -eq 0) -and ($dv.ResultCode -eq 2) -and ($wd.ResultCode -eq 2)) {
        [void]$findings.Add(('All scans succeeded and returned nothing. Compare build {0} ({1}) with the latest B release for that version on the Windows 11 release information page. If it matches, there is nothing to install. If it is behind, the answer is in the policy summary (quality deferral / pause / target version / scan source) or in WindowsUpdate.log (why the cumulative update was judged not applicable).' -f $osBuild, $cv.DisplayVersion))
    }
}

Write-Section 'Findings'
if ($findings.Count -gt 0) {
    $i = 0
    foreach ($f in $findings) {
        $i++
        Write-Report ('{0}. {1}' -f $i, $f)
    }
}
else {
    Write-Report 'No automatic findings. Review the policy summary, search results and events above.'
}

Write-Section 'Done'
Write-Report ('Report saved to: {0}' -f $reportFile)
#endregion Findings

# SIG # Begin signature block
# MIIobgYJKoZIhvcNAQcCoIIoXzCCKFsCAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCB+UVvJJT7Wk0RJ
# lh/1WrdlF6LQ7Gw1imUCUcMOfWr5iKCCIWswggWNMIIEdaADAgECAhAOmxiO+dAt
# 5+/bUOIIQBhaMA0GCSqGSIb3DQEBDAUAMGUxCzAJBgNVBAYTAlVTMRUwEwYDVQQK
# EwxEaWdpQ2VydCBJbmMxGTAXBgNVBAsTEHd3dy5kaWdpY2VydC5jb20xJDAiBgNV
# BAMTG0RpZ2lDZXJ0IEFzc3VyZWQgSUQgUm9vdCBDQTAeFw0yMjA4MDEwMDAwMDBa
# Fw0zMTExMDkyMzU5NTlaMGIxCzAJBgNVBAYTAlVTMRUwEwYDVQQKEwxEaWdpQ2Vy
# dCBJbmMxGTAXBgNVBAsTEHd3dy5kaWdpY2VydC5jb20xITAfBgNVBAMTGERpZ2lD
# ZXJ0IFRydXN0ZWQgUm9vdCBHNDCCAiIwDQYJKoZIhvcNAQEBBQADggIPADCCAgoC
# ggIBAL/mkHNo3rvkXUo8MCIwaTPswqclLskhPfKK2FnC4SmnPVirdprNrnsbhA3E
# MB/zG6Q4FutWxpdtHauyefLKEdLkX9YFPFIPUh/GnhWlfr6fqVcWWVVyr2iTcMKy
# unWZanMylNEQRBAu34LzB4TmdDttceItDBvuINXJIB1jKS3O7F5OyJP4IWGbNOsF
# xl7sWxq868nPzaw0QF+xembud8hIqGZXV59UWI4MK7dPpzDZVu7Ke13jrclPXuU1
# 5zHL2pNe3I6PgNq2kZhAkHnDeMe2scS1ahg4AxCN2NQ3pC4FfYj1gj4QkXCrVYJB
# MtfbBHMqbpEBfCFM1LyuGwN1XXhm2ToxRJozQL8I11pJpMLmqaBn3aQnvKFPObUR
# WBf3JFxGj2T3wWmIdph2PVldQnaHiZdpekjw4KISG2aadMreSx7nDmOu5tTvkpI6
# nj3cAORFJYm2mkQZK37AlLTSYW3rM9nF30sEAMx9HJXDj/chsrIRt7t/8tWMcCxB
# YKqxYxhElRp2Yn72gLD76GSmM9GJB+G9t+ZDpBi4pncB4Q+UDCEdslQpJYls5Q5S
# UUd0viastkF13nqsX40/ybzTQRESW+UQUOsxxcpyFiIJ33xMdT9j7CFfxCBRa2+x
# q4aLT8LWRV+dIPyhHsXAj6KxfgommfXkaS+YHS312amyHeUbAgMBAAGjggE6MIIB
# NjAPBgNVHRMBAf8EBTADAQH/MB0GA1UdDgQWBBTs1+OC0nFdZEzfLmc/57qYrhwP
# TzAfBgNVHSMEGDAWgBRF66Kv9JLLgjEtUYunpyGd823IDzAOBgNVHQ8BAf8EBAMC
# AYYweQYIKwYBBQUHAQEEbTBrMCQGCCsGAQUFBzABhhhodHRwOi8vb2NzcC5kaWdp
# Y2VydC5jb20wQwYIKwYBBQUHMAKGN2h0dHA6Ly9jYWNlcnRzLmRpZ2ljZXJ0LmNv
# bS9EaWdpQ2VydEFzc3VyZWRJRFJvb3RDQS5jcnQwRQYDVR0fBD4wPDA6oDigNoY0
# aHR0cDovL2NybDMuZGlnaWNlcnQuY29tL0RpZ2lDZXJ0QXNzdXJlZElEUm9vdENB
# LmNybDARBgNVHSAECjAIMAYGBFUdIAAwDQYJKoZIhvcNAQEMBQADggEBAHCgv0Nc
# Vec4X6CjdBs9thbX979XB72arKGHLOyFXqkauyL4hxppVCLtpIh3bb0aFPQTSnov
# Lbc47/T/gLn4offyct4kvFIDyE7QKt76LVbP+fT3rDB6mouyXtTP0UNEm0Mh65Zy
# oUi0mcudT6cGAxN3J0TU53/oWajwvy8LpunyNDzs9wPHh6jSTEAZNUZqaVSwuKFW
# juyk1T3osdz9HNj0d1pcVIxv76FQPfx2CWiEn2/K2yCNNWAcAgPLILCsWKAOQGPF
# mCLBsln1VWvPJ6tsds5vIy30fnFqI2si/xK4VC0nftg62fC2h5b9W9FcrBjDTZ9z
# twGpn1eqXijiuZQwggawMIIEmKADAgECAhAIrUCyYNKcTJ9ezam9k67ZMA0GCSqG
# SIb3DQEBDAUAMGIxCzAJBgNVBAYTAlVTMRUwEwYDVQQKEwxEaWdpQ2VydCBJbmMx
# GTAXBgNVBAsTEHd3dy5kaWdpY2VydC5jb20xITAfBgNVBAMTGERpZ2lDZXJ0IFRy
# dXN0ZWQgUm9vdCBHNDAeFw0yMTA0MjkwMDAwMDBaFw0zNjA0MjgyMzU5NTlaMGkx
# CzAJBgNVBAYTAlVTMRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4
# RGlnaUNlcnQgVHJ1c3RlZCBHNCBDb2RlIFNpZ25pbmcgUlNBNDA5NiBTSEEzODQg
# MjAyMSBDQTEwggIiMA0GCSqGSIb3DQEBAQUAA4ICDwAwggIKAoICAQDVtC9C0Cit
# eLdd1TlZG7GIQvUzjOs9gZdwxbvEhSYwn6SOaNhc9es0JAfhS0/TeEP0F9ce2vnS
# 1WcaUk8OoVf8iJnBkcyBAz5NcCRks43iCH00fUyAVxJrQ5qZ8sU7H/Lvy0daE6ZM
# swEgJfMQ04uy+wjwiuCdCcBlp/qYgEk1hz1RGeiQIXhFLqGfLOEYwhrMxe6TSXBC
# Mo/7xuoc82VokaJNTIIRSFJo3hC9FFdd6BgTZcV/sk+FLEikVoQ11vkunKoAFdE3
# /hoGlMJ8yOobMubKwvSnowMOdKWvObarYBLj6Na59zHh3K3kGKDYwSNHR7OhD26j
# q22YBoMbt2pnLdK9RBqSEIGPsDsJ18ebMlrC/2pgVItJwZPt4bRc4G/rJvmM1bL5
# OBDm6s6R9b7T+2+TYTRcvJNFKIM2KmYoX7BzzosmJQayg9Rc9hUZTO1i4F4z8ujo
# 7AqnsAMrkbI2eb73rQgedaZlzLvjSFDzd5Ea/ttQokbIYViY9XwCFjyDKK05huzU
# tw1T0PhH5nUwjewwk3YUpltLXXRhTT8SkXbev1jLchApQfDVxW0mdmgRQRNYmtwm
# KwH0iU1Z23jPgUo+QEdfyYFQc4UQIyFZYIpkVMHMIRroOBl8ZhzNeDhFMJlP/2NP
# TLuqDQhTQXxYPUez+rbsjDIJAsxsPAxWEQIDAQABo4IBWTCCAVUwEgYDVR0TAQH/
# BAgwBgEB/wIBADAdBgNVHQ4EFgQUaDfg67Y7+F8Rhvv+YXsIiGX0TkIwHwYDVR0j
# BBgwFoAU7NfjgtJxXWRM3y5nP+e6mK4cD08wDgYDVR0PAQH/BAQDAgGGMBMGA1Ud
# JQQMMAoGCCsGAQUFBwMDMHcGCCsGAQUFBwEBBGswaTAkBggrBgEFBQcwAYYYaHR0
# cDovL29jc3AuZGlnaWNlcnQuY29tMEEGCCsGAQUFBzAChjVodHRwOi8vY2FjZXJ0
# cy5kaWdpY2VydC5jb20vRGlnaUNlcnRUcnVzdGVkUm9vdEc0LmNydDBDBgNVHR8E
# PDA6MDigNqA0hjJodHRwOi8vY3JsMy5kaWdpY2VydC5jb20vRGlnaUNlcnRUcnVz
# dGVkUm9vdEc0LmNybDAcBgNVHSAEFTATMAcGBWeBDAEDMAgGBmeBDAEEATANBgkq
# hkiG9w0BAQwFAAOCAgEAOiNEPY0Idu6PvDqZ01bgAhql+Eg08yy25nRm95RysQDK
# r2wwJxMSnpBEn0v9nqN8JtU3vDpdSG2V1T9J9Ce7FoFFUP2cvbaF4HZ+N3HLIvda
# qpDP9ZNq4+sg0dVQeYiaiorBtr2hSBh+3NiAGhEZGM1hmYFW9snjdufE5BtfQ/g+
# lP92OT2e1JnPSt0o618moZVYSNUa/tcnP/2Q0XaG3RywYFzzDaju4ImhvTnhOE7a
# brs2nfvlIVNaw8rpavGiPttDuDPITzgUkpn13c5UbdldAhQfQDN8A+KVssIhdXNS
# y0bYxDQcoqVLjc1vdjcshT8azibpGL6QB7BDf5WIIIJw8MzK7/0pNVwfiThV9zeK
# iwmhywvpMRr/LhlcOXHhvpynCgbWJme3kuZOX956rEnPLqR0kq3bPKSchh/jwVYb
# KyP/j7XqiHtwa+aguv06P0WmxOgWkVKLQcBIhEuWTatEQOON8BUozu3xGFYHKi8Q
# xAwIZDwzj64ojDzLj4gLDb879M4ee47vtevLt/B3E+bnKD+sEq6lLyJsQfmCXBVm
# zGwOysWGw/YmMwwHS6DTBwJqakAwSEs0qFEgu60bhQjiWQ1tygVQK+pKHJ6l/aCn
# HwZ05/LWUpD9r4VIIflXO7ScA+2GRfS0YW6/aOImYIbqyK+p/pQd52MbOoZWeE4w
# gga0MIIEnKADAgECAhANx6xXBf8hmS5AQyIMOkmGMA0GCSqGSIb3DQEBCwUAMGIx
# CzAJBgNVBAYTAlVTMRUwEwYDVQQKEwxEaWdpQ2VydCBJbmMxGTAXBgNVBAsTEHd3
# dy5kaWdpY2VydC5jb20xITAfBgNVBAMTGERpZ2lDZXJ0IFRydXN0ZWQgUm9vdCBH
# NDAeFw0yNTA1MDcwMDAwMDBaFw0zODAxMTQyMzU5NTlaMGkxCzAJBgNVBAYTAlVT
# MRcwFQYDVQQKEw5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4RGlnaUNlcnQgVHJ1
# c3RlZCBHNCBUaW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYgMjAyNSBDQTEwggIi
# MA0GCSqGSIb3DQEBAQUAA4ICDwAwggIKAoICAQC0eDHTCphBcr48RsAcrHXbo0Zo
# dLRRF51NrY0NlLWZloMsVO1DahGPNRcybEKq+RuwOnPhof6pvF4uGjwjqNjfEvUi
# 6wuim5bap+0lgloM2zX4kftn5B1IpYzTqpyFQ/4Bt0mAxAHeHYNnQxqXmRinvuNg
# xVBdJkf77S2uPoCj7GH8BLuxBG5AvftBdsOECS1UkxBvMgEdgkFiDNYiOTx4OtiF
# cMSkqTtF2hfQz3zQSku2Ws3IfDReb6e3mmdglTcaarps0wjUjsZvkgFkriK9tUKJ
# m/s80FiocSk1VYLZlDwFt+cVFBURJg6zMUjZa/zbCclF83bRVFLeGkuAhHiGPMvS
# GmhgaTzVyhYn4p0+8y9oHRaQT/aofEnS5xLrfxnGpTXiUOeSLsJygoLPp66bkDX1
# ZlAeSpQl92QOMeRxykvq6gbylsXQskBBBnGy3tW/AMOMCZIVNSaz7BX8VtYGqLt9
# MmeOreGPRdtBx3yGOP+rx3rKWDEJlIqLXvJWnY0v5ydPpOjL6s36czwzsucuoKs7
# Yk/ehb//Wx+5kMqIMRvUBDx6z1ev+7psNOdgJMoiwOrUG2ZdSoQbU2rMkpLiQ6bG
# RinZbI4OLu9BMIFm1UUl9VnePs6BaaeEWvjJSjNm2qA+sdFUeEY0qVjPKOWug/G6
# X5uAiynM7Bu2ayBjUwIDAQABo4IBXTCCAVkwEgYDVR0TAQH/BAgwBgEB/wIBADAd
# BgNVHQ4EFgQU729TSunkBnx6yuKQVvYv1Ensy04wHwYDVR0jBBgwFoAU7NfjgtJx
# XWRM3y5nP+e6mK4cD08wDgYDVR0PAQH/BAQDAgGGMBMGA1UdJQQMMAoGCCsGAQUF
# BwMIMHcGCCsGAQUFBwEBBGswaTAkBggrBgEFBQcwAYYYaHR0cDovL29jc3AuZGln
# aWNlcnQuY29tMEEGCCsGAQUFBzAChjVodHRwOi8vY2FjZXJ0cy5kaWdpY2VydC5j
# b20vRGlnaUNlcnRUcnVzdGVkUm9vdEc0LmNydDBDBgNVHR8EPDA6MDigNqA0hjJo
# dHRwOi8vY3JsMy5kaWdpY2VydC5jb20vRGlnaUNlcnRUcnVzdGVkUm9vdEc0LmNy
# bDAgBgNVHSAEGTAXMAgGBmeBDAEEAjALBglghkgBhv1sBwEwDQYJKoZIhvcNAQEL
# BQADggIBABfO+xaAHP4HPRF2cTC9vgvItTSmf83Qh8WIGjB/T8ObXAZz8OjuhUxj
# aaFdleMM0lBryPTQM2qEJPe36zwbSI/mS83afsl3YTj+IQhQE7jU/kXjjytJgnn0
# hvrV6hqWGd3rLAUt6vJy9lMDPjTLxLgXf9r5nWMQwr8Myb9rEVKChHyfpzee5kH0
# F8HABBgr0UdqirZ7bowe9Vj2AIMD8liyrukZ2iA/wdG2th9y1IsA0QF8dTXqvcnT
# mpfeQh35k5zOCPmSNq1UH410ANVko43+Cdmu4y81hjajV/gxdEkMx1NKU4uHQcKf
# ZxAvBAKqMVuqte69M9J6A47OvgRaPs+2ykgcGV00TYr2Lr3ty9qIijanrUR3anzE
# wlvzZiiyfTPjLbnFRsjsYg39OlV8cipDoq7+qNNjqFzeGxcytL5TTLL4ZaoBdqbh
# OhZ3ZRDUphPvSRmMThi0vw9vODRzW6AxnJll38F0cuJG7uEBYTptMSbhdhGQDpOX
# gpIUsWTjd6xpR6oaQf/DJbg3s6KCLPAlZ66RzIg9sC+NJpud/v4+7RWsWCiKi9EO
# LLHfMR2ZyJ/+xhCx9yHbxtl5TPau1j/1MIDpMPx0LckTetiSuEtQvLsNz3Qbp7wG
# WqbIiOWCnb5WqxL3/BAPvIXKUjPSxyZsq8WhbaM2tszWkPZPubdcMIIG7TCCBNWg
# AwIBAgIQCE/cM09+RU7bww+P+ZIYNTANBgkqhkiG9w0BAQsFADBpMQswCQYDVQQG
# EwJVUzEXMBUGA1UEChMORGlnaUNlcnQsIEluYy4xQTA/BgNVBAMTOERpZ2lDZXJ0
# IFRydXN0ZWQgRzQgVGltZVN0YW1waW5nIFJTQTQwOTYgU0hBMjU2IDIwMjUgQ0Ex
# MB4XDTI2MDgwNTAwMDAwMFoXDTM3MTEwNDIzNTk1OVowYzELMAkGA1UEBhMCVVMx
# FzAVBgNVBAoTDkRpZ2lDZXJ0LCBJbmMuMTswOQYDVQQDEzJEaWdpQ2VydCBTSEEy
# NTYgUlNBNDA5NiBUaW1lc3RhbXAgUmVzcG9uZGVyIDIwMjYgMTCCAiIwDQYJKoZI
# hvcNAQEBBQADggIPADCCAgoCggIBALZ7pvLJ/s1K+NSbTGWz/TjGMPh8CQ6RucZC
# Lv5anHzWJjF/NWJrFIhy24fcpKXlgRiky4WAawDfU3YP0BMxt9l3Dm5oCG5Z69Aq
# EN1kgHg2epx+l+lZBcmJCcN0ASURML5uFIS80sZsDwO3BSkUxDjLJhBI+qiZP3ai
# xAC/qEGLjsBNlLol9VZ7pfGEXiMlneJIC5/YKuizVzNFKZZEeoy/0B8Zm+nzKBgS
# WG52lCO1w+nCg6XpCtklTJXeIg283hw7TmmsZXR+SMbjbrEOvZ3fP2VxIgeR28Y9
# 0ZStd3F9VuA5RVynb/whITPAo9b75Zr4Ta6Mj3URm26QZYMn/FnbuTegcoRcFEZ9
# FOqM5T6MTdtr/n74lIT/ug0eeOzmZ6QTFg33otX+bFRsIolvykE1jive4PuESaT8
# zzVeFWDAMDtozNgLctkGD1ZjkEyZtJrLl5ya0m5doH/ScpaZCZVl6pNUOCybMc/k
# xC6EAmSJY24L0yYKD1Nkddsnb/ItVKi/2nXpQNMu1PT5prW83vV8d67WowuUs0Hd
# Y4H8AMLGvdL/WHEj3ZnqMqAQQP9u3Ai9t+5eQ02GDwy0ODjdzi0xlp70W+ow63/0
# ++YDEX1M0iwgUHwbrJvfpklkZQvw3+kv3vUPItdwroczk9icflf55W1zOEKAcJVA
# IXpcMCU9AgMBAAGjggGVMIIBkTAMBgNVHRMBAf8EAjAAMB0GA1UdDgQWBBQUyWOK
# MC7USvtulPPm40B+9ezN4jAfBgNVHSMEGDAWgBTvb1NK6eQGfHrK4pBW9i/USezL
# TjAOBgNVHQ8BAf8EBAMCB4AwFgYDVR0lAQH/BAwwCgYIKwYBBQUHAwgwgZUGCCsG
# AQUFBwEBBIGIMIGFMCQGCCsGAQUFBzABhhhodHRwOi8vb2NzcC5kaWdpY2VydC5j
# b20wXQYIKwYBBQUHMAKGUWh0dHA6Ly9jYWNlcnRzLmRpZ2ljZXJ0LmNvbS9EaWdp
# Q2VydFRydXN0ZWRHNFRpbWVTdGFtcGluZ1JTQTQwOTZTSEEyNTYyMDI1Q0ExLmNy
# dDBfBgNVHR8EWDBWMFSgUqBQhk5odHRwOi8vY3JsMy5kaWdpY2VydC5jb20vRGln
# aUNlcnRUcnVzdGVkRzRUaW1lU3RhbXBpbmdSU0E0MDk2U0hBMjU2MjAyNUNBMS5j
# cmwwIAYDVR0gBBkwFzAIBgZngQwBBAIwCwYJYIZIAYb9bAcBMA0GCSqGSIb3DQEB
# CwUAA4ICAQCNxTphHp1SCt+ZrAmAfn0oQLFr0mLywSLaDXQIENoyKqxrFbJblzCV
# P/pkXmwXOdrOpWygLzlT12os5ipDCy35RBCg2UMeApEtrfGhz45F4Wt4WGdNdIbR
# Wt3YTYJmpR+b7lr4d7Uwn+H600u4D7RnOGf8Wj4UNgAdZkfHhHv1mx9EVh71SJel
# cEN/oORSjXzdjfw1iZH9d8Nh/thn6hH23d+VsPAr6GAYyzSA02nXD1nYLI7Ijmiv
# +xLCiYC41DSFYL3GhTiy0PxpawPtGRyaBVGzq+UiTfM8pD7KVyF5aQyWP4KhVGUU
# Tnmm/RlYJoW3TiXA/+t0YcT2oRVBm3JETjajHug2AL+v5jhtKVnd3D0rbHXEu27o
# +Q8p4sEWPMqKDB+qbceb6T/6WcwTwXmQ9lOCLLYcsQeSWmvKqzpAec9etE14jOQA
# zLKWdE3w/TCaKtLRaRT7LCkRYVnhA2D73FLje1O5b3HR5eHs0NzU/+xX7NbEdcof
# y0W3Wdwd1XOqtlpg/JgwtKfZM5dqO94lbUveOiJBI+xZEbGRsMNbXmMREUTgu+Oc
# a7Y73MPWcslIx2VhkSKSXjDbD6rgg39H5Mh7QfieAIjWagkJNt68Yfim6cjEzVSi
# LSeZfdkr5dtFPTW6jATlWJdYeeDRGCyatf8R1hSjzSvdN8yWQPT9gzCCB3kwggVh
# oAMCAQICEAPvwdvfaByOuGfVs03RjH4wDQYJKoZIhvcNAQELBQAwaTELMAkGA1UE
# BhMCVVMxFzAVBgNVBAoTDkRpZ2lDZXJ0LCBJbmMuMUEwPwYDVQQDEzhEaWdpQ2Vy
# dCBUcnVzdGVkIEc0IENvZGUgU2lnbmluZyBSU0E0MDk2IFNIQTM4NCAyMDIxIENB
# MTAeFw0yNTA4MTEwMDAwMDBaFw0yODA4MTAyMzU5NTlaMIGAMQswCQYDVQQGEwJV
# UzEQMA4GA1UECBMHQXJpem9uYTEQMA4GA1UEBxMHR2lsYmVydDEfMB0GA1UEChMW
# QnJpQ29tcCBDb21wdXRlcnMsIExMQzELMAkGA1UECxMCSVQxHzAdBgNVBAMTFkJy
# aUNvbXAgQ29tcHV0ZXJzLCBMTEMwggIiMA0GCSqGSIb3DQEBAQUAA4ICDwAwggIK
# AoICAQDmORZ7VshQu610p+5XvpZwuBtGdXz/uDjhb08OBTFpxU+N/J7VrADg5IQr
# l2uow0RaFYPoWAp3tc9sszl9PL1moO0XjIhJngsIaqwZsqu9EO7kIFYZAqE5ziKP
# vipbdtKIw+Bo0BaMUwg5KuwU9Dp+BntlnlPcU00zECuyM/T+VCV+WxpFT1dXIj00
# chaNNSfzvhNc25HapytutgUpurgpTQ4zRpBJ3IhROJWb3yOJ8gcGaIUdqW49RpUg
# 9tuYVxtekZN+1Twl3hBwn8stZ+CD8vaUFARNs6WWgWX+trD9JHIQaxQz9DO0oPVz
# TKPWpJdUQNaPWU3x3hKZgF1nObXQEK31dmwVDlJPKQ/JV9wnkT9bDl4JNILgpJHR
# JYE9oszu0+mSUsjwglN10hrnhcEE6avZIUCN6zGrilVCkWee/mspUVTo0Oz/eaHV
# MnOVt/FH23zq6iMjfKY0bUcRUHE3EiT5bCVyLjxkfQgBlrZsyhcX3lLQ00bccIbA
# DsY+WS2peQKS1CKQAw19fAGct0HmFDWaOKqC6UBl710NH/HUs3K/QGHqWub+wFY5
# ypNC+WDXVd6Klm4CqbzAtWnunrnClbF8GW0418pVVK/syJroSYikyRF7R6dGbQo6
# C2/89l/S5g+dNmmzPBO1I5l4t9X2W4FQByx4b9W1gkHjQ+GcIQIDAQABo4ICAzCC
# Af8wHwYDVR0jBBgwFoAUaDfg67Y7+F8Rhvv+YXsIiGX0TkIwHQYDVR0OBBYEFMBR
# VSnudhF0J79q4bGDuXVuvTkDMD4GA1UdIAQ3MDUwMwYGZ4EMAQQBMCkwJwYIKwYB
# BQUHAgEWG2h0dHA6Ly93d3cuZGlnaWNlcnQuY29tL0NQUzAOBgNVHQ8BAf8EBAMC
# B4AwEwYDVR0lBAwwCgYIKwYBBQUHAwMwgbUGA1UdHwSBrTCBqjBToFGgT4ZNaHR0
# cDovL2NybDMuZGlnaWNlcnQuY29tL0RpZ2lDZXJ0VHJ1c3RlZEc0Q29kZVNpZ25p
# bmdSU0E0MDk2U0hBMzg0MjAyMUNBMS5jcmwwU6BRoE+GTWh0dHA6Ly9jcmw0LmRp
# Z2ljZXJ0LmNvbS9EaWdpQ2VydFRydXN0ZWRHNENvZGVTaWduaW5nUlNBNDA5NlNI
# QTM4NDIwMjFDQTEuY3JsMIGUBggrBgEFBQcBAQSBhzCBhDAkBggrBgEFBQcwAYYY
# aHR0cDovL29jc3AuZGlnaWNlcnQuY29tMFwGCCsGAQUFBzAChlBodHRwOi8vY2Fj
# ZXJ0cy5kaWdpY2VydC5jb20vRGlnaUNlcnRUcnVzdGVkRzRDb2RlU2lnbmluZ1JT
# QTQwOTZTSEEzODQyMDIxQ0ExLmNydDAJBgNVHRMEAjAAMA0GCSqGSIb3DQEBCwUA
# A4ICAQB0dH/YkZqUjUXmYUn/948bMbrlKzTTbdLNQ/9fcPBqdXdqQ/m6c6Bb98Ti
# x9Jmk9Vp5rtqD3E47pRSQ9G9Cn+2WgandklNhYOo3fZIPO7WHA/0hB9cu9bfBxO5
# vV78jR2xow+WLs096OYJaKHMiU8mT498Db2NHLSv6+FeGxf8WZf/Ujp3nrkedlCa
# iMI2wTzbjMBHfQTGYZTAG6Nic1PIpJRs9x817QtAsyhQqPqlxi/J6tui0aMUYnJK
# fZiYJN74v+ANvNqJ9lPIivhc6k90ishsOtb2u8Ol4CDtDjkOSLnqlmU6FL0VygEJ
# g6HafKyspnIx5u+pqG8Icq5LJ0Tk9U6O/1riJlWqo5GYEPRacNXjuAxHXrp5iSoB
# JzabJwiAvZEHYDtfkAt1obbRaVb39ghaGgX/hpgnN3vgagPRCh4zhq5KE0Y/iXUA
# QDXzWndaKL2ScQSj7w5KGsHxDETg2VgrlDfZJ9e4szEX8R2TKmRRoZofBAa4STHq
# s2EYudfauWMV5jFT5d8ux1nUAz8pRLlPUWogJbhBLrtxjH8trjK2+cv/173j4JtO
# hCKjYp6a8wX3ZP3u6x1JdCJ9p0QlA5OpL5IXiFzPxPTB5HJ9W4G5Aq7/bYOI2lH9
# uVPA6OJ+HigaBjL2tsX1D+up2iWVZSEj89P9tvu6sTRYLkDX5zGCBlkwggZVAgEB
# MH0waTELMAkGA1UEBhMCVVMxFzAVBgNVBAoTDkRpZ2lDZXJ0LCBJbmMuMUEwPwYD
# VQQDEzhEaWdpQ2VydCBUcnVzdGVkIEc0IENvZGUgU2lnbmluZyBSU0E0MDk2IFNI
# QTM4NCAyMDIxIENBMQIQA+/B299oHI64Z9WzTdGMfjANBglghkgBZQMEAgEFAKCB
# hDAYBgorBgEEAYI3AgEMMQowCKACgAChAoAAMBkGCSqGSIb3DQEJAzEMBgorBgEE
# AYI3AgEEMBwGCisGAQQBgjcCAQsxDjAMBgorBgEEAYI3AgEVMC8GCSqGSIb3DQEJ
# BDEiBCB0cFi/ctXVOm2R2Ckbkyg1uIeaoYMU+z9v2gt+ILmVOjANBgkqhkiG9w0B
# AQEFAASCAgBLay1haKlFuHyV1yo3k4Yq+PPR1FMTKYtA+1R3S0L0pFIZg7Ma13iQ
# 3pGKJ3Y55x0LVhekCMt4ofoFYILL7TwfrziQyQfQAzwh80QKaoVz/cySN/YVv0i3
# aDXaTZfd6RHEtViMKXd7wp+mGEifpp5Xv+Vsi2qCmx75bBkeDoqlh5t5W6nqOc7i
# JLta+LG4U0YwAMsc2KFNLeL3DYIksfX0Xlk47p84rRLMF6zEncn+Ux3tyOm3sZJO
# VMbOSthbod+Wimm0fx0fjCe7C90HQgNzy1xQXmoHLjjvmLP2MV5vLIZcBhiXf8Pg
# UM8oifEJkZ2YU7yu+OZ5xhgyXDgEd6NfGw4ei1azaqYI/tlfYL33On7wIETHwf5U
# KbgecxARFlsQm0a2SGk4p0vRyiQvNuOiZZPab9Rfg/F8qDybJKYgPk67zPfK5P8l
# foFtuw3CHfTXhEt9QtH0uKaP+Ih86qM7r6Q+tIUQEffnorvGUf0aIgGesJcOcGFu
# CQPyOIsuGWLtPyXVbar7mpt/MTKxc+x06tyzhKNfDfDiNHsubnA/gyuOR00w3q9Q
# DFnE16n5PVmyGBJgWvDEUz+oN4UCPQQDRju4hMzgA31a89IpElXDwO9UqVyK65Tx
# T/lRg82WpjZEJqTZWozB6w1ZUVXOWeF9xTFc2rXN8UNQx+wiRZpYc6GCAyYwggMi
# BgkqhkiG9w0BCQYxggMTMIIDDwIBATB9MGkxCzAJBgNVBAYTAlVTMRcwFQYDVQQK
# Ew5EaWdpQ2VydCwgSW5jLjFBMD8GA1UEAxM4RGlnaUNlcnQgVHJ1c3RlZCBHNCBU
# aW1lU3RhbXBpbmcgUlNBNDA5NiBTSEEyNTYgMjAyNSBDQTECEAhP3DNPfkVO28MP
# j/mSGDUwDQYJYIZIAWUDBAIBBQCgaTAYBgkqhkiG9w0BCQMxCwYJKoZIhvcNAQcB
# MBwGCSqGSIb3DQEJBTEPFw0yNjEyMDIwMDIwNTZaMC8GCSqGSIb3DQEJBDEiBCAF
# KsT+79vHnxxtS7ULQUPEgGrUNu85i1/ZnIsmdfhpXTANBgkqhkiG9w0BAQEFAASC
# AgAB0oEC2IW/26lz+DSnqOPo5lGapt1rp2+U6XNCYKQDK6fiKlxdE3i5PJrZJdIK
# aV3yNoo/lkruhKSZT3RKy/niIIUWJShJESvbiMMOc+r97xdp4HRdviM2hfv7+/ec
# WHhV7B21tdUdRNCtn/K8JgNs4jWehNASMofnCE9HvcVxS1l/cJtPLm7g4t9N519T
# O22V0G05cncycUZ7OrE9lD3md5sy494hkpsctdPRXgK1hN+nZsA0zTy+LJOj8cLG
# Bd0h7oKaPVmh/XpPHAeRPJ0lDorC3qvtV2ZbhLxei0GJ0dGVnD8hTOka0ZwbKC86
# 4taassxso0CD54ULBzZxH1yNUg9VrmtmajJNwm3Lzd4ZCvAeHRAAx+5B2zBkk5Ng
# RptHREYxATj1xG+3ymICaoIECEz8gEy7IChQgNhpA6CrYQrMiE2135UXQ7LJ/Zz5
# sMzKf1dIKoccYUWemqx/mma67+brKlqacjZN2j3on3Lydangso/ugy1ekYBYZI/p
# pUGgdiH3nvcxKhbUeceQ9ZzDjpVze8GD7nlNYh2+Bw6NkWpjI1IiNuT4QPUOHWMo
# hiOqbfkJcsuj3P/whiwJ9BNOblTph1qO2U/Td0ft47M9iwBr6vYEpqJU/v5S0+6N
# 5H+aHeJSA1cnGoNAUEQns+nIxFpdHXt4kfig3pFvab2Syg==
# SIG # End signature block
