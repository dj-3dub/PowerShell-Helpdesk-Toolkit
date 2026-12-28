Describe 'Option 54: sleep, wake and shutdown' {
    BeforeAll {
        $scripts = Join-Path $TestDrive 'kit/scripts'
        $null = New-Item $scripts -ItemType Directory -Force
        foreach ($file in 'Common', 'Test-SleepAndPower', 'Invoke-HelpdeskToolkit') { Copy-Item (Join-Path $PSScriptRoot "../scripts/$file.ps1") $scripts }
        Add-Content (Join-Path $scripts 'Common.ps1') @'

function Test-HelpdeskElevated { $fake.Elevated }
function Get-HelpdeskRegistryValue([string]$Path, [string]$Name) { $fake.Registry["$(($Path -split '\\')[-1])/$Name"] }
'@
        $hadRoot = Test-Path Variable:global:RepoRoot
        if ($hadRoot) { $oldRoot = $global:RepoRoot; $oldAudit = $global:AuditLogPath }
        $oldOS = $env:OS; $env:OS = $null

        function Assert-Working($Name) { if ($fake.Broken -contains $Name) { throw "$Name is broken" } }
        function powercfg.exe {
            $fake.Calls.Add("$args")
            Assert-Working $args[0]
            if ($args[0] -eq $fake.Refuse) { $global:LASTEXITCODE = 1; 'Access denied'; return }
            if ($args[0] -eq '/sleepstudy') { 'study' | Set-Content -LiteralPath $args[2] }
            $fake[$args[0]] -split "`n"
        }
        function Get-CimInstance {
            [CmdletBinding()]param($ClassName)
            Assert-Working $ClassName
            if ($ClassName -eq 'Win32_Battery') { if ($fake.Battery) { [pscustomobject]@{ Name = 'Battery' } } }
            else { [pscustomobject]@{ LastBootUpTime = $fake.LastBoot } }
        }
        function Get-ScheduledTask { [CmdletBinding()]param() Assert-Working 'Tasks'; $fake.Tasks }
        function Get-NetAdapter { [CmdletBinding()]param() Assert-Working 'Adapters'; [pscustomobject]@{ InterfaceDescription = 'Contoso Ethernet' } }
        function Get-WinEvent {
            [CmdletBinding()]param($FilterHashtable, $MaxEvents)
            Assert-Working $FilterHashtable.ProviderName
            $found = @($fake.Events | Where-Object { $_.Provider -eq $FilterHashtable.ProviderName -and $_.Id -in $FilterHashtable.Id -and $_.TimeCreated -ge $FilterHashtable.StartTime })
            if (-not $found.Count) { Write-Error 'none' -ErrorId 'NoMatchingEventsFound' -ErrorAction Stop }
            $found | Sort-Object TimeCreated -Descending | Select-Object -First $MaxEvents
        }
        function Add-Event($Provider, $Id, $HoursAgo, $Data = @{}, $Message = '') {
            $rows = foreach ($key in $Data.Keys) { "<Data Name='$key'>$([Security.SecurityElement]::Escape("$($Data[$key])"))</Data>" }
            $record = [pscustomobject]@{
                Provider = "Microsoft-Windows-$Provider"; Id = $Id; TimeCreated = $now.AddHours(-$HoursAgo); Message = $Message
                Xml = "<Event xmlns='http://schemas.microsoft.com/win/2004/08/events/event'><EventData>$rows</EventData></Event>"
            }
            $fake.Events.Add(($record | Add-Member ScriptMethod ToXml { $this.Xml } -PassThru))
        }
        function New-Setting($Guid, $Ac, $Dc) {
            "    Power Setting GUID: $Guid  (Name)`n      Minimum Possible Setting: 0x00000000`n      Maximum Possible Setting: 0xffffffff`n    Current AC Power Setting Index: 0x{0:x8}`n    Current DC Power Setting Index: 0x{1:x8}`n" -f $Ac, $Dc
        }
        function Get-Report($Parameters = @{}) {
            Get-ChildItem (Join-Path $TestDrive 'kit') -Recurse -Include '*_T1.txt', '*_T1.html' | Remove-Item
            $null = & (Join-Path $scripts 'Test-SleepAndPower.ps1') -TicketId T1 @Parameters 6>&1
            Get-Content (Get-ChildItem (Join-Path $TestDrive 'kit') -Recurse -Filter 'SleepPower_*_T1.txt').FullName -Raw
        }
        $sleep = '29f6c1db-86da-48c5-9fdb-f2b67b1f44da'; $lid = '5ca83367-6e45-459f-a27b-476b1d01c936'
        $modernStates = "The following sleep states are available on this system:`n    Standby (S0 Low Power Idle) Network Connected`n    Hibernate`n`nThe following sleep states are not available on this system:`n    Standby (S3)`n`tNot supported while S0 is supported."
    }
    BeforeEach {
        $now = Get-Date
        $fake = @{
            Elevated = $true; Battery = $true; Broken = @(); Refuse = ''; Registry = @{}; Tasks = @(); LastBoot = $now.AddDays(-2)
            Calls = [Collections.Generic.List[string]]::new(); Events = [Collections.Generic.List[object]]::new()
            '/a' = "The following sleep states are available on this system:`n    Standby (S3)`n    Hibernate`n`nThe following sleep states are not available on this system:`n    Standby (S1)`n`tThe system firmware does not support this standby state."
            '/qh' = "Power Scheme GUID: 381b4222-f694-41f0-9685-ff5bb260df2e  (Balanced)`n" + (New-Setting $sleep 1800 600) + (New-Setting $lid 0 1)
            '/requests' = "DISPLAY:`nNone.`n`nSYSTEM:`nNone.`n`nPERFBOOST:`nNone.`n"
            '/waketimers' = 'There are no active wake timers in the system.'
            '/devicequery' = "HID-compliant mouse`n"; '/sleepstudy' = 'Saved.'
        }
    }
    AfterAll {
        $env:OS = $oldOS
        if ($hadRoot) { $global:RepoRoot = $oldRoot; $global:AuditLogPath = $oldAudit }
        else { Remove-Variable RepoRoot, AuditLogPath -Scope Global -ErrorAction SilentlyContinue }
        Remove-Variable SleepCall -Scope Global -ErrorAction SilentlyContinue
    }

    It 'finds nothing wrong on a healthy laptop' {
        $report = Get-Report
        $report | Should -Match '- No problems found\.'
        $report | Should -Not -Match 'Could not check'
        $report | Should -Match 'Sleep when idle: plugged in after 30 min, on battery after 10 min'
        $report | Should -Match 'Closing the lid: plugged in does nothing, on battery sleeps'
        $report | Should -Match '(?s)Wake timers set now\s+None.+HID-compliant mouse'
        $report | Should -Not -Match 'sleep study'
    }
    It 'only reads: powercfg is never asked to change anything' {
        $fake['/a'] = $modernStates
        $null = Get-Report
        $fake.Calls | ForEach-Object { ($_ -split ' ')[0] } | Should -BeIn '/a', '/qh', '/requests', '/waketimers', '/devicequery', '/sleepstudy'
    }
    It 'reports a PC with no sleep state, in any Windows language' {
        $fake['/a'] = "Die folgenden Standbyfunktionen sind auf diesem System nicht verfügbar:`n    Standby (S3)`n`tNicht unterstützt."
        Get-Report | Should -Match 'no sleep state available'
        $fake['/a'] = "Verfügbar:`n    Standby (S3)`n`nNicht verfügbar:`n    Standby (S1)`n`tNicht unterstützt."
        Get-Report | Should -Match '- No problems found\.'
    }
    It 'flags settings that stop sleep, and battery ones only on a laptop' {
        $fake['/qh'] = (New-Setting $sleep 0 0) + (New-Setting $lid 0 0)
        $report = Get-Report
        $report | Should -Match 'Plugged in, this PC is set never to sleep when idle\. Check'
        $report | Should -Match 'On battery, this PC is set never to sleep'
        $report | Should -Match 'Closing the lid on battery does nothing'
        $fake.Battery = $false
        $report = Get-Report
        $report | Should -Match 'Plugged in, this PC is set never to sleep'
        $report | Should -Not -Match 'on battery'
    }
    It 'uses the policy value over the power plan' {
        $fake.Registry = @{ "$sleep/ACSettingIndex" = 0 }
        $report = Get-Report
        $report | Should -Match 'Plugged in, this PC is set never to sleep when idle\. Your organization sets this'
        $report | Should -Match 'plugged in never, on battery after 10 min \(set by your organization\)'
    }
    It 'names what keeps the PC awake, once per app, and ignores performance requests' {
        $fake['/requests'] = @(
            'DISPLAY:', '[PROCESS] \Device\HarddiskVolume3\Program Files\Teams\ms-teams.exe', 'In a call', ''
            'SYSTEM:', '[DRIVER] Contoso Audio (HDAUDIO\FUNC_01&VEN_10EC\4&1)', 'An audio stream is currently in use.', '[PROCESS] \Device\HarddiskVolume3\Program Files\Teams\ms-teams.exe', ''
            'EXECUTION:', 'None.', '', 'PERFBOOST:', '[DRIVER] Contoso Boost', '') -join "`n"
        $report = Get-Report
        $report | Should -Match '- ms-teams\.exe is keeping the PC awake now \(In a call\)'
        $report | Should -Match '- Contoso Audio is keeping the PC awake now \(An audio stream is currently in use\)'
        $report | Should -Not -Match '- Contoso Boost is'
        [regex]::Matches($report, '- ms-teams\.exe is').Count | Should -Be 1
        $fake['/requests'] = "DISPLAY:`n[PROCESS] \Device\HarddiskVolume3\slides.exe`n`nSYSTEM:`nNone."
        Get-Report | Should -Match 'slides\.exe is keeping the screen on now\. Close'
    }
    It 'explains timer and network wakes, using the reason Windows gives' {
        Add-Event 'Kernel-Power' 42 9 @{ Reason = 7 } "The system is entering sleep.`r`n`r`nSleep Reason: System Idle"
        Add-Event 'Power-Troubleshooter' 1 6 @{ WakeSourceType = 6; WakeSourceText = 'Windows will execute a task'; WakeTimerOwner = '\Device\HarddiskVolume3\Windows\System32\svchost.exe' } "Returned.`r`n`r`nWake Source: Timer - Windows will execute a task"
        Add-Event 'Power-Troubleshooter' 1 3 @{ WakeSourceType = 5; WakeSourceText = 'Contoso Ethernet'; WakeTimerOwner = '' } "Returned.`r`n`r`nWake Source: Device -Contoso Ethernet"
        Add-Event 'Power-Troubleshooter' 1 2 @{ WakeSourceText = 'USB Host Controller'; WakeTimerOwner = '' } $null
        $fake.Tasks = @(
            [pscustomobject]@{ TaskPath = '\Backup\'; TaskName = 'Nightly'; State = 'Ready'; Settings = [pscustomobject]@{ WakeToRun = $true } }
            [pscustomobject]@{ TaskPath = '\Old\'; TaskName = 'Off'; State = 'Disabled'; Settings = [pscustomobject]@{ WakeToRun = $true } }
        )
        $report = Get-Report
        $report | Should -Match 'timer was involved in 1 wake\(s\), set by: svchost\.exe \(1\)'
        $report | Should -Match 'network adapter Contoso Ethernet woke the PC 1 time'
        $report | Should -Match 'Sleep  System Idle'
        $report | Should -Match 'Wake   Timer - Windows will execute a task \[timer set by svchost\.exe\]'
        $report | Should -Match 'Wake   reason not given'
        $report | Should -Match '\\Backup\\Nightly'
        $report | Should -Not -Match '\\Old\\Off'
    }
    It 'measures charge lost in Modern Standby and saves the sleep study' {
        $fake['/a'] = $modernStates
        Add-Event 'Kernel-Power' 506 20 @{ BatteryRemainingCapacityOnEnter = 45000 } "Entering Modern Standby`nReason: Lid."
        Add-Event 'Kernel-Power' 507 10 @{ BatteryRemainingCapacityOnExit = 20000; BatteryFullChargeCapacityOnExit = 50000 } "Exiting Modern Standby`nReason: Lid."
        # A light drain, a short sleep and one spent charging are not problems.
        Add-Event 'Kernel-Power' 506 9 @{ BatteryRemainingCapacityOnEnter = 45000 }
        Add-Event 'Kernel-Power' 507 5 @{ BatteryRemainingCapacityOnExit = 43000; BatteryFullChargeCapacityOnExit = 50000 }
        Add-Event 'Kernel-Power' 506 4.5 @{ BatteryRemainingCapacityOnEnter = 45000 }
        Add-Event 'Kernel-Power' 507 4.4 @{ BatteryRemainingCapacityOnExit = 30000; BatteryFullChargeCapacityOnExit = 50000 }
        Add-Event 'Kernel-Power' 506 4 @{ BatteryRemainingCapacityOnEnter = 20000 }
        Add-Event 'Kernel-Power' 507 2 @{ BatteryRemainingCapacityOnExit = 50000; BatteryFullChargeCapacityOnExit = 50000 }
        $report = Get-Report
        $report | Should -Match 'drained quickly while asleep 1 time\(s\)\. Worst: 50% in 10\.0 hours'
        $report | Should -Match '4\.0 hours, lost 4% \(1\.0% an hour\)'
        $report | Should -Match 'Wake   Lid \(Modern Standby\)'
        $study = @(Get-ChildItem (Join-Path $TestDrive 'kit') -Recurse -Filter 'SleepStudy_*_T1.html')
        $study.Count | Should -Be 1
        $report | Should -Match ([regex]::Escape($study[0].Name))
        $fake.Calls | Where-Object { $_ -like '/sleepstudy*' } | Should -Match '/duration 7$'
    }
    It 'reports a low battery and an app that asked for sleep' {
        Add-Event 'Kernel-Power' 524 5 @{ RemainingPercentage = 4 }
        Add-Event 'Kernel-Power' 187 5 @{ ApiCallerName = '\Device\HarddiskVolume3\Apps\saver.exe' }
        $report = Get-Report
        $report | Should -Match 'acted on a low battery 1 time\(s\).+ at 4%'
        $report | Should -Match 'Sleep requested by saver\.exe'
    }
    It 'spots a long uptime hidden by Fast Startup, but not a PC that was left on' {
        $fake.LastBoot = $now.AddDays(-19)
        Get-Report | Should -Match '- No problems found\.'
        Add-Event 'Kernel-Boot' 27 30 @{ BootType = '0x1' }
        $report = Get-Report
        $report | Should -Match 'has not fully restarted for 19 days'
        $report | Should -Match 'Fast Startup, after Shut down'
        $fake.LastBoot = $now.AddDays(-2)
        Get-Report | Should -Match '- No problems found\.'
    }
    It 'names what slowed shutdown and ignores impossible durations' {
        Add-Event 'Diagnostics-Performance' 200 8 @{ ShutdownTime = 596374703 }
        Get-Report | Should -Match '- No problems found\.'
        Add-Event 'Diagnostics-Performance' 200 5 @{ ShutdownTime = 95000 }
        Add-Event 'Diagnostics-Performance' 203 5 @{ Name = 'ContosoSvc'; FriendlyName = ''; TotalTime = 70000 }
        Add-Event 'Diagnostics-Performance' 201 5 @{ Name = 'app.exe'; FriendlyName = 'Contoso App'; TotalTime = 9000 }
        $report = Get-Report
        $report | Should -Match '1 shutdown\(s\) took a minute or more, up to 95 seconds\. Longest delay: ContosoSvc'
        $report | Should -Match 'ContosoSvc \(service\): 1 time\(s\), up to 70 seconds'
        $report | Should -Match 'Contoso App \(app\)'
    }
    It 'says what needs elevation, and does not run those checks' {
        $fake.Elevated = $false; $fake['/a'] = $modernStates
        $report = Get-Report
        $report | Should -Match 'No problems found in the checks that finished'
        foreach ($item in 'What is keeping the PC awake now', 'Some scheduled tasks', 'Slow shutdowns', 'Sleep study') { $report | Should -Match "- $item.*elevated PowerShell" }
        $fake.Calls | Should -Not -Match '^/(requests|waketimers|sleepstudy)'
    }
    It 'says what it could not check, and never calls a failed check clean' {
        $fake.Broken = @('/a', '/qh', '/waketimers', '/devicequery', 'Tasks', 'Adapters', 'Win32_Battery', 'Win32_OperatingSystem',
            'Microsoft-Windows-Kernel-Power', 'Microsoft-Windows-Power-Troubleshooter', 'Microsoft-Windows-Kernel-Boot', 'Microsoft-Windows-Diagnostics-Performance')
        $fake.Refuse = '/requests'
        $report = Get-Report
        $report | Should -Match 'No problems found in the checks that finished'
        $report | Should -Match 'What is keeping the PC awake: powercfg /requests failed\. Access denied'
        foreach ($item in 'Sleep states', 'Battery', 'Power settings', 'Wake timers', 'Scheduled tasks', 'Devices allowed to wake the PC',
            'Sleep history', 'Wake history', 'Wakes by a network adapter', 'Startup types', 'Last full restart', 'Slow shutdowns') { $report | Should -Match "- ${item}: .+ is broken" }
    }
    It 'limits the period and says when older events were not read' {
        Add-Event 'Kernel-Power' 524 30 @{ RemainingPercentage = 4 }
        Get-Report @{ Hours = 24 } | Should -Match '- No problems found\.'
        foreach ($i in 1..500) { Add-Event 'Kernel-Power' 42 1 }
        Get-Report | Should -Match 'Sleep history: only the newest 500 events'
    }
    It 'runs from the menu with its ticket ID and a 7-day default' {
        $menuKit = Join-Path $TestDrive 'menu/scripts'
        $null = New-Item $menuKit -ItemType Directory -Force
        Copy-Item (Join-Path $scripts 'Invoke-HelpdeskToolkit.ps1'), (Join-Path $scripts 'Common.ps1') $menuKit
        'param($TicketId, $Hours) $global:SleepCall = "$TicketId/$Hours"' | Set-Content (Join-Path $menuKit 'Test-SleepAndPower.ps1')
        function Read-Host { '' }
        function Pause {}
        & (Join-Path $menuKit 'Invoke-HelpdeskToolkit.ps1') -Option '54' -TicketId INC9 6>$null
        $global:SleepCall | Should -Be 'INC9/168'
    }
}
