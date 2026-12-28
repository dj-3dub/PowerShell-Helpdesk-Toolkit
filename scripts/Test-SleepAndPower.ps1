<#
.SYNOPSIS
    Shows why a PC won't sleep, wakes by itself, loses charge while asleep or shuts down slowly. Read-only.
.DESCRIPTION
    Reads the sleep settings, what is keeping the PC awake now, wake timers and the recent sleep,
    wake and shutdown history. Elevate for the full report. On PCs with Modern Standby, an elevated
    run also saves Windows' own sleep study next to the report. It doesn't change a setting.
.EXAMPLE
    .\Test-SleepAndPower.ps1 -TicketId INC123 -Hours 336
#>
[CmdletBinding()]
param(
    [ValidatePattern('\A[A-Za-z0-9_-]{1,64}\z')][string]$TicketId,
    [ValidateRange(1, 8760)][int]$Hours = 168
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Common.ps1')

$start = (Get-Date).AddHours(-$Hours)
$elevated = Test-HelpdeskElevated
$eventLimit = 500
$findings = [Collections.Generic.List[string]]::new()
$skipped = [Collections.Generic.List[string]]::new()
$details = [Collections.Generic.List[string]]::new()

function Get-PowerCfg([string[]]$Arguments) {
    $global:LASTEXITCODE = 0
    $output = @(Invoke-HelpdeskCommand powercfg.exe $Arguments)
    if ($global:LASTEXITCODE -ne 0) { throw "powercfg $($Arguments[0]) failed. $(($output -join ' ').Trim())" }
    $output
}
function Add-Detail([string]$Heading, [string[]]$Rows) {
    if ($details.Count) { $details.Add('') }
    $details.Add($Heading)
    if ($Rows) { foreach ($row in $Rows) { $details.Add("  $row") } } else { $details.Add('  None') }
}
function Get-PowerEvent([string]$Label, [string]$Log, [string]$Provider, [int[]]$Id) {
    # Returns each event's named data, because the position of a field differs between Windows versions.
    try {
        $records = @(Get-HelpdeskEvent @{ LogName = $Log; ProviderName = $Provider; Id = $Id; StartTime = $start } -MaxEvents $eventLimit)
        if ($records.Count -ge $eventLimit) { $skipped.Add("${Label}: only the newest $eventLimit events were read. Use a shorter period to see everything in it.") }
        foreach ($record in $records) {
            $data = @{}
            foreach ($node in ([xml]$record.ToXml()).SelectNodes("//*[local-name()='EventData']/*[local-name()='Data']")) { $data[$node.GetAttribute('Name')] = $node.InnerText.Trim() }
            # Windows' own wording for the reason is the end of the message, in the PC's language.
            $line = @("$($record.Message)" -split '\r?\n' | Where-Object { $_.Trim() }) | Select-Object -Last 1
            $reason = if ("$line" -match ':\s*(.+?)\.?\s*$') { $Matches[1] } else { 'reason not given' }
            [pscustomobject]@{ Id = $record.Id; Time = $record.TimeCreated; Data = $data; Reason = $reason }
        }
    } catch {
        $skipped.Add("${Label}: $($_.Exception.Message)")
    }
}
function Get-Number($Record, [string]$Name) {
    $value = 0.0
    if ([double]::TryParse("$($Record.Data[$Name])", [ref]$value)) { $value } else { 0.0 }
}
function Format-Idle($Seconds) { if ($null -eq $Seconds) { 'not reported' } elseif ($Seconds -eq 0) { 'never' } else { "after $([Math]::Round($Seconds / 60, 1)) min" } }
function Format-Choice($Value, [string[]]$Names) { if ($null -eq $Value) { 'not reported' } elseif ($Value -lt $Names.Count) { $Names[$Value] } else { "setting $Value" } }

# --- Sleep states ---
$modern = $false
try {
    # A heading, then indented entries. Only entries that are not available have a reason, on a line
    # that starts with a tab. This works in every Windows language.
    $sections = [Collections.Generic.List[object]]::new()
    foreach ($line in Get-PowerCfg '/a') {
        if (-not $line.Trim()) { continue }
        if ($line -match '^\S') { $sections.Add(@{ Entries = [Collections.Generic.List[string]]::new(); Reasons = $false }) }
        elseif ($sections.Count) {
            if ($line -match '^\t') { $sections[-1].Reasons = $true } else { $sections[-1].Entries.Add($line.Trim()) }
        }
    }
    if (-not $sections.Count) { throw 'powercfg returned nothing.' }
    $states = @(if (-not $sections[0].Reasons) { $sections[0].Entries })
    Add-Detail 'Sleep states this PC can use' $states
    $modern = [bool]($states -match '\(S0\b')
    if (-not ($states -match '\(S[0-3]\b')) { $findings.Add('This PC has no sleep state available. That is normal for a virtual machine. On a physical PC, check the graphics and chipset drivers, then the firmware settings.') }
} catch {
    $skipped.Add("Sleep states: $($_.Exception.Message)")
}

$hasBattery = $false
try { $hasBattery = @(Get-CimInstance -ClassName Win32_Battery -ErrorAction Stop).Count -gt 0 }
catch { $skipped.Add("Battery: $($_.Exception.Message)") }

# --- Settings ---
try {
    $plan = @{}
    $current = $null
    # Setting names are translated, but the GUIDs and hexadecimal values are not. The last two values are plugged in, then battery.
    foreach ($line in Get-PowerCfg '/qh', 'SCHEME_CURRENT') {
        if ($line -match '([0-9a-fA-F]{8}(?:-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12})') { $current = $Matches[1]; $plan[$current] = @() }
        elseif ($current -and $line -match '0x([0-9a-fA-F]{8})\s*$') { $plan[$current] += [Convert]::ToInt64($Matches[1], 16) }
    }
    $actions = 'does nothing', 'sleeps', 'hibernates', 'shuts down', 'turns off the display'
    $rows = foreach ($setting in @(
        @{ Key = 'Display'; Label = 'Turn off the display'; Guid = '3c0bc021-c8a8-4e07-a973-6b14cbcb2b7e'; Idle = $true }
        @{ Key = 'Sleep'; Label = 'Sleep when idle'; Guid = '29f6c1db-86da-48c5-9fdb-f2b67b1f44da'; Idle = $true }
        @{ Key = 'Hibernate'; Label = 'Hibernate'; Guid = '9d7815a6-7ee4-497e-8888-515a05f02364'; Idle = $true }
        @{ Key = 'Lid'; Label = 'Closing the lid'; Guid = '5ca83367-6e45-459f-a27b-476b1d01c936'; Names = $actions }
        @{ Key = 'Button'; Label = 'Pressing the power button'; Guid = '7648efa3-dd9c-4e3e-b566-50f929386280'; Names = $actions }
        @{ Key = 'Timers'; Label = 'Wake timers'; Guid = 'bd3b718a-0680-4d9d-8ab2-e1d2b4ac806d'; Names = @('off', 'on', 'important ones only') }
    )) {
        $values = @($plan[$setting.Guid] | Where-Object { $null -ne $_ })
        $ac = $null; $dc = $null
        if ($values.Count -ge 2) { $ac = $values[-2]; $dc = $values[-1] }
        # Group Policy and Intune win over the power plan.
        $policy = "HKLM:\SOFTWARE\Policies\Microsoft\Power\PowerSettings\$($setting.Guid)"
        $policyAc = Get-HelpdeskRegistryValue $policy 'ACSettingIndex'
        $policyDc = Get-HelpdeskRegistryValue $policy 'DCSettingIndex'
        if ($null -ne $policyAc) { $ac = $policyAc }
        if ($null -ne $policyDc) { $dc = $policyDc }
        $managed = $null -ne $policyAc -or $null -ne $policyDc
        if ($null -eq $ac -and $null -eq $dc) { continue }
        $show = if ($setting.ContainsKey('Idle')) { { param($Value) Format-Idle $Value } } else { { param($Value) Format-Choice $Value $setting.Names } }
        "$($setting.Label): plugged in $(& $show $ac)$(if ($hasBattery) { ", on battery $(& $show $dc)" })$(if ($managed) { ' (set by your organization)' })"

        $by = if ($managed) { ' Your organization sets this.' } else { ' Check whether that is intended.' }
        if ($setting.Key -eq 'Sleep') {
            if ($hasBattery -and $dc -eq 0) { $findings.Add("On battery, this PC is set never to sleep when idle.$by") }
            if ($ac -eq 0) { $findings.Add("Plugged in, this PC is set never to sleep when idle.$by") }
        }
        if ($setting.Key -eq 'Lid' -and $hasBattery -and $dc -eq 0) { $findings.Add("Closing the lid on battery does nothing, so the PC stays on in a bag. It can overheat and run flat.$by") }
    }
    if (-not $rows) { throw 'powercfg did not list the settings.' }
    Add-Detail 'Power settings that apply now' $rows
} catch {
    $skipped.Add("Power settings: $($_.Exception.Message)")
}

# --- Awake now ---
if ($elevated) {
    try {
        $section = ''
        $requests = [Collections.Generic.List[object]]::new()
        foreach ($line in Get-PowerCfg '/requests') {
            if ($line -match '^([A-Z]+):\s*$') { $section = $Matches[1] }
            elseif ($line -match '^\[[^\]]+\]\s*(.+?)\s*$') {
                $name = $Matches[1]
                # Processes are shown with a full device path, and drivers with a hardware ID in brackets.
                $short = if ($name -match '^\\Device\\.*\\([^\\]+)$') { $Matches[1] } else { $name -replace '\s+\([^()]*\\[^()]*\)$' }
                $requests.Add([pscustomobject]@{ Section = $section; Name = $short; Line = $line.Trim(); Why = '' })
            } elseif ($line.Trim() -and $requests.Count -and $requests[-1].Section -eq $section -and -not $requests[-1].Why) { $requests[-1].Why = $line.Trim() }
        }
        if (-not $section) { throw 'powercfg returned a list this tool does not recognize.' }
        Add-Detail 'Asking Windows to stay awake at the time of this report' @($requests | ForEach-Object { "$($_.Section): $($_.Line)$(if ($_.Why) { " - $($_.Why)" })" })
        foreach ($group in $requests | Where-Object { $_.Section -in 'SYSTEM', 'AWAYMODE', 'EXECUTION', 'DISPLAY' } | Group-Object Name) {
            $why = @($group.Group | Where-Object Why | ForEach-Object { $_.Why }) | Select-Object -First 1
            $what = if (@($group.Group | Where-Object Section -NE 'DISPLAY').Count) { 'is keeping the PC awake now' } else { 'is keeping the screen on now' }
            $findings.Add("$($group.Name) $what$(if ($why) { " ($($why.TrimEnd('.')))" }). Close it or stop what it is doing, then test sleep again.")
        }
    } catch {
        $skipped.Add("What is keeping the PC awake: $($_.Exception.Message)")
    }
    try {
        # Each timer starts with its owner in square brackets. With none set, there is only a sentence.
        $timers = @(Get-PowerCfg '/waketimers' | Where-Object { $_.Trim() } | ForEach-Object { $_.Trim() })
        Add-Detail 'Wake timers set now' @(if ($timers -match '\[[^\]]+\]') { $timers })
    } catch {
        $skipped.Add("Wake timers: $($_.Exception.Message)")
    }
} else {
    $skipped.Add('What is keeping the PC awake now, and wake timers: these need an elevated PowerShell.')
}
try {
    Add-Detail 'Scheduled tasks allowed to wake the PC (first 20)' @(Get-ScheduledTask -ErrorAction Stop |
        Where-Object { $_.Settings.WakeToRun -and "$($_.State)" -ne 'Disabled' } | Select-Object -First 20 | ForEach-Object { "$($_.TaskPath)$($_.TaskName)" })
    if (-not $elevated) { $skipped.Add('Some scheduled tasks: Windows lists all of them only in an elevated PowerShell.') }
} catch {
    $skipped.Add("Scheduled tasks: $($_.Exception.Message)")
}
try {
    Add-Detail 'Devices allowed to wake the PC' @(Get-PowerCfg '/devicequery', 'wake_armed' | Where-Object { $_.Trim() } | ForEach-Object { $_.Trim() })
} catch {
    $skipped.Add("Devices allowed to wake the PC: $($_.Exception.Message)")
}

# --- Sleep and wake history ---
$kernel = @(Get-PowerEvent 'Sleep history' 'System' 'Microsoft-Windows-Kernel-Power' @(42, 187, 506, 507, 524) | Sort-Object Time)
$wakes = @(Get-PowerEvent 'Wake history' 'System' 'Microsoft-Windows-Power-Troubleshooter' 1)
$history = @(
    foreach ($item in $kernel) {
        switch ($item.Id) {
            42 { [pscustomobject]@{ Time = $item.Time; Text = "Sleep  $($item.Reason)" } }
            187 { [pscustomobject]@{ Time = $item.Time; Text = "Sleep requested by $("$($item.Data['ApiCallerName'])" -replace '^.*\\')" } }
            506 { [pscustomobject]@{ Time = $item.Time; Text = "Sleep  $($item.Reason) (Modern Standby)" } }
            507 { [pscustomobject]@{ Time = $item.Time; Text = "Wake   $($item.Reason) (Modern Standby)" } }
        }
    }
    foreach ($item in $wakes) {
        $owner = "$($item.Data['WakeTimerOwner'])" -replace '^.*\\'
        [pscustomobject]@{ Time = $item.Time; Text = "Wake   $($item.Reason)$(if ($owner) { " [timer set by $owner]" })" }
    }
)
Add-Detail "Sleep and wake history since $($start.ToString('yyyy-MM-dd HH:mm')) (newest 30)" @($history | Sort-Object Time -Descending | Select-Object -First 30 |
    ForEach-Object { '{0:yyyy-MM-dd HH:mm}  {1}' -f $_.Time, $_.Text })

$timed = @($wakes | Where-Object { $_.Data['WakeTimerOwner'] })
if ($timed.Count) {
    $owners = @($timed | ForEach-Object { $_.Data['WakeTimerOwner'] -replace '^.*\\' } | Group-Object | Sort-Object Count -Descending | Select-Object -First 3 | ForEach-Object { "$($_.Name) ($($_.Count))" }) -join ', '
    $findings.Add("A timer was involved in $($timed.Count) wake(s), set by: $owners. Check the history and the scheduled tasks below. Turning wake timers off in the power plan stops this, but can delay updates and backups.")
}
try {
    $adapters = @(Get-NetAdapter -ErrorAction Stop | ForEach-Object { $_.InterfaceDescription })
    foreach ($group in $wakes | Where-Object { $_.Data['WakeSourceText'] -and $_.Data['WakeSourceText'] -in $adapters } | Group-Object { $_.Data['WakeSourceText'] }) {
        $findings.Add("The network adapter $($group.Name) woke the PC $($group.Count) time(s). Ask whether Wake-on-LAN is used here before turning off 'Allow this device to wake the computer' in Device Manager.")
    }
} catch {
    $skipped.Add("Wakes by a network adapter: $($_.Exception.Message)")
}

# --- Charge lost while asleep ---
$drains = @(
    $entry = $null
    foreach ($item in $kernel | Where-Object { $_.Id -in 506, 507 }) {
        if ($item.Id -eq 506) { $entry = $item; continue }
        if (-not $entry) { continue }
        $asleep = ($item.Time - $entry.Time).TotalHours
        $before = Get-Number $entry 'BatteryRemainingCapacityOnEnter'
        $after = Get-Number $item 'BatteryRemainingCapacityOnExit'
        $full = Get-Number $item 'BatteryFullChargeCapacityOnExit'
        # Shorter periods are too noisy to judge. Older versions of Windows don't record capacity.
        if ($asleep -ge 1 -and $full -gt 0 -and $after -gt 0 -and $before -gt $after) {
            $lost = 100 * ($before - $after) / $full
            [pscustomobject]@{ Time = $entry.Time; Hours = $asleep; Lost = $lost; Rate = $lost / $asleep }
        }
        $entry = $null
    }
)
if ($modern -or $drains.Count) {
    Add-Detail 'Charge lost while asleep, for periods of an hour or more (worst 10)' @($drains | Sort-Object Rate -Descending | Select-Object -First 10 |
        ForEach-Object { '{0:yyyy-MM-dd HH:mm}  {1:N1} hours, lost {2:N0}% ({3:N1}% an hour)' -f $_.Time, $_.Hours, $_.Lost, $_.Rate })
}
$heavy = @($drains | Where-Object { $_.Rate -ge 3 } | Sort-Object Rate -Descending)
if ($heavy.Count) {
    $findings.Add(('The battery drained quickly while asleep {0} time(s). Worst: {1:N0}% in {2:N1} hours. Update the firmware, network and graphics drivers, and check the sleep study for what was active.' -f $heavy.Count, $heavy[0].Lost, $heavy[0].Hours))
}
$low = @($kernel | Where-Object Id -EQ 524)
if ($low.Count) { $findings.Add("Windows acted on a low battery $($low.Count) time(s), last on $($low[-1].Time.ToString('yyyy-MM-dd HH:mm')) at $(Get-Number $low[-1] 'RemainingPercentage')%. If the PC seemed to turn itself off, this may be why. Option 44 checks battery wear.") }

# --- Shutdown and startup ---
$boots = @(Get-PowerEvent 'Startup types' 'System' 'Microsoft-Windows-Kernel-Boot' 27 | Sort-Object Time -Descending)
$bootNames = 'full start', 'Fast Startup, after Shut down', 'resumed from hibernation'
Add-Detail 'Starts (newest 10)' @($boots | Select-Object -First 10 | ForEach-Object {
    # Written as a number or as 0x1, depending on the Windows version.
    '{0:yyyy-MM-dd HH:mm}  {1}' -f $_.Time, (Format-Choice ([int]$_.Data['BootType']) $bootNames)
})
try {
    $fullStart = (Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop).LastBootUpTime
    $days = [int][Math]::Floor(((Get-Date) - $fullStart).TotalDays)
    $fast = @($boots | Where-Object { [int]$_.Data['BootType'] -eq 1 -and $_.Time -gt $fullStart })
    $details.Add("  Last full restart: $($fullStart.ToString('yyyy-MM-dd HH:mm')), $days day(s) ago")
    if ($fast.Count -and $days -ge 7) { $findings.Add("The PC was shut down and started again, but Windows has not fully restarted for $days days. Fast Startup keeps part of Windows running through a shutdown. Ask the user to choose Restart instead.") }
} catch {
    $skipped.Add("Last full restart: $($_.Exception.Message)")
}
if ($elevated) {
    $performance = @(Get-PowerEvent 'Slow shutdowns' 'Microsoft-Windows-Diagnostics-Performance/Operational' 'Microsoft-Windows-Diagnostics-Performance' @(200, 201, 202, 203))
    # Windows sometimes logs an impossible duration of several days, so ignore anything over an hour.
    $slow = @($performance | Where-Object { $_.Id -eq 200 -and (Get-Number $_ 'ShutdownTime') -ge 60000 -and (Get-Number $_ 'ShutdownTime') -le 3600000 } |
        Sort-Object { Get-Number $_ 'ShutdownTime' } -Descending)
    $causes = @($performance | Where-Object { $_.Id -ne 200 } | ForEach-Object {
        [pscustomobject]@{
            Name = if ($_.Data['FriendlyName']) { $_.Data['FriendlyName'] } else { $_.Data['Name'] }
            Kind = @{ 201 = 'app'; 202 = 'device'; 203 = 'service' }[[int]$_.Id]; Seconds = (Get-Number $_ 'TotalTime') / 1000
        }
    } | Where-Object { $_.Seconds -le 3600 } | Group-Object Name, Kind | ForEach-Object {
        [pscustomobject]@{ Name = $_.Group[0].Name; Kind = $_.Group[0].Kind; Count = $_.Count; Seconds = ($_.Group | Measure-Object Seconds -Maximum).Maximum }
    } | Sort-Object Seconds -Descending)
    Add-Detail 'What delayed shutdown (worst 10)' @($causes | Select-Object -First 10 | ForEach-Object { '{0} ({1}): {2} time(s), up to {3:N0} seconds' -f $_.Name, $_.Kind, $_.Count, $_.Seconds })
    if ($slow.Count) {
        $findings.Add(('{0} shutdown(s) took a minute or more, up to {1:N0} seconds.{2}' -f $slow.Count, ((Get-Number $slow[0] 'ShutdownTime') / 1000),
            $(if ($causes.Count) { " Longest delay: $($causes[0].Name)." } else { ' Windows did not record a cause.' })))
    }
} else {
    $skipped.Add('Slow shutdowns: this needs an elevated PowerShell.')
}

# --- Sleep study ---
if ($modern -and $elevated) {
    try {
        $directory = Get-HelpdeskLogDirectory
        $null = New-Item -Path $directory -ItemType Directory -Force
        $study = Join-Path $directory ('SleepStudy_{0}_{1}{2}.html' -f [Environment]::MachineName, (Get-Date -Format 'yyyyMMdd-HHmmss'), $(if ($TicketId) { "_$TicketId" }))
        # powercfg accepts up to 28 days.
        $output = Get-PowerCfg '/sleepstudy', '/output', $study, '/duration', "$([Math]::Min(28, [Math]::Ceiling($Hours / 24)))"
        if (-not (Test-Path -LiteralPath $study)) { throw "powercfg did not create it. $output" }
        Add-Detail 'Sleep study from Windows (open in a browser)' $study
    } catch {
        $skipped.Add("Sleep study: $($_.Exception.Message)")
    }
} elseif ($modern) {
    $skipped.Add('Sleep study: this needs an elevated PowerShell.')
}

Write-HelpdeskReport -Name 'SleepPower' -Title 'Sleep, wake and shutdown' -TicketId $TicketId -Finding $findings -Skipped $skipped -Detail $details
