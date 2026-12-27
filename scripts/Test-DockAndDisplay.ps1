<#
.SYNOPSIS
    Checks docks, monitors and USB devices for driver problems and recent disconnects. Read-only.
.EXAMPLE
    .\Test-DockAndDisplay.ps1 -TicketId INC123 -Hours 24
#>
[CmdletBinding()]
param(
    [ValidatePattern('\A[A-Za-z0-9_-]{1,64}\z')][string]$TicketId,
    [ValidateRange(1, 8760)][int]$Hours = 24
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Common.ps1')

$start = (Get-Date).AddHours(-$Hours)
$findings = [Collections.Generic.List[string]]::new()
$skipped = [Collections.Generic.List[string]]::new()
$details = [Collections.Generic.List[string]]::new()
$connections = @{
    '0' = 'VGA'; '4' = 'DVI'; '5' = 'HDMI'; '6' = 'built in'; '10' = 'DisplayPort or USB-C'; '11' = 'built in'
    '15' = 'Miracast (wireless)'; '16' = 'USB graphics (for example DisplayLink)'; '17' = 'virtual'
    '2147483648' = 'built in'; '-2147483648' = 'built in'
}

# --- Displays ---
try {
    $links = @{}
    foreach ($link in Get-CimInstance -Namespace 'root\wmi' -ClassName WmiMonitorConnectionParams -ErrorAction Stop) { $links[$link.InstanceName] = "$($link.VideoOutputTechnology)" }
    $monitors = @(Get-CimInstance -Namespace 'root\wmi' -ClassName WmiMonitorID -ErrorAction Stop | Where-Object { $_.Active })
    $external = 0
    $details.Add('Connected displays')
    foreach ($monitor in $monitors) {
        $name = -join ($monitor.UserFriendlyName | Where-Object { $_ } | ForEach-Object { [char]$_ })
        $type = if ($links.ContainsKey($monitor.InstanceName)) { $links[$monitor.InstanceName] } else { '' }
        $connection = if ($connections.ContainsKey($type)) { $connections[$type] } else { "connection type $type" }
        if ($connection -ne 'built in') { $external++ }
        if (-not $name) { $name = if ($connection -eq 'built in') { 'Laptop screen' } else { 'Unnamed display' } }
        $details.Add("  $name - $connection")
    }
    if (-not $monitors.Count) { $details.Add('  None reported') }
    if (-not $external) { $findings.Add('Windows sees no external display. If one should be connected, check its power, input and cable, then try it without the dock.') }
} catch {
    $skipped.Add("Connected displays: $($_.Exception.Message)")
}
try {
    $details.Add('')
    $details.Add('Graphics adapters')
    foreach ($adapter in Get-CimInstance -ClassName Win32_VideoController -ErrorAction Stop) {
        $details.Add(('  {0}  driver {1}  dated {2:yyyy-MM-dd}' -f $adapter.Name, $adapter.DriverVersion, $adapter.DriverDate))
        if ($adapter.PNPDeviceID -like 'ROOT\BASICDISPLAY*' -or $adapter.Name -like 'Microsoft Basic Display*') {
            $findings.Add('Windows is using its basic display driver. Install the graphics driver from the PC manufacturer to get extra screens back.')
        }
    }
} catch {
    $skipped.Add("Graphics adapters: $($_.Exception.Message)")
}

# --- Devices with problems, and docks ---
$names = @{}
try {
    $devices = @(Get-CimInstance -ClassName Win32_PnPEntity -ErrorAction Stop)
    foreach ($device in $devices) { if ($device.PNPDeviceID) { $names[$device.PNPDeviceID] = $device.Name } }
    $faults = @($devices | Where-Object { $null -ne $_.ConfigManagerErrorCode -and $_.ConfigManagerErrorCode -notin 0, 45 })
    # Someone may have disabled a device on purpose, so list those without calling them faults.
    foreach ($device in $faults | Where-Object { $_.ConfigManagerErrorCode -ne 22 }) {
        $findings.Add("$(if ($device.Name) { $device.Name } else { $device.PNPDeviceID }) $(Get-DeviceProblemText $device.ConfigManagerErrorCode).")
    }
    $details.Add('')
    $details.Add('Disabled devices')
    $disabled = @($faults | Where-Object { $_.ConfigManagerErrorCode -eq 22 })
    foreach ($device in $disabled) { $details.Add("  $($device.Name)") }
    if (-not $disabled.Count) { $details.Add('  None') }
    $details.Add('')
    $details.Add('Docks, Thunderbolt and USB graphics')
    $docks = @($devices | Where-Object { $_.Name -match '\bdock|thunderbolt|USB4|DisplayLink' } | Sort-Object Name -Unique)
    foreach ($device in $docks) { $details.Add("  $($device.Name)") }
    if (-not $docks.Count) { $details.Add('  None found by name. Some docks appear only as a USB hub.') }
} catch {
    $skipped.Add("Device problems: $($_.Exception.Message)")
}

# --- Recent disconnects: devices that are gone now, with the time Windows lost them ---
try {
    $gone = @(Get-PnpDevice -ErrorAction Stop | Where-Object { -not $_.Present -and $_.Class -in 'Monitor', 'USB', 'Net', 'AudioEndpoint', 'Camera' })
    $removed = @()
    if ($gone.Count) {
        $goneNames = @{}
        foreach ($device in $gone) { $goneNames[$device.InstanceId] = $device.FriendlyName }
        $removed = @(Get-PnpDeviceProperty -InstanceId @($goneNames.Keys) -KeyName 'DEVPKEY_Device_LastRemovalDate' -ErrorAction SilentlyContinue |
            Where-Object { $_.Data -is [datetime] -and $_.Data -ge $start } | Sort-Object Data -Descending)
    }
    $details.Add('')
    $details.Add("Disconnected in the last $Hours hours and still missing (newest 20)")
    foreach ($item in $removed | Select-Object -First 20) { $details.Add(('  {0:yyyy-MM-dd HH:mm}  {1}' -f $item.Data, $goneNames[$item.InstanceId])) }
    if (-not $removed.Count) { $details.Add('  None') }
    # A dock takes several devices with it at the same moment.
    $together = $removed | Group-Object { $_.Data.ToString('yyyy-MM-dd HH:mm') } | Sort-Object Count -Descending | Select-Object -First 1
    if ($together -and $together.Count -ge 3) {
        $findings.Add("$($together.Count) devices disconnected together at $($together.Name) and have not come back. If nobody unplugged a dock then, check its power, cable and firmware.")
    }
} catch {
    $skipped.Add("Recent disconnects: $($_.Exception.Message)")
}
try {
    $failed = @(Get-HelpdeskEvent @{ LogName = 'Microsoft-Windows-Kernel-PnP/Configuration'; Id = 411; StartTime = $start })
    if ($failed.Count) {
        $details.Add('')
        $details.Add("Devices that failed to start in the last $Hours hours")
        foreach ($group in $failed | Group-Object { Get-HelpdeskEventValue $_ 0 } | Sort-Object Count -Descending | Select-Object -First 15) {
            $label = if ($names.ContainsKey($group.Name) -and $names[$group.Name]) { $names[$group.Name] } else { $group.Name }
            $details.Add(('{0,4} x  {1}' -f $group.Count, $label))
            if ($group.Count -ge 3) { $findings.Add("$label failed to start $($group.Count) times. Try another port, then update its driver.") }
        }
    }
} catch {
    $skipped.Add("Device start failures: $($_.Exception.Message)")
}

Write-HelpdeskReport -Name 'DockDisplay' -Title 'Dock, monitor and USB check' -TicketId $TicketId -Finding $findings -Skipped $skipped -Detail $details
