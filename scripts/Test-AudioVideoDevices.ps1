<#
.SYNOPSIS
    Checks cameras, microphones, headsets and the Windows privacy settings that block them. Read-only.
.DESCRIPTION
    Privacy settings belong to the signed-in user, so run it in the affected user's session.
.EXAMPLE
    .\Test-AudioVideoDevices.ps1 -TicketId INC123
#>
[CmdletBinding()]
param([ValidatePattern('\A[A-Za-z0-9_-]{1,64}\z')][string]$TicketId)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Common.ps1')

$findings = [Collections.Generic.List[string]]::new()
$skipped = [Collections.Generic.List[string]]::new()
$details = [Collections.Generic.List[string]]::new()

$running = Get-CurrentAccountName
$desktop = Get-SessionDesktopUser
$details.Add("Running as: $running")
if (-not $desktop -or $running -ne $desktop) {
    $skipped.Add("The affected user's privacy settings: this ran as $running, and the signed-in desktop user is $(if ($desktop) { $desktop } else { 'unknown' }). Run it again in their own session.")
}
if ("$env:SESSIONNAME" -match '^(RDP|ICA)-') {
    $findings.Add('This is a remote session. The microphone and camera come from the PC the user is sitting at, so check that PC and its redirection settings too.')
}

# --- Devices ---
try {
    $devices = @(Get-CimInstance -ClassName Win32_PnPEntity -ErrorAction Stop | Where-Object { $_.PNPClass -in 'Camera', 'Image', 'MEDIA', 'AudioEndpoint', 'Bluetooth' })
    foreach ($device in $devices | Where-Object { $_.ConfigManagerErrorCode -notin 0, 45 -and $null -ne $_.ConfigManagerErrorCode }) {
        $findings.Add("$($device.Name) $(Get-DeviceProblemText $device.ConfigManagerErrorCode).")
    }
    $cameras = @($devices | Where-Object { $_.PNPClass -in 'Camera', 'Image' })
    # Older webcams use the Image class, which they share with scanners.
    if (-not $cameras.Count) {
        $findings.Add('Windows sees no camera. Check a laptop camera shutter or function key, the USB cable, and whether firmware has turned it off.')
    }
    $details.Add('')
    $details.Add('Cameras and imaging devices')
    foreach ($device in $cameras) { $details.Add("  $($device.Name)") }
    if (-not $cameras.Count) { $details.Add('  None') }
    $details.Add('')
    $details.Add('Sound devices')
    foreach ($device in $devices | Where-Object { $_.PNPClass -eq 'MEDIA' }) { $details.Add("  $($device.Name)") }
} catch {
    $skipped.Add("Cameras and sound devices: $($_.Exception.Message)")
}

# --- Microphones and speakers, including ones turned off in Sound settings ---
$audioRoot = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\MMDevices\Audio'
foreach ($kind in @(@{ Key = 'Capture'; Label = 'microphone' }, @{ Key = 'Render'; Label = 'speaker or headphone' })) {
    try {
        $active = 0
        $off = @()
        $rows = foreach ($id in Get-HelpdeskRegistrySubkey "$audioRoot\$($kind.Key)") {
            $path = "$audioRoot\$($kind.Key)\$id"
            $state = [long](Get-HelpdeskRegistryValue $path 'DeviceState') -band 0xF
            if ($state -eq 4) { continue }   # Not present: hardware used in the past
            $name = '{0} ({1})' -f (Get-HelpdeskRegistryValue "$path\Properties" '{a45c254e-df1c-4efd-8020-67d146a850e0},2'),
                (Get-HelpdeskRegistryValue "$path\Properties" '{b3f8fa53-0004-438e-9003-51a46e139bfc},6')
            $word = switch ($state) { 1 { $active++; 'Ready' } 2 { $off += $name; 'Disabled' } 8 { 'Unplugged' } default { "State $state" } }
            '  {0,-10} {1}' -f $word, $name
        }
        if (-not $active) {
            $findings.Add("No $($kind.Label) is ready.$(if ($off) { " Disabled in Sound settings: $($off -join ', ')." })")
        } elseif ($off) {
            $details.Add('')
            $details.Add("Disabled $($kind.Label)s can be turned back on in Sound settings.")
        }
        $details.Add('')
        $details.Add("Each $($kind.Label)")
        if ($rows) { foreach ($row in $rows) { $details.Add($row) } } else { $details.Add('  None') }
    } catch {
        $skipped.Add("The $($kind.Label) list: $($_.Exception.Message)")
    }
}

# --- Privacy settings ---
$store = 'SOFTWARE\Microsoft\Windows\CurrentVersion\CapabilityAccessManager\ConsentStore'
foreach ($kind in @(@{ Key = 'webcam'; Label = 'Camera'; Policy = 'LetAppsAccessCamera' }, @{ Key = 'microphone'; Label = 'Microphone'; Policy = 'LetAppsAccessMicrophone' })) {
    try {
        $details.Add('')
        $details.Add("$($kind.Label) privacy")
        if ((Get-HelpdeskRegistryValue 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\AppPrivacy' $kind.Policy) -eq 2) {
            $findings.Add("$($kind.Label) access is blocked for Store apps by your organization's policy ($($kind.Policy)).")
        }
        foreach ($level in @(
            @{ Path = "HKLM:\$store\$($kind.Key)"; Text = 'for this device' }
            @{ Path = "HKCU:\$store\$($kind.Key)"; Text = 'for this user' }
            @{ Path = "HKCU:\$store\$($kind.Key)\NonPackaged"; Text = 'for desktop apps' }
        )) {
            $value = Get-HelpdeskRegistryValue $level.Path 'Value'
            $details.Add("  Access $($level.Text): $(if ($value) { $value } else { 'not set' })")
            if ($value -eq 'Deny') { $findings.Add("$($kind.Label) access is off $($level.Text). Turn it on in Settings > Privacy & security > $($kind.Label).") }
        }
        foreach ($group in "HKCU:\$store\$($kind.Key)", "HKCU:\$store\$($kind.Key)\NonPackaged") {
            foreach ($app in Get-HelpdeskRegistrySubkey $group | Where-Object { $_ -ne 'NonPackaged' }) {
                $name = $app.Split('#')[-1]
                if ($group -notlike '*NonPackaged' -and (Get-HelpdeskRegistryValue "$group\$app" 'Value') -eq 'Deny') {
                    $details.Add("  Blocked app: $name")
                    if ($name -match 'Teams|Zoom|Webex|Slack') { $findings.Add("$($kind.Label) access is off for $name.") }
                }
                $started = Get-HelpdeskRegistryValue "$group\$app" 'LastUsedTimeStart'
                if ($started -and (Get-HelpdeskRegistryValue "$group\$app" 'LastUsedTimeStop') -eq 0) {
                    $details.Add("  In use now, according to Windows: $name")
                    if ($kind.Key -eq 'webcam') { $findings.Add("$name appears to be using the camera now. Close it if another app cannot open the camera.") }
                }
            }
        }
    } catch {
        $skipped.Add("$($kind.Label) privacy settings: $($_.Exception.Message)")
    }
}

# --- Services ---
$details.Add('')
$details.Add('Services')
foreach ($name in 'Audiosrv', 'AudioEndpointBuilder', 'FrameServer') {
    try {
        $service = Get-Service -Name $name -ErrorAction Stop
        $details.Add("  ${name}: $($service.Status)")
        # The camera service (FrameServer) starts only when an app opens a camera.
        if ($name -ne 'FrameServer' -and "$($service.Status)" -ne 'Running') { $findings.Add("The $name service is not running, so there is no sound. Start it and test again.") }
    } catch {
        $skipped.Add("Service ${name}: $($_.Exception.Message)")
    }
}
$details.Add('')
$details.Add('Not checked: mute buttons, volume, and the device chosen inside Teams or another app.')

Write-HelpdeskReport -Name 'AudioVideo' -Title 'Camera, microphone and headset check' -TicketId $TicketId -Finding $findings -Skipped $skipped -Detail $details
