<#
.SYNOPSIS
    Turns Microsoft Defender and Windows Firewall back on, or resets the firewall to its defaults.
.DESCRIPTION
    Without -Repair this is read-only. Repairs need an elevated PowerShell.

    -Repair TurnOn turns on Defender's real-time protection and Windows Firewall where they are off.
    It keeps firewall rules and Defender exclusions, and leaves both alone while another product
    does the job.
    -Repair RemovePolicy saves a copy of the policy settings that turn off Defender or Windows
    Firewall, removes only those settings, then does the same as TurnOn. It doesn't run on a PC that
    an organization manages.
    -Repair FirewallDefaults saves the firewall settings to a file, then puts Windows Firewall back
    to its defaults. Custom rules are removed. It doesn't run on Windows Server or over Remote Desktop.

    Policy settings win over the user's own. The tool checks the result and reports what is still off.
.EXAMPLE
    .\Repair-Security.ps1 -TicketId INC123
.EXAMPLE
    .\Repair-Security.ps1 -TicketId INC123 -Repair TurnOn
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [ValidatePattern('\A[A-Za-z0-9_-]{1,64}\z')][string]$TicketId,
    [ValidateSet('TurnOn', 'RemovePolicy', 'FirewallDefaults')][string]$Repair
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Common.ps1')

$findings = [Collections.Generic.List[string]]::new()
$skipped = [Collections.Generic.List[string]]::new()
$details = [Collections.Generic.List[string]]::new()
$action = 'RepairSecurity'
$script:policyRemoved = $false

function Test-WindowsServer { (Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop).ProductType -ne 1 }
function Get-OtherProduct([string]$ClassName) {
    # Windows Server doesn't keep this list.
    try {
        if (Test-WindowsServer) { return }
        Get-HelpdeskSecurityProduct $ClassName | Where-Object { $_.On -and -not $_.Defender } | ForEach-Object { $_.Name }
    } catch { throw "Windows could not say whether another product is active ($ClassName), so nothing was changed for it. $($_.Exception.Message)" }
}
function Test-DefenderOn($Status) {
    $Status.AntivirusEnabled -and $Status.RealTimeProtectionEnabled -and "$($Status.AMRunningMode)" -notmatch 'Passive|Not running'
}
function Format-Policy($Policy) { @($Policy | ForEach-Object { "$(($_.Key -split '\\')[-1])\$($_.Name)" }) -join ', ' }
function Get-PolicyAdvice {
    $manager = Get-HelpdeskPCManager
    if ($manager) { "This PC is $manager, so ask whoever manages it to change the policy." } else { 'No organization manages this PC, so choose P in option 55 to remove them.' }
}
function Get-FirewallState {
    $inUse = @(Get-NetConnectionProfile -ErrorAction SilentlyContinue | ForEach-Object { "$($_.NetworkCategory)" -replace '^DomainAuthenticated$', 'Domain' })
    $policy = @(Get-HelpdeskProtectionPolicy)
    # ActiveStore is what applies now, after Group Policy.
    foreach ($item in @(Get-NetFirewallProfile -PolicyStore ActiveStore -ErrorAction Stop)) {
        [pscustomobject]@{
            Name = "$($item.Name)"; On = "$($item.Enabled)" -eq 'True'; Open = "$($item.DefaultInboundAction)" -eq 'Allow'; InUse = $item.Name -in $inUse
            PolicyOff = $item.Name -in @($policy | ForEach-Object { $_.Area })
        }
    }
}
function Test-RemoteDesktopAllowed($State) {
    # The built-in Remote Desktop rules, by the group name that is the same in every language.
    $rules = @(Get-NetFirewallRule -PolicyStore ActiveStore -Group '@FirewallAPI.dll,-28752' -ErrorAction SilentlyContinue |
        Where-Object { "$($_.Enabled)" -eq 'True' -and "$($_.Direction)" -eq 'Inbound' -and "$($_.Action)" -eq 'Allow' })
    if (-not $rules.Count) { return $false }
    foreach ($item in $State | Where-Object InUse) {
        if (-not @($rules | Where-Object { "$($_.Profile)" -match "Any|$($item.Name)" }).Count) { return $false }
    }
    $true
}

function Enable-Defender {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param()
    $other = @(Get-OtherProduct 'AntiVirusProduct')
    if ($other.Count) { $findings.Add("Microsoft Defender was left as it is, because $($other -join ', ') is the active antivirus."); return }

    $status = $null
    try { $status = Get-MpComputerStatus -ErrorAction Stop } catch { Write-Verbose "Defender status: $($_.Exception.Message)" }
    if ($status -and (Test-DefenderOn $status)) { $findings.Add('Microsoft Defender was already on.'); return }
    if ($status -and "$($status.AMRunningMode)" -match 'Passive') { throw 'Defender is in passive mode, which is set by whoever manages this PC. Ask them which antivirus should be protecting it.' }
    if (-not $PSCmdlet.ShouldProcess('Microsoft Defender real-time protection', 'Turn on')) { $findings.Add('Microsoft Defender: nothing was changed.'); return }

    $problem = ''
    try {
        if (-not $status) { Start-Service -Name WinDefend -ErrorAction Stop }
        $preference = Get-MpPreference -ErrorAction Stop
        $change = @{}
        foreach ($name in 'DisableRealtimeMonitoring', 'DisableBehaviorMonitoring', 'DisableIOAVProtection', 'DisableScriptScanning') {
            if ($preference.$name) { $change[$name] = $false }
        }
        if ($change.Count) { Set-MpPreference @change -ErrorAction Stop }
    } catch { $problem = $_.Exception.Message }

    # Defender can take a few seconds to start, and policy or tamper protection can undo the change.
    foreach ($attempt in 1..10) {
        try { $status = Get-MpComputerStatus -ErrorAction Stop } catch { $status = $null }
        if ($status -and (Test-DefenderOn $status)) { break }
        Start-Sleep -Seconds 1
    }
    if ($status -and (Test-DefenderOn $status)) {
        Write-AuditLog -Severity INFO -Action $action -Message 'Turned on Microsoft Defender real-time protection.'
        $findings.Add('Microsoft Defender is now on. Update its definitions and run a quick scan from Windows Security, because nothing was being checked while it was off.')
        return
    }
    $policy = @(Get-HelpdeskProtectionPolicy | Where-Object Area -EQ 'Defender')
    if ($policy.Count) { throw "Defender is still off, because policy settings turn it off: $(Format-Policy $policy). $(Get-PolicyAdvice)" }
    if ($script:policyRemoved) { throw 'The policy settings were removed, but Defender is still off. Restart the PC, then run option 55 again and choose T.' }
    throw "Defender is still off.$(if ($problem) { " Windows said: $($problem.TrimEnd('.'))." }) Restart the PC, then try Windows Security > Virus & threat protection > Manage settings."
}

function Enable-Firewall {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param()
    $other = @(Get-OtherProduct 'FirewallProduct')
    if ($other.Count) { $findings.Add("Windows Firewall was left as it is, because $($other -join ', ') is the active firewall."); return }
    $before = @(Get-FirewallState)
    $off = @($before | Where-Object { -not $_.On })
    if (-not $off.Count) { $findings.Add('Windows Firewall was already on for every network type.'); return }

    $change = @($off | Where-Object { -not $_.PolicyOff } | ForEach-Object { $_.Name })
    if ($change.Count) {
        if ((Test-HelpdeskRemoteSession) -and -not (Test-RemoteDesktopAllowed $before)) {
            throw "Windows Firewall was left off, because turning it on would probably end this Remote Desktop session: no built-in Remote Desktop rule is on for this network. Turn that rule on first, or run this at the PC itself."
        }
        if (-not $PSCmdlet.ShouldProcess("Windows Firewall for $($change -join ', ') networks", 'Turn on')) { $findings.Add('Windows Firewall: nothing was changed.'); return }
        Set-NetFirewallProfile -Name $change -Enabled True -ErrorAction Stop
    }
    $after = @(Get-FirewallState)
    $fixed = @($after | Where-Object { $_.On -and $_.Name -in $change } | ForEach-Object { $_.Name })
    if ($fixed.Count) {
        Write-AuditLog -Severity INFO -Action $action -Message "Turned on Windows Firewall for: $($fixed -join ', ')."
        $findings.Add("Windows Firewall is now on for $($fixed -join ', ') networks. Existing rules were kept.")
    }
    $still = @($after | Where-Object { -not $_.On })
    if ($still.Count) {
        $policy = @(Get-HelpdeskProtectionPolicy | Where-Object { $_.Area -in @($still | ForEach-Object { $_.Name }) })
        $reason = if ($policy.Count) { "Policy settings turn it off: $(Format-Policy $policy). $(Get-PolicyAdvice)" } elseif ($script:policyRemoved) { 'The policy settings were removed, so restart the PC, then run option 55 again and choose T.' } else { 'A policy may be turning it off. Ask whoever manages this PC.' }
        throw "Windows Firewall is still off for $(@($still | ForEach-Object { $_.Name }) -join ', ') networks. $reason"
    }
}

function Edit-PolicyFile([byte[]]$Bytes, [string[]]$Remove) {
    # Returns a Registry.pol file without the named "key;value" entries. The layout is documented in
    # [MS-GPREG]: an 8-byte header, then [key;value;type;size;data] entries in UTF-16. Everything else
    # is copied as it is. Any surprise stops the edit.
    try {
        if ([BitConverter]::ToUInt32($Bytes, 0) -ne 0x67655250 -or [BitConverter]::ToUInt32($Bytes, 4) -ne 1) { throw 'wrong header' }
        $kept = [IO.MemoryStream]::new()
        $kept.Write($Bytes, 0, 8)
        $at = 8
        while ($at -lt $Bytes.Length) {
            $begin = $at
            if ([BitConverter]::ToChar($Bytes, $at) -ne '[') { throw "no entry at byte $at" }
            $at += 2
            $names = foreach ($part in 'key', 'value') {
                $text = [Text.StringBuilder]::new()
                while (($char = [BitConverter]::ToChar($Bytes, $at)) -ne [char]0) { $null = $text.Append($char); $at += 2 }
                $at += 2
                if ([BitConverter]::ToChar($Bytes, $at) -ne ';') { throw "no end of $part at byte $at" }
                $at += 2
                $text.ToString()
            }
            # Type and size are 4 bytes each, and each is followed by a separator.
            $size = [BitConverter]::ToUInt32($Bytes, $at + 6)
            if ([BitConverter]::ToChar($Bytes, $at + 4) -ne ';' -or [BitConverter]::ToChar($Bytes, $at + 10) -ne ';') { throw "no type or size at byte $at" }
            $at += 12 + $size
            if ([BitConverter]::ToChar($Bytes, $at) -ne ']') { throw "no end of entry at byte $at" }
            $at += 2
            if (($names -join ';') -notin $Remove) { $kept.Write($Bytes, $begin, $at - $begin) }
        }
        , $kept.ToArray()
    } catch { throw "The local Group Policy file has a layout this tool does not recognize ($($_.Exception.Message)), so no policy was removed. Use gpedit.msc instead." }
}

function Remove-ProtectionPolicy {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param()
    $policy = @(Get-HelpdeskProtectionPolicy)
    # Another product may have set these on purpose.
    if ($policy.Count -and @(Get-OtherProduct 'AntiVirusProduct').Count) { $policy = @($policy | Where-Object Area -NE 'Defender') }
    if ($policy.Count -and @(Get-OtherProduct 'FirewallProduct').Count) { $policy = @($policy | Where-Object Area -EQ 'Defender') }
    if (-not $policy.Count) { $findings.Add('There is no policy setting to remove.'); return }
    $manager = Get-HelpdeskPCManager
    if ($manager) { throw "No policy was removed, because this PC is $manager. Ask whoever manages it to change the policy." }
    # Without its policy, the firewall can come on at once.
    if (@($policy | Where-Object Area -NE 'Defender').Count -and (Test-HelpdeskRemoteSession) -and -not (Test-RemoteDesktopAllowed @(Get-FirewallState))) {
        throw 'No policy was removed, because the firewall would probably end this Remote Desktop session. Run this at the PC itself.'
    }
    if (-not $PSCmdlet.ShouldProcess((Format-Policy $policy), 'Save a copy, then remove policy settings')) { $findings.Add('Policy settings: nothing was changed.'); return }

    $backup = Join-Path (Get-HelpdeskLogDirectory) ('PolicyBackup_{0}_{1}{2}' -f [Environment]::MachineName, (Get-Date -Format 'yyyyMMdd-HHmmss'), $(if ($TicketId) { "_$TicketId" }))
    $null = New-Item -Path $backup -ItemType Directory -Force
    foreach ($key in $policy | ForEach-Object { ($_.Key -split '\\')[0..3] -join '\' } | Select-Object -Unique) {
        $file = Join-Path $backup "$(($key -split '\\')[-1] -replace ' ').reg"
        $global:LASTEXITCODE = 0
        $output = Invoke-HelpdeskCommand reg.exe 'export', "HKLM\$key", $file, '/y'
        if ($global:LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $file)) { throw "No policy was removed, because the settings could not be saved first. $(($output -join ' ').Trim())" }
    }
    # Settings made in gpedit.msc are also kept in this file. Windows would apply them again from it.
    $local = Join-Path $env:SystemRoot 'System32\GroupPolicy\Machine\Registry.pol'
    if (Test-Path -LiteralPath $local) {
        Copy-Item -LiteralPath $local -Destination $backup -ErrorAction Stop
        $old = [IO.File]::ReadAllBytes($local)
        $new = Edit-PolicyFile $old @($policy | ForEach-Object { "$($_.Key);$($_.Name)" })
        if ($new.Length -ne $old.Length) { [IO.File]::WriteAllBytes($local, $new) }
    }
    $findings.Add("The old policy settings were saved in $backup. To undo this, open the .reg files there$(if (Test-Path -LiteralPath $local) { ", and copy Registry.pol back to $(Split-Path $local -Parent)" }).")
    foreach ($item in $policy) { Remove-ItemProperty -LiteralPath "HKLM:\$($item.Key)" -Name $item.Name -ErrorAction Stop }
    $left = @(Get-HelpdeskProtectionPolicy | Where-Object { "$($_.Key);$($_.Name)" -in @($policy | ForEach-Object { "$($_.Key);$($_.Name)" }) })
    if ($left.Count) { throw "Policy settings came back after they were removed: $(Format-Policy $left). Something on this PC is applying them." }
    $script:policyRemoved = $true
    Write-AuditLog -Severity INFO -Action $action -Message "Removed policy settings that turned off protection: $(Format-Policy $policy). Previous settings: $backup"
    $findings.Add("Removed policy settings: $(Format-Policy $policy). If they come back after a restart, a script or another app is applying them.")
}

function Reset-Firewall {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param()
    if (Test-WindowsServer) { throw 'The firewall was not reset. On Windows Server that would remove rules that its roles and apps need. Turn the firewall on instead.' }
    if (Test-HelpdeskRemoteSession) { throw 'The firewall was not reset. That can turn off the Remote Desktop rule and end this session. Run it at the PC itself.' }
    $other = @(Get-OtherProduct 'FirewallProduct')
    if ($other.Count) { throw "The firewall was not reset, because $($other -join ', ') is the active firewall." }
    if (-not $PSCmdlet.ShouldProcess('Windows Firewall settings and rules', 'Save a copy, then reset to defaults')) { $findings.Add('Nothing was changed.'); return }

    $directory = Get-HelpdeskLogDirectory
    $null = New-Item -Path $directory -ItemType Directory -Force
    $backup = Join-Path $directory ('FirewallBackup_{0}_{1}{2}.wfw' -f [Environment]::MachineName, (Get-Date -Format 'yyyyMMdd-HHmmss'), $(if ($TicketId) { "_$TicketId" }))
    $global:LASTEXITCODE = 0
    $output = Invoke-HelpdeskCommand netsh.exe 'advfirewall', 'export', $backup
    if ($global:LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $backup) -or (Get-Item -LiteralPath $backup).Length -eq 0) {
        throw "The firewall was not reset, because its settings could not be saved first. $(($output -join ' ').Trim())"
    }
    $findings.Add("The old firewall settings were saved to $backup")
    $output = Invoke-HelpdeskCommand netsh.exe 'advfirewall', 'reset'
    if ($global:LASTEXITCODE -ne 0) { throw "Windows could not reset the firewall. $(($output -join ' ').Trim())" }
    Write-AuditLog -Severity INFO -Action $action -Message "Reset Windows Firewall to its defaults. Previous settings: $backup"
    $findings.Add('Windows Firewall was reset to its defaults, and custom rules were removed. Apps may ask for access again.')
    $findings.Add("To undo this, run in an elevated PowerShell: netsh advfirewall import `"$backup`"")
    $still = @(Get-FirewallState | Where-Object { -not $_.On } | ForEach-Object { $_.Name })
    if ($still.Count) { throw "The firewall was reset, but it is still off for $($still -join ', ') networks. A policy is probably turning it off. Ask whoever manages this PC." }
}

function Add-Status {
    # Shows the current state, and in a check also says what is wrong.
    $details.Add('Microsoft Defender Antivirus')
    try {
        $other = @(Get-OtherProduct 'AntiVirusProduct')
        if ($other.Count) { $details.Add("  Active antivirus: $($other -join ', '). Defender normally stays off while it is on.") }
        $on = $false
        try {
            $status = Get-MpComputerStatus -ErrorAction Stop
            $on = Test-DefenderOn $status
            $details.Add("  Real-time protection: $(if ($status.RealTimeProtectionEnabled) { 'on' } else { 'off' })")
            $details.Add("  Mode: $($status.AMRunningMode)")
            $details.Add("  Tamper protection: $(if ($status.IsTamperProtected) { 'on' } else { 'off' })")
        } catch { $details.Add("  Not running, or not installed: $($_.Exception.Message)") }
        if (-not $Repair -and -not $on -and -not $other.Count) { $findings.Add("Microsoft Defender isn't protecting this PC, and no other antivirus was found$(if (Test-WindowsServer) { '. Windows Server does not list other antivirus, so check the installed apps' }).") }
    } catch { $skipped.Add("Antivirus: $($_.Exception.Message)") }

    try {
        $policy = @(Get-HelpdeskProtectionPolicy)
        if ($policy.Count) {
            if (-not $Repair) { $findings.Add("Policy settings turn off protection: $(Format-Policy $policy). $(Get-PolicyAdvice)") }
            $details.Add('')
            $details.Add('Policy settings that turn off protection')
            foreach ($item in $policy) { $details.Add("  HKLM\$($item.Key)\$($item.Name) = $($item.Value)") }
        }
    } catch { $skipped.Add("Policy settings: $($_.Exception.Message)") }

    $details.Add('')
    $details.Add('Windows Firewall')
    try {
        $other = @(Get-OtherProduct 'FirewallProduct')
        if ($other.Count) { $details.Add("  Active firewall: $($other -join ', ')") }
        foreach ($item in Get-FirewallState) {
            $details.Add("  $($item.Name): $(if ($item.On) { 'on' } else { 'off' })$(if ($item.PolicyOff) { ', turned off by policy' })$(if ($item.InUse) { ' (in use now)' })")
            if ($Repair -or $other.Count) { continue }
            if (-not $item.On) { $findings.Add("Windows Firewall is off for $($item.Name) networks$(if ($item.PolicyOff) { ', because a policy turns it off' }).") }
            elseif ($item.Open) { $findings.Add("Windows Firewall lets in all unmatched connections on $($item.Name) networks. Resetting it to defaults fixes that.") }
        }
    } catch {
        $service = Get-Service -Name mpssvc -ErrorAction SilentlyContinue
        $skipped.Add("Windows Firewall: $($_.Exception.Message)$(if ($service -and "$($service.Status)" -ne 'Running') { ' The Windows Defender Firewall service (mpssvc) is not running. Windows needs it, so find out what stopped it.' })")
    }
}

try {
    if ($Repair) {
        if (-not (Test-HelpdeskElevated)) { throw 'This needs an elevated PowerShell. Open PowerShell as administrator and try again.' }
        if ($Repair -eq 'FirewallDefaults') { Reset-Firewall }
        else {
            if ($Repair -eq 'RemovePolicy') { Remove-ProtectionPolicy }
            # One part failing must not leave the other one off.
            $failed = @(foreach ($part in 'Enable-Firewall', 'Enable-Defender') {
                try { & $part } catch { $_.Exception.Message }
            })
            if ($failed.Count) { throw ($failed -join ' ') }
        }
    }
} catch {
    Write-AuditLog -Severity ERROR -Action $action -Message "Antivirus and firewall repair ($Repair) did not finish." -Details $_.Exception.Message
    $findings.Add("Not finished: $($_.Exception.Message)")
    throw
} finally {
    Add-Status
    Write-HelpdeskReport -Name 'SecurityRepair' -Title $(if ($Repair) { 'Antivirus and firewall repair' } else { 'Antivirus and firewall check' }) -TicketId $TicketId -Finding $findings -Skipped $skipped -Detail $details
}
