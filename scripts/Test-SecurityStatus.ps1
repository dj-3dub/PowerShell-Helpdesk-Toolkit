<#
.SYNOPSIS
    Shows antivirus, recent threat detections and firewall status. Read-only.
.DESCRIPTION
    Reads Microsoft Defender, any other antivirus registered with Windows, and the active firewall
    profiles. Elevate to include Defender's detections and exclusions. It doesn't scan, update,
    remove anything or change a setting.
.EXAMPLE
    .\Test-SecurityStatus.ps1 -TicketId INC123 -Hours 168
#>
[CmdletBinding()]
param(
    [ValidatePattern('\A[A-Za-z0-9_-]{1,64}\z')][string]$TicketId,
    [ValidateRange(1, 8760)][int]$Hours = 720
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Common.ps1')

$start = (Get-Date).AddHours(-$Hours)
$elevated = Test-HelpdeskElevated
$findings = [Collections.Generic.List[string]]::new()
$skipped = [Collections.Generic.List[string]]::new()
$details = [Collections.Generic.List[string]]::new()

function Get-SecurityProduct([string]$ClassName) {
    foreach ($product in @(Get-CimInstance -Namespace 'root/SecurityCenter2' -ClassName $ClassName -ErrorAction Stop)) {
        # Microsoft doesn't document productState. These bits are the commonly used reading of it.
        $state = [int64]$product.productState
        [pscustomobject]@{
            Name = "$($product.displayName)"
            Defender = "$($product.displayName)" -match '^(Windows|Microsoft) Defender'
            On = ($state -band 0xF000) -eq 0x1000
            Outdated = ($state -band 0xF0) -ne 0
        }
    }
}
function Format-Age($Days) {
    # Defender uses the largest possible number for "never".
    if ($null -eq $Days -or $Days -ge 65535) { 'never' } elseif ($Days -eq 0) { 'today' } else { "$Days day(s) ago" }
}

# --- Antivirus registered with Windows ---
$details.Add('Antivirus registered with Windows')
$antivirusKnown = $false
$otherAntivirus = @()
$otherFirewall = @()
try {
    $server = (Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop).ProductType -ne 1
    if ($server) {
        $details.Add('  Windows Server does not keep this list. Check for other antivirus in the list of installed apps.')
    } else {
        $products = @(Get-SecurityProduct 'AntiVirusProduct')
        $antivirusKnown = $true
        if (-not $products.Count) { $details.Add('  None') }
        foreach ($product in $products) {
            $details.Add("  $($product.Name): $(if ($product.On) { 'on' } else { 'off' }), definitions $(if ($product.Outdated) { 'out of date' } else { 'up to date' })")
        }
        $otherAntivirus = @($products | Where-Object { $_.On -and -not $_.Defender })
        foreach ($product in $otherAntivirus | Where-Object Outdated) { $findings.Add("$($product.Name) reports that its definitions are out of date.") }
        if ($otherAntivirus.Count -gt 1) { $findings.Add("More than one other antivirus is on: $($otherAntivirus.Name -join ', '). They can slow the PC and block each other. Keep one.") }
    }
} catch {
    $skipped.Add("Antivirus registered with Windows: $($_.Exception.Message)")
}
$otherNames = @($otherAntivirus | ForEach-Object { $_.Name }) -join ', '

# --- Microsoft Defender ---
$details.Add('')
$details.Add('Microsoft Defender Antivirus')
$defenderReadable = $false
try {
    $defender = Get-MpComputerStatus -ErrorAction Stop
    $defenderReadable = $true
    $mode = "$($defender.AMRunningMode)"
    $protecting = $defender.AntivirusEnabled -and $defender.RealTimeProtectionEnabled -and $mode -notmatch 'Passive|Not running'
    $details.Add("  Mode: $(if ($mode) { $mode } else { 'not reported' })")
    $details.Add("  Real-time protection: $(if ($defender.RealTimeProtectionEnabled) { 'on' } else { 'off' })")
    $details.Add("  Tamper protection: $(if ($defender.IsTamperProtected) { 'on' } else { 'off' })")
    $details.Add("  Definitions: $($defender.AntivirusSignatureVersion), updated $(Format-Age $defender.AntivirusSignatureAge)")
    $details.Add("  Last quick scan: $(Format-Age $defender.QuickScanAge)")
    $details.Add("  Last full scan: $(Format-Age $defender.FullScanAge)")
    if ($protecting) {
        if ($defender.AntivirusSignatureAge -ge 65535) { $findings.Add('Defender has never updated its definitions. Update them from Windows Security.') }
        elseif ($defender.AntivirusSignatureAge -ge 3) { $findings.Add("Defender's definitions are $($defender.AntivirusSignatureAge) days old. Check Windows Update and the network, then update them from Windows Security.") }
        if ($otherAntivirus.Count) { $findings.Add("Defender and $otherNames are both actively scanning. Defender normally steps back, so check that the other product is healthy.") }
    } elseif ($otherAntivirus.Count) {
        $details.Add("  Not the active antivirus, which is normal while $otherNames is on.")
    } elseif ($antivirusKnown) {
        $findings.Add("No active antivirus was found: Defender isn't protecting this PC in real time, and no other product is on. Tell the security team before changing anything.")
    } else {
        $findings.Add("Defender isn't protecting this PC in real time, and other antivirus could not be checked. Confirm which product should be protecting it.")
    }
    if ($defender.RebootRequired) { $findings.Add('Defender needs a restart to finish an update or cleanup.') }
} catch {
    if ($otherAntivirus.Count) { $details.Add("  Status not available, which can be normal while $otherNames is on: $($_.Exception.Message)") }
    else {
        $skipped.Add("Microsoft Defender: $($_.Exception.Message)")
        if ($antivirusKnown) { $findings.Add("No other antivirus is on, and Defender's status could not be read. Check Windows Security on this PC.") }
    }
}

# --- What Defender found ---
if ($defenderReadable) {
    try {
        $names = @{}
        $active = @(foreach ($threat in @(Get-MpThreat -ErrorAction Stop)) {
            $names["$($threat.ThreatID)"] = $threat.ThreatName
            if ($threat.IsActive) { $threat.ThreatName }
        })
        $detections = @(Get-MpThreatDetection -ErrorAction Stop | Where-Object { $_.InitialDetectionTime -ge $start } | Sort-Object InitialDetectionTime -Descending)
        if ($active.Count) { $findings.Add("Defender lists threats that are still active: $(@($active | Select-Object -Unique) -join ', '). Disconnect the PC from the network and tell the security team now.") }
        $failed = @($detections | Where-Object { -not $_.ActionSuccess })
        if ($detections.Count) { $findings.Add("Defender detected $($detections.Count) threat(s) since $($start.ToString('yyyy-MM-dd'))$(if ($failed.Count) { ". It did not report a successful cleanup for $($failed.Count) of them" }). See the list below, and report them to the security team.") }
        $details.Add('')
        $details.Add("Defender detections since $($start.ToString('yyyy-MM-dd HH:mm')) (newest 15)")
        foreach ($item in $detections | Select-Object -First 15) {
            $name = $names["$($item.ThreatID)"]
            $details.Add(('  {0:yyyy-MM-dd HH:mm}  {1}  {2}  user {3}' -f $item.InitialDetectionTime, $(if ($name) { $name } else { "threat ID $($item.ThreatID)" }), $(if ($item.ActionSuccess) { 'handled' } else { 'NOT CONFIRMED CLEAN' }), $item.DomainUser))
            foreach ($resource in @($item.Resources | Where-Object { $_ }) | Select-Object -First 3) { $details.Add("      $resource") }
        }
        if (-not $detections.Count) {
            if ($elevated) { $details.Add('  None') }
            else { $details.Add('  None visible'); $skipped.Add('Defender detections: none were visible, but the full list needs an elevated PowerShell.') }
        }
    } catch {
        $skipped.Add("Defender detections: $($_.Exception.Message)$(if (-not $elevated) { ' Try an elevated PowerShell.' })")
    }

    if ($elevated) {
        try {
            $preference = Get-MpPreference -ErrorAction Stop
            $exclusions = @(
                foreach ($type in 'ExclusionPath', 'ExclusionExtension', 'ExclusionProcess') {
                    foreach ($value in @($preference.$type | Where-Object { $_ })) {
                        [pscustomobject]@{ Value = "$value"; Text = "$($type -replace '^Exclusion'): $value" }
                        # A whole drive, the Windows or user folders, or every program: malware could sit there unseen.
                        if (($type -eq 'ExclusionPath' -and $value -match '^([A-Za-z]:\\?\*?|\*|[A-Za-z]:\\(Users|Windows|ProgramData|Temp)\\?\*?)$') -or
                            ($type -eq 'ExclusionExtension' -and $value -match '^\*?\.?(exe|dll|ps1|bat|cmd|js|vbs|scr|\*)$')) {
                            $findings.Add("Defender skips a very broad location or file type: $value. Ask the security team whether that is intended.")
                        }
                    }
                }
            )
            $details.Add('')
            $details.Add('What Defender is told to skip (first 30)')
            if ($exclusions.Count) { foreach ($item in $exclusions | Select-Object -First 30) { $details.Add("  $($item.Text)") } } else { $details.Add('  Nothing') }
        } catch {
            $skipped.Add("Defender exclusions: $($_.Exception.Message)")
        }
    } else {
        $skipped.Add('Defender exclusions: this needs an elevated PowerShell.')
    }
}

# --- Firewall ---
$details.Add('')
$details.Add('Windows Firewall')
if ($antivirusKnown) {
    try {
        $otherFirewall = @(Get-SecurityProduct 'FirewallProduct' | Where-Object { $_.On -and -not $_.Defender })
        foreach ($product in $otherFirewall) { $details.Add("  Another firewall is on: $($product.Name)") }
    } catch {
        $skipped.Add("Other firewalls: $($_.Exception.Message)")
    }
}
try {
    # A missing category is not a problem: the PC may be offline.
    $inUse = @(Get-NetConnectionProfile -ErrorAction SilentlyContinue | ForEach-Object { "$($_.NetworkCategory)" -replace '^DomainAuthenticated$', 'Domain' })
    # ActiveStore is what applies now, after Group Policy.
    foreach ($firewall in @(Get-NetFirewallProfile -PolicyStore ActiveStore -ErrorAction Stop)) {
        $on = "$($firewall.Enabled)" -eq 'True'
        $current = $firewall.Name -in $inUse
        $details.Add("  $($firewall.Name): $(if ($on) { 'on' } else { 'off' }), unmatched incoming connections: $($firewall.DefaultInboundAction)$(if ($current) { ' (in use now)' })")
        if (-not $on -and $otherFirewall.Count) { continue }
        if (-not $on) { $findings.Add("Windows Firewall is off for $($firewall.Name) networks$(if ($current) { ', which this PC is using now' }).") }
        elseif ("$($firewall.DefaultInboundAction)" -eq 'Allow') { $findings.Add("Windows Firewall lets in all unmatched connections on $($firewall.Name) networks$(if ($current) { ', which this PC is using now' }).") }
    }
} catch {
    $skipped.Add("Windows Firewall: $($_.Exception.Message)")
}

Write-HelpdeskReport -Name 'SecurityStatus' -Title 'Antivirus and firewall status' -TicketId $TicketId -Finding $findings -Skipped $skipped -Detail $details
