<#
.SYNOPSIS
    Checks battery wear and drive health. Read-only.
.DESCRIPTION
    Drive wear and error counters need an elevated PowerShell. The rest works without it.
.EXAMPLE
    .\Test-BatteryAndDrive.ps1 -TicketId INC123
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
$findings = [Collections.Generic.List[string]]::new()
$skipped = [Collections.Generic.List[string]]::new()
$details = [Collections.Generic.List[string]]::new()

function Get-BatteryReport {
    # powercfg works on models whose firmware does not fill in the WMI battery classes.
    $file = Join-Path ([IO.Path]::GetTempPath()) "battery-$([guid]::NewGuid()).xml"
    try {
        $output = Invoke-HelpdeskCommand powercfg.exe '/batteryreport', '/xml', '/output', $file
        if (-not (Test-Path -LiteralPath $file)) { throw "powercfg did not create a report. $output" }
        [xml](Get-Content -LiteralPath $file -Raw -Encoding UTF8)
    } finally {
        Remove-Item -LiteralPath $file -Force -ErrorAction SilentlyContinue
    }
}
function Get-NodeText($Node, [string]$Name) {
    $child = $Node.SelectSingleNode("*[local-name()='$Name']")
    if ($child) { $child.InnerText } else { '' }
}

# --- Battery ---
$details.Add('Battery')
try {
    if (-not @(Get-CimInstance -ClassName Win32_Battery -ErrorAction Stop).Count) {
        $details.Add('  None. This looks like a desktop PC, or Windows cannot see the battery.')
    } else {
        foreach ($battery in (Get-BatteryReport).SelectNodes("//*[local-name()='Batteries']/*[local-name()='Battery']")) {
            $design = 0.0; $full = 0.0
            $null = [double]::TryParse((Get-NodeText $battery 'DesignCapacity'), [ref]$design)
            $null = [double]::TryParse((Get-NodeText $battery 'FullChargeCapacity'), [ref]$full)
            $id = "$(Get-NodeText $battery 'Manufacturer') $(Get-NodeText $battery 'Id')".Trim()
            $cycles = Get-NodeText $battery 'CycleCount'
            if ($design -le 0 -or $full -le 0) {
                $skipped.Add("Battery wear for ${id}: the battery does not report its capacity.")
                continue
            }
            $percent = 100 * $full / $design
            $details.Add(('  {0}: holds {1:N0} of {2:N0} mWh ({3:N0}% of its original capacity)' -f $id, $full, $design, $percent))
            # Many batteries report 0 when they do not count cycles.
            if ($cycles -and $cycles -ne '0') { $details.Add("  Charge cycles: $cycles") }
            if ($percent -lt 60) { $findings.Add(('Battery {0} holds only {1:N0}% of its original capacity. Replace it.' -f $id, $percent)) }
            elseif ($percent -lt 80) { $findings.Add(('Battery {0} holds {1:N0}% of its original capacity. Shorter battery life is expected.' -f $id, $percent)) }
        }
    }
} catch {
    $skipped.Add("Battery: $($_.Exception.Message)")
}

# --- Drives ---
$details.Add('')
$details.Add('Drives')
try {
    $elevated = Test-HelpdeskElevated
    if (-not $elevated) { $skipped.Add('Drive wear, temperature and error counters: these need an elevated PowerShell.') }
    foreach ($drive in Get-PhysicalDisk -ErrorAction Stop) {
        $details.Add(('  {0}  {1}  {2:N0} GB  health: {3}  status: {4}' -f $drive.FriendlyName, $drive.MediaType, ($drive.Size / 1GB), $drive.HealthStatus, ($drive.OperationalStatus -join ', ')))
        if ("$($drive.HealthStatus)" -in 'Warning', 'Unhealthy') { $findings.Add("$($drive.FriendlyName) reports its health as $($drive.HealthStatus). Back up the user's data now, then replace the drive.") }
        if (-not $elevated) { continue }
        try {
            $counter = $drive | Get-StorageReliabilityCounter -ErrorAction Stop
            foreach ($item in @(
                @{ Name = 'Wear'; Label = 'Rated life used (%)' }
                @{ Name = 'Temperature'; Label = 'Temperature (C)' }
                @{ Name = 'PowerOnHours'; Label = 'Hours powered on' }
                @{ Name = 'ReadErrorsUncorrected'; Label = 'Read errors not corrected' }
                @{ Name = 'WriteErrorsUncorrected'; Label = 'Write errors not corrected' }
            )) {
                $value = $counter.($item.Name)
                $details.Add("    $($item.Label): $(if ($null -eq $value) { 'not reported' } else { $value })")
            }
            if ($counter.Wear -ge 90) { $findings.Add("$($drive.FriendlyName) has used $($counter.Wear)% of its rated life. Plan a replacement.") }
            if ($counter.ReadErrorsUncorrected -gt 0 -or $counter.WriteErrorsUncorrected -gt 0) { $findings.Add("$($drive.FriendlyName) has read or write errors it could not correct. Back up the user's data now.") }
        } catch {
            $skipped.Add("Counters for $($drive.FriendlyName): $($_.Exception.Message)")
        }
    }
} catch {
    $skipped.Add("Drives: $($_.Exception.Message)")
}

# --- Drive errors in the System log ---
$details.Add('')
$details.Add("Drive errors in the last $([Math]::Round($Hours / 24, 1)) days")
$total = 0
foreach ($source in @(
    @{ Provider = 'disk'; Id = @(7, 11, 51, 52, 153); Text = 'bad block, controller, paging, predicted failure or retried request' }
    @{ Provider = 'Ntfs'; Id = @(55); Text = 'damaged file system' }
    @{ Provider = 'Microsoft-Windows-Ntfs'; Id = @(55); Text = 'damaged file system' }
    @{ Provider = 'storahci'; Id = @(129); Text = 'drive reset' }
    @{ Provider = 'stornvme'; Id = @(129); Text = 'drive reset' }
)) {
    try {
        $records = @(Get-HelpdeskEvent @{ LogName = 'System'; ProviderName = $source.Provider; Id = $source.Id; StartTime = $start })
    } catch {
        # Only one of the two NTFS names, and the driver this PC uses, is registered.
        if ($_.FullyQualifiedErrorId -notlike 'NoMatchingProvidersFound*') { $skipped.Add("$($source.Provider) events: $($_.Exception.Message)") }
        continue
    }
    foreach ($group in $records | Group-Object Id) {
        $total += $group.Count
        $details.Add("  $($source.Provider) event $($group.Name): $($group.Count) time(s) ($($source.Text))")
        if ($source.Provider -eq 'disk' -and $group.Name -eq '52') { $findings.Add("Windows logged that a drive predicts its own failure. Back up the user's data now.") }
    }
}
if ($total) { $findings.Add("$total drive or file system error(s) in the System log. USB drives can cause these too, so check which drive is meant.") }
else { $details.Add('  None found') }

Write-HelpdeskReport -Name 'BatteryDrive' -Title 'Battery and drive health' -TicketId $TicketId -Finding $findings -Skipped $skipped -Detail $details
