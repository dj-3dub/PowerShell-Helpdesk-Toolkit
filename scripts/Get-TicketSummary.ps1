<#
.SYNOPSIS
    Gathers the key facts about this PC into one block to paste into a ticket. Read-only.
.DESCRIPTION
    Lists the PC, user, Windows version, last restart, disk, memory and network, and recent crashes
    and failed updates. It adds the toolkit options run on this PC in the same period and, with
    -TicketId, the reports saved for that ticket and their findings.
.EXAMPLE
    .\Get-TicketSummary.ps1 -TicketId INC123 -Problem 'Outlook freezes when opening attachments' -Copy
.EXAMPLE
    .\Get-TicketSummary.ps1 -Hours 72
#>
[CmdletBinding()]
param(
    [ValidatePattern('\A[A-Za-z0-9_-]{1,64}\z')][string]$TicketId,
    [string]$Problem,
    [ValidateRange(1, 8760)][int]$Hours = 24,
    [switch]$Copy
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Common.ps1')

$now = Get-Date
$start = $now.AddHours(-$Hours)
$findings = [Collections.Generic.List[string]]::new()
$skipped = [Collections.Generic.List[string]]::new()
$details = [Collections.Generic.List[string]]::new()

# --- PC and user ---
$details.Add('PC and user')
try {
    $computer = Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop
    $details.Add("  Model: $("$($computer.Manufacturer) $($computer.Model)".Trim())")
    $details.Add("  Domain: $(if ($computer.PartOfDomain) { $computer.Domain } else { 'not joined to an Active Directory domain' })")
} catch {
    $skipped.Add("Model and domain: $($_.Exception.Message)")
}
try {
    $serial = "$((Get-CimInstance -ClassName Win32_BIOS -ErrorAction Stop).SerialNumber)".Trim()
    $details.Add("  Serial number: $(if ($serial) { $serial } else { 'not set by the maker' })")
} catch {
    $skipped.Add("Serial number: $($_.Exception.Message)")
}
$desktop = Get-SessionDesktopUser
$running = Get-CurrentAccountName
$details.Add("  Signed-in user: $(if ($desktop) { $desktop } else { 'could not be identified' })")
if ($running -and $running -ne $desktop) { $details.Add("  Toolkit run by: $running") }

# --- Windows, restart and memory ---
$details.Add('')
$details.Add('Windows')
try {
    $os = Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop
    $key = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'
    $release = Get-HelpdeskRegistryValue $key 'DisplayVersion'
    $revision = Get-HelpdeskRegistryValue $key 'UBR'
    $details.Add("  Version: $($os.Caption)$(if ($release) { " $release" }), build $($os.BuildNumber)$(if ($revision) { ".$revision" })")
    $days = [int][Math]::Floor(($now - $os.LastBootUpTime).TotalDays)
    $details.Add(('  Last restart: {0:yyyy-MM-dd HH:mm} ({1} day(s) ago)' -f $os.LastBootUpTime, $days))
    if ($days -ge 14) { $findings.Add("The PC has not restarted for $days days.") }
    $details.Add(('  Memory: {0:N1} GB free of {1:N1} GB' -f ($os.FreePhysicalMemory / 1MB), ($os.TotalVisibleMemorySize / 1MB)))
} catch {
    $skipped.Add("Windows version, restart and memory: $($_.Exception.Message)")
}
try {
    $reasons = @(
        if (Test-Path -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired' -ErrorAction Stop) { 'Windows Update' }
        if (Test-Path -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending' -ErrorAction Stop) { 'Windows components' }
    )
    $details.Add("  Restart needed: $(if ($reasons.Count) { "yes, for $($reasons -join ' and ')" } else { 'no' })")
    if ($reasons.Count) { $findings.Add("Windows is waiting for a restart ($($reasons -join ' and ')).") }
} catch {
    $skipped.Add("Restart needed: $($_.Exception.Message)")
}

# --- Disk, with the same limits as option 39 ---
try {
    $drive = if ($env:SystemDrive) { $env:SystemDrive } else { 'C:' }
    $disk = Get-CimInstance -ClassName Win32_LogicalDisk -Filter "DeviceID='$drive'" -ErrorAction Stop
    if (-not $disk -or -not $disk.Size) { throw 'Windows did not report its size.' }
    $space = '{0:N1} GB free of {1:N1} GB ({2:N0}%)' -f ($disk.FreeSpace / 1GB), ($disk.Size / 1GB), (100 * $disk.FreeSpace / $disk.Size)
    $details.Add("  Drive ${drive} $space")
    if ($disk.FreeSpace -lt 10GB -or $disk.FreeSpace / $disk.Size -lt 0.1) { $findings.Add("Drive $drive is low on space: $space.") }
} catch {
    $skipped.Add("Disk space: $($_.Exception.Message)")
}

# --- Network ---
$details.Add('')
$details.Add('Network')
try {
    $usable = 0
    foreach ($adapter in @(Get-CimInstance -ClassName Win32_NetworkAdapterConfiguration -Filter 'IPEnabled=TRUE' -ErrorAction Stop)) {
        $addresses = @($adapter.IPAddress | Where-Object { $_ -match '^\d+(\.\d+){3}$' })
        # 169.254 is what Windows assigns itself when it gets no address. Unused adapters often have one.
        $usable += @($addresses | Where-Object { $_ -notlike '169.254.*' }).Count
        $gateway = @($adapter.DefaultIPGateway | Where-Object { $_ }) -join ', '
        $details.Add("  $($adapter.Description): $(if ($addresses.Count) { $addresses -join ', ' } else { 'no IPv4 address' })$(if ($gateway) { ", gateway $gateway" })")
    }
    if (-not $usable) {
        $findings.Add('No network adapter has a usable IPv4 address.')
        if ($details[$details.Count - 1] -eq 'Network') { $details.Add('  No connected adapters') }
    }
} catch {
    $skipped.Add("Network: $($_.Exception.Message)")
}

# --- Recent problems ---
$details.Add('')
$details.Add("Problems logged since $($start.ToString('yyyy-MM-dd HH:mm'))")
function Get-SummaryEvent([string]$Label, [string]$Log, [string]$Provider, [int]$Id) {
    try {
        $records = @(Get-HelpdeskEvent @{ LogName = $Log; ProviderName = $Provider; Id = $Id; StartTime = $start })
        $last = if ($records.Count) { ', last {0:yyyy-MM-dd HH:mm}' -f ($records | Sort-Object TimeCreated | Select-Object -Last 1).TimeCreated }
        $details.Add("  ${Label}: $($records.Count)$last")
        $records
    } catch {
        $skipped.Add("${Label}: $($_.Exception.Message)")
    }
}
$blueScreens = @(Get-SummaryEvent 'Blue screens' 'System' 'Microsoft-Windows-WER-SystemErrorReporting' 1001)
if ($blueScreens.Count) { $findings.Add("$($blueScreens.Count) blue screen(s) in the last $Hours hours.") }
# A blue screen also logs this event, so report only the ones without a stop code.
$shutdowns = @(Get-SummaryEvent 'Unexpected shutdowns' 'System' 'Microsoft-Windows-Kernel-Power' 41 | Where-Object { (Get-HelpdeskEventValue $_ 0) -in '', '0' })
if ($shutdowns.Count) { $findings.Add("$($shutdowns.Count) shutdown(s) without a stop code in the last $Hours hours: power loss, a freeze or a forced power-off.") }
$updates = @(Get-SummaryEvent 'Failed Windows updates' 'System' 'Microsoft-Windows-WindowsUpdateClient' 20)
if ($updates.Count) { $findings.Add("$($updates.Count) failed Windows update attempt(s) in the last $Hours hours.") }
foreach ($type in @(
    @{ Label = 'App crashes'; Provider = 'Application Error'; Id = 1000; Verb = 'crashed' }
    @{ Label = 'App hangs'; Provider = 'Application Hang'; Id = 1002; Verb = 'stopped responding' }
)) {
    $apps = @(Get-SummaryEvent $type.Label 'Application' $type.Provider $type.Id | Group-Object { Get-HelpdeskEventValue $_ 0 } | Sort-Object Count -Descending)
    foreach ($app in $apps | Select-Object -First 5) { $details.Add("    $($app.Count) x $($app.Name)") }
    foreach ($app in $apps | Where-Object { $_.Count -ge 3 } | Select-Object -First 3) { $findings.Add("$($app.Name) $($type.Verb) $($app.Count) times in the last $Hours hours.") }
}

# --- Toolkit options run on this PC. The audit log doesn't record the ticket. ---
$details.Add('')
$details.Add("Toolkit options run on this PC since $($start.ToString('yyyy-MM-dd HH:mm')), for any ticket")
try {
    $names = @{}
    $catalog = Join-Path $global:RepoRoot 'gui/tools.json'
    if (Test-Path -LiteralPath $catalog) {
        foreach ($tool in (Get-Content -LiteralPath $catalog -Raw -Encoding UTF8 | ConvertFrom-Json).tools) { $names["$($tool.option)"] = $tool.name }
    }
    $pc = if ($env:COMPUTERNAME) { $env:COMPUTERNAME } else { 'localhost' }
    $pattern = '^\[(\d{4}-\d\d-\d\d \d\d:\d\d:\d\d)\] \[\w+\] \[' + [regex]::Escape($pc) + '\\[^\]]*\] \[Invoke-HelpdeskToolkit\.ps1 / Invoke-(\w+)\] Menu option (\d+) (returned normally|cancelled|failed)\.'
    $rows = @(if (Test-Path -LiteralPath $global:AuditLogPath) {
        foreach ($line in Get-Content -LiteralPath $global:AuditLogPath -Tail 5000 -Encoding UTF8 -ErrorAction Stop) {
            if ($line -notmatch $pattern) { continue }
            $time, $action, $option, $outcome = $Matches[1..4]
            if ($action -like 'View*' -or $action -eq 'TicketSummary') { continue }
            if ([datetime]::ParseExact($time, 'yyyy-MM-dd HH:mm:ss', [cultureinfo]::InvariantCulture) -lt $start) { continue }
            $name = if ($names[$option]) { "$($names[$option]) (option $option)" } else { "Option $option" }
            '  {0}  {1}: {2}' -f $time.Substring(0, 16), $name, $(if ($outcome -eq 'returned normally') { 'finished' } else { $outcome })
        }
    })
    if ($rows.Count -gt 20) { $details.Add("  Newest 20 of $($rows.Count)") }
    if ($rows.Count) { $rows | Select-Object -Last 20 | ForEach-Object { $details.Add($_) } } else { $details.Add('  None') }
} catch {
    $skipped.Add("Toolkit options run: $($_.Exception.Message)")
}

# --- Reports saved for this ticket ---
if ($TicketId) {
    $details.Add('')
    $details.Add("Reports saved for $TicketId")
    try {
        $directory = Get-HelpdeskLogDirectory
        $reports = @(if (Test-Path -LiteralPath $directory) {
            Get-ChildItem -LiteralPath $directory -File -ErrorAction Stop |
                Where-Object { $_.Name -match "_$([regex]::Escape($TicketId))[_.]" -and $_.Name -notlike 'TicketSummary_*' } | Sort-Object LastWriteTime
        })
        if (-not $reports.Count) { $details.Add('  None') }
        if ($reports.Count -gt 15) { $details.Add("  Newest 15 of $($reports.Count)") }
        foreach ($report in $reports | Select-Object -Last 15) {
            $details.Add("  $($report.Name)")
            if ($report.Extension -ne '.txt') { continue }
            # Tools that use Write-HelpdeskReport list their findings between this heading and a blank line.
            $inside = $false
            $shown = 0
            foreach ($line in Get-Content -LiteralPath $report.FullName -Encoding UTF8 -ErrorAction Stop) {
                if ($line -eq 'Findings') { $inside = $true; continue }
                if (-not $inside) { continue }
                if (-not $line) { break }
                if ($shown -eq 5) { $details.Add('    - More in the report'); break }
                $details.Add("    $line")
                $shown++
            }
        }
    } catch {
        $skipped.Add("Reports for this ticket: $($_.Exception.Message)")
    }
}

$text = Write-HelpdeskReport -Name 'TicketSummary' -Title 'Ticket summary' -TicketId $TicketId -Problem $Problem -Finding $findings -Skipped $skipped -Detail $details -PassThru
if ($Copy) {
    try {
        Set-Clipboard -Value ($text -join "`r`n") -ErrorAction Stop
        Write-Host 'Copied. Check it for anything private, then paste it into the ticket.' -ForegroundColor Green
    } catch {
        Write-Warning "Could not copy the summary. Copy it from the saved report instead: $($_.Exception.Message)"
    }
}
