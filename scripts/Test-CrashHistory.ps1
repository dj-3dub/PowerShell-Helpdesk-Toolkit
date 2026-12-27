<#
.SYNOPSIS
    Shows blue screens, unexpected shutdowns, hardware errors and app crashes. Read-only.
.EXAMPLE
    .\Test-CrashHistory.ps1 -TicketId INC123 -Hours 336
#>
[CmdletBinding()]
param(
    [ValidatePattern('\A[A-Za-z0-9_-]{1,64}\z')][string]$TicketId,
    [ValidateRange(1, 8760)][int]$Hours = 168
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Common.ps1')

$stopCodes = @{
    0x0A = 'IRQL_NOT_LESS_OR_EQUAL'; 0x19 = 'BAD_POOL_HEADER'; 0x1A = 'MEMORY_MANAGEMENT'
    0x1E = 'KMODE_EXCEPTION_NOT_HANDLED'; 0x3B = 'SYSTEM_SERVICE_EXCEPTION'; 0x50 = 'PAGE_FAULT_IN_NONPAGED_AREA'
    0x7A = 'KERNEL_DATA_INPAGE_ERROR'; 0x7B = 'INACCESSIBLE_BOOT_DEVICE'; 0x7E = 'SYSTEM_THREAD_EXCEPTION_NOT_HANDLED'
    0x9F = 'DRIVER_POWER_STATE_FAILURE'; 0xD1 = 'DRIVER_IRQL_NOT_LESS_OR_EQUAL'; 0xEF = 'CRITICAL_PROCESS_DIED'
    0x101 = 'CLOCK_WATCHDOG_TIMEOUT'; 0x116 = 'VIDEO_TDR_FAILURE'; 0x124 = 'WHEA_UNCORRECTABLE_ERROR'
    0x133 = 'DPC_WATCHDOG_VIOLATION'; 0x139 = 'KERNEL_SECURITY_CHECK_FAILURE'; 0x154 = 'UNEXPECTED_STORE_EXCEPTION'
}
$start = (Get-Date).AddHours(-$Hours)
$findings = [Collections.Generic.List[string]]::new()
$skipped = [Collections.Generic.List[string]]::new()
$details = [Collections.Generic.List[string]]::new()
$details.Add("Period: since $($start.ToString('yyyy-MM-dd HH:mm'))")

function Get-CrashEvent([string]$Label, [string]$Log, [string]$Provider, [int[]]$Id) {
    try { Get-HelpdeskEvent @{ LogName = $Log; ProviderName = $Provider; Id = $Id; StartTime = $start } }
    catch { $skipped.Add("${Label}: $($_.Exception.Message)") }
}
function Add-Detail([string]$Heading, [string[]]$Rows) {
    if (-not $Rows) { return }
    $details.Add('')
    $details.Add($Heading)
    foreach ($row in $Rows) { $details.Add("  $row") }
}

# --- Blue screens ---
$bugChecks = @(Get-CrashEvent 'Blue screens' 'System' 'Microsoft-Windows-WER-SystemErrorReporting' 1001)
$rows = foreach ($record in $bugChecks) {
    $text = Get-HelpdeskEventValue $record 0
    $name = 'unrecognized stop code'
    if ($text -match '^0x([0-9a-fA-F]{1,8})\b') {
        $code = [Convert]::ToInt64($Matches[1], 16)
        # The hashtable keys are Int32, and a 64-bit key would never match them.
        if ($code -le [int]::MaxValue -and $stopCodes.ContainsKey([int]$code)) { $name = $stopCodes[[int]$code] }
    }
    '{0:yyyy-MM-dd HH:mm}  {1}  {2}' -f $record.TimeCreated, $name, $text
}
if ($bugChecks.Count) { $findings.Add("$($bugChecks.Count) blue screen(s). Check the stop codes below for a pattern before replacing anything.") }
Add-Detail 'Blue screens' $rows

# --- Shutdowns without a clean stop ---
$powerLoss = @(Get-CrashEvent 'Unexpected shutdowns' 'System' 'Microsoft-Windows-Kernel-Power' 41)
$withoutStopCode = 0
$rows = foreach ($record in $powerLoss) {
    $code = Get-HelpdeskEventValue $record 0
    $button = Get-HelpdeskEventValue $record 6
    $reason = if ($code -and $code -ne '0') { 'after a blue screen' }
        elseif ($button -and $button -ne '0') { $withoutStopCode++; 'power button was held down, so the PC had probably frozen' }
        else { $withoutStopCode++; 'no stop code: power loss, a freeze or a forced power-off' }
    '{0:yyyy-MM-dd HH:mm}  {1}' -f $record.TimeCreated, $reason
}
if ($withoutStopCode) { $findings.Add("$withoutStopCode shutdown(s) without a stop code. Check the charger, battery, dock and overheating.") }
Add-Detail 'Unexpected shutdowns (time of the next start)' $rows

# --- Requested restarts often explain "it keeps restarting" ---
$planned = @(Get-CrashEvent 'Requested restarts' 'System' 'User32' 1074)
Add-Detail 'Restarts and shutdowns requested by software or a person (newest 15)' @(
    $planned | Select-Object -First 15 | ForEach-Object {
        '{0:yyyy-MM-dd HH:mm}  {1} for {2}: {3}' -f $_.TimeCreated, (Get-HelpdeskEventValue $_ 0), (Get-HelpdeskEventValue $_ 6), (Get-HelpdeskEventValue $_ 2)
    })

# --- Hardware and graphics ---
$hardware = @(Get-CrashEvent 'Hardware errors' 'System' 'Microsoft-Windows-WHEA-Logger' @(1, 17, 18, 19, 20, 46, 47))
if ($hardware.Count) { $findings.Add("$($hardware.Count) hardware error report(s) from Windows. Run the manufacturer's diagnostics and check for firmware updates.") }
Add-Detail 'Hardware errors (WHEA)' @($hardware | Group-Object Id | ForEach-Object {
    'Event {0}: {1} time(s), last {2:yyyy-MM-dd HH:mm}' -f $_.Name, $_.Count, ($_.Group | Sort-Object TimeCreated | Select-Object -Last 1).TimeCreated
})
$display = @(Get-CrashEvent 'Graphics driver resets' 'System' 'Display' 4101)
if ($display.Count) { $findings.Add("The graphics driver stopped responding $($display.Count) time(s). Update or roll back the display driver.") }

# --- Apps ---
$crashes = @(Get-CrashEvent 'App crashes' 'Application' 'Application Error' 1000)
$groups = @($crashes | Group-Object { '{0}|{1}|{2}' -f (Get-HelpdeskEventValue $_ 0), (Get-HelpdeskEventValue $_ 3), (Get-HelpdeskEventValue $_ 6) } | Sort-Object Count -Descending)
Add-Detail 'App crashes by app, faulting module and exception code (top 15)' @($groups | Select-Object -First 15 | ForEach-Object {
    $last = ($_.Group | Sort-Object TimeCreated | Select-Object -Last 1).TimeCreated
    $app, $module, $exception = $_.Name.Split('|')
    '{0,4} x  {1}  module {2}  code {3}  last {4:yyyy-MM-dd HH:mm}' -f $_.Count, $app, $module, $exception, $last
})
$hangs = @(Get-CrashEvent 'App hangs' 'Application' 'Application Hang' 1002)
$hangGroups = @($hangs | Group-Object { Get-HelpdeskEventValue $_ 0 } | Sort-Object Count -Descending)
Add-Detail 'Apps that stopped responding (top 15)' @($hangGroups | Select-Object -First 15 | ForEach-Object { '{0,4} x  {1}' -f $_.Count, $_.Name })
foreach ($group in $groups | Where-Object { $_.Count -ge 3 } | Select-Object -First 3) {
    $app, $module, $null = $group.Name.Split('|')
    $findings.Add("$app crashed $($group.Count) times in $module. A repeat fault in one module points to that component or an add-in.")
}
foreach ($group in $hangGroups | Where-Object { $_.Count -ge 3 } | Select-Object -First 3) {
    $findings.Add("$($group.Name) stopped responding $($group.Count) times.")
}
if ($crashes.Count + $hangs.Count -gt 0 -and -not ($groups + $hangGroups | Where-Object { $_.Count -ge 3 })) {
    $findings.Add("$($crashes.Count) app crash(es) and $($hangs.Count) hang(s), with no app repeating often.")
}

# --- Dump files ---
try {
    $folder = Join-Path $(if ($env:SystemRoot) { $env:SystemRoot } else { 'C:\Windows' }) 'Minidump'
    if (Test-Path -LiteralPath $folder) {
        Add-Detail "Crash dumps in $folder (newest 10)" @(Get-ChildItem -LiteralPath $folder -Filter '*.dmp' -ErrorAction Stop |
            Sort-Object LastWriteTime -Descending | Select-Object -First 10 | ForEach-Object { '{0:yyyy-MM-dd HH:mm}  {1}' -f $_.LastWriteTime, $_.Name })
    }
} catch {
    $skipped.Add('Crash dump files: listing them needs an elevated PowerShell.')
}

Write-HelpdeskReport -Name 'CrashHistory' -Title 'Crashes and blue screens' -TicketId $TicketId -Finding $findings -Skipped $skipped -Detail $details
