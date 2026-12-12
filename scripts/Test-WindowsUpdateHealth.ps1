<#
.SYNOPSIS
    Save local Windows Update evidence before resetting update components.
.DESCRIPTION
    Reads installation history, restart indicators, OS volume space and update policy.
    The optional KB filter applies only to history. No update scan or repair is initiated.
.EXAMPLE
    .\Test-WindowsUpdateHealth.ps1 -TicketId INC123 -KB KB5034441
#>
[CmdletBinding()]
param(
    [ValidatePattern('\A[A-Za-z0-9_-]{1,64}\z')][string]$TicketId,
    [ValidatePattern('\A(?:KB)?[0-9]{4,10}\z')][string]$KB
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Common.ps1')

$lines = [Collections.Generic.List[string]]::new()
$now = Get-Date
$lines.Add("Host: $([Environment]::MachineName)  Collected: $($now.ToString('o'))")
if ($TicketId) { $lines.Add("Ticket: $TicketId") }
$kbFilter = if ($KB) { 'KB' + ($KB -replace '^KB','') }
if ($kbFilter) { $lines.Add("History filter: $kbFilter") }

try {
    $searcher = (New-Object -ComObject Microsoft.Update.Session).CreateUpdateSearcher()
    $count = [Math]::Min(200, $searcher.GetTotalHistoryCount())
    $lines.Add("Local Windows Update history: newest $count records examined.")
    $outcomes = @('Not started','In progress','Succeeded','Succeeded with errors','Failed','Aborted')
    $sources = @('Default service','Managed server','Windows Update','Other registered service')
    $attempts = 0
    $problems = 0
    if ($count -gt 0) {
        foreach ($entry in $searcher.QueryHistory(0, $count)) {
            if ($entry.Operation -ne 1) { continue } # Installations only
            $title = [string]$entry.Title
            $kbs = @([regex]::Matches($title, '(?i)\bKB\d+\b') | ForEach-Object { $_.Value.ToUpperInvariant() })
            if ($kbFilter -and $kbFilter -notin $kbs) { continue }
            $attempts++
            $problem = $entry.ResultCode -in 3,4,5
            if ($problem) { $problems++ }
            if ($attempts -ne 1 -and (-not $problem -or $problems -gt 10)) { continue }

            $kbLabel = if ($kbs.Count) { $kbs -join ', ' } else { 'KB unavailable in title' }
            $result = $outcomes[[int]$entry.ResultCode]
            $source = $sources[[int]$entry.ServerSelection]
            if ($entry.ServerSelection -eq 3) { $source += " ($($entry.ServiceID))" }
            $details = '{0:s} | {1} | {2} | HRESULT 0x{3:X8} | {4} | {5}' -f $entry.Date, $kbLabel, $result, [int]$entry.HResult, $source, $title
            if ($attempts -eq 1) { $lines.Add("Last installation attempt: $details") }
            elseif ($problem) { $lines.Add("Earlier installation issue: $details") }
        }
    }
    if ($attempts -eq 0) { $lines.Add('No matching installation attempt in the examined history.') }
    else { $lines.Add("Matching attempts: $attempts. Failed, partial or aborted: $problems (showing the latest 10 issues).") }
} catch { $lines.Add("Update history unavailable or incomplete: $($_.Exception.Message)") }

try {
    $required = (New-Object -ComObject Microsoft.Update.SystemInfo).RebootRequired
    $lines.Add("Windows Update restart required: $required")
} catch { $lines.Add("Windows Update restart status unavailable: $($_.Exception.Message)") }
try {
    $pending = Test-Path -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending' -ErrorAction Stop
    $lines.Add("Component servicing restart pending: $pending")
} catch { $lines.Add("Component servicing restart status unavailable: $($_.Exception.Message)") }

try {
    $drive = Get-PSDrive -Name ($env:SystemDrive.TrimEnd(':')) -PSProvider FileSystem -ErrorAction Stop
    $lines.Add(('System drive {0} free: {1:N1} GiB' -f $env:SystemDrive, ($drive.Free / 1GB)))
} catch { $lines.Add("System drive space unavailable: $($_.Exception.Message)") }

$policy = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate'
try {
    $au = "$policy\AU"
    $useWsus = $null
    if (Test-Path -LiteralPath $au) { $useWsus = (Get-Item -LiteralPath $au).GetValue('UseWUServer') }
    $server = $null
    if (Test-Path -LiteralPath $policy) { $server = (Get-Item -LiteralPath $policy).GetValue('WUServer') }
    $setting = if ($null -eq $useWsus) { 'not configured' } else { [string]$useWsus }
    $address = if ($server) { $server } else { 'not configured' }
    $lines.Add("Current WSUS policy: UseWUServer=$setting, WUServer=$address")
} catch { $lines.Add("Update source policy unavailable: $($_.Exception.Message)") }

$directory = Get-HelpdeskLogDirectory
$null = New-Item -Path $directory -ItemType Directory -Force
$name = 'WindowsUpdate_{0}_{1}_{2}' -f [Environment]::MachineName, $now.ToString('yyyyMMdd-HHmmss'), [guid]::NewGuid().ToString('N').Substring(0,8)
if ($TicketId) { $name += "_$TicketId" }
$report = Join-Path $directory "$name.txt"
$lines | Out-File -LiteralPath $report -Encoding UTF8 -ErrorAction Stop
$lines | ForEach-Object { Write-Host $_ }
Write-Host "Report saved to $report"
