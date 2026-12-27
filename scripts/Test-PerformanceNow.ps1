<#
.SYNOPSIS
    Samples CPU, memory and disk use and names the apps responsible. Read-only.
.DESCRIPTION
    Run it while the PC is slow. Uses WMI performance classes, whose names are the same in
    every Windows language.
.EXAMPLE
    .\Test-PerformanceNow.ps1 -TicketId INC123 -Seconds 60
#>
[CmdletBinding()]
param(
    [ValidatePattern('\A[A-Za-z0-9_-]{1,64}\z')][string]$TicketId,
    [ValidateRange(5, 300)][int]$Seconds = 30
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Common.ps1')

$findings = [Collections.Generic.List[string]]::new()
$skipped = [Collections.Generic.List[string]]::new()
$details = [Collections.Generic.List[string]]::new()

function Get-ProcessSnapshot {
    Get-CimInstance -ClassName Win32_Process -ErrorAction Stop |
        Where-Object { $_.ProcessId -ne 0 } |
        ForEach-Object {
            [pscustomobject]@{
                # Process IDs are reused, so the start time is part of the key.
                Key     = '{0}|{1}' -f $_.ProcessId, $_.CreationDate
                Name    = $_.Name
                Cpu     = ([double]$_.KernelModeTime + [double]$_.UserModeTime) / 1e7
                Io      = [double]$_.ReadTransferCount + [double]$_.WriteTransferCount
                Private = [double]$_.PrivatePageCount
            }
        }
}
function Get-Average([double[]]$Values) { ($Values | Measure-Object -Average).Average }
function Get-TopName($Rows, [string]$Property) { ($Rows | Sort-Object $Property -Descending | Select-Object -First 3 | ForEach-Object { $_.Name }) -join ', ' }

$os = Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop
$system = Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop
$cores = [Math]::Max(1, [int]$system.NumberOfLogicalProcessors)
$totalMB = [double]$os.TotalVisibleMemorySize / 1024

Write-Host "Sampling for $Seconds seconds. Leave the slow app open and carry on using the PC."
$cpu = @(); $free = @(); $commit = @(); $disk = @()
$before = @{}
foreach ($process in Get-ProcessSnapshot) { $before[$process.Key] = $process }
$began = Get-Date
$samples = [Math]::Max(1, [Math]::Floor($Seconds / 5))
for ($i = 0; $i -lt $samples; $i++) {
    Start-Sleep -Seconds 5
    try {
        $cpu += (Get-CimInstance -ClassName Win32_PerfFormattedData_PerfOS_Processor -Filter "Name='_Total'" -ErrorAction Stop).PercentProcessorTime
        $memory = Get-CimInstance -ClassName Win32_PerfFormattedData_PerfOS_Memory -ErrorAction Stop
        $free += $memory.AvailableMBytes
        $commit += $memory.PercentCommittedBytesInUse
        $disk += 100 - [Math]::Min(100.0, [double](Get-CimInstance -ClassName Win32_PerfFormattedData_PerfDisk_PhysicalDisk -Filter "Name='_Total'" -ErrorAction Stop).PercentIdleTime)
    } catch {
        $skipped.Add("Overall CPU, memory and disk use: $($_.Exception.Message)")
        break
    }
}
$elapsed = [Math]::Max(1, ((Get-Date) - $began).TotalSeconds)

$rows = @(Get-ProcessSnapshot | ForEach-Object {
    $old = $before[$_.Key]
    $cpuUsed = $_.Cpu; $ioUsed = $_.Io
    if ($old) { $cpuUsed -= $old.Cpu; $ioUsed -= $old.Io }
    [pscustomobject]@{ Name = $_.Name; Cpu = $cpuUsed; Io = $ioUsed; Private = $_.Private }
} | Group-Object Name | ForEach-Object {
    [pscustomobject]@{
        Name     = $_.Name
        Count    = $_.Count
        CpuPct   = 100 * ($_.Group | Measure-Object Cpu -Sum).Sum / $elapsed / $cores
        IoMBps   = ($_.Group | Measure-Object Io -Sum).Sum / 1MB / $elapsed
        MemoryMB = ($_.Group | Measure-Object Private -Sum).Sum / 1MB
    }
})

if ($cpu.Count -and $free.Count -and $disk.Count) {
    $cpuAverage = Get-Average $cpu
    $freeAverage = Get-Average $free
    $diskAverage = Get-Average $disk
    $commitAverage = Get-Average $commit
    $details.Add(('CPU: {0:N0}% average, {1:N0}% peak across {2} logical processors' -f $cpuAverage, ($cpu | Measure-Object -Maximum).Maximum, $cores))
    $details.Add(('Memory: {0:N0} MB free of {1:N0} MB; {2:N0}% of the commit limit used' -f $freeAverage, $totalMB, $commitAverage))
    $details.Add(('Disk: active {0:N0}% of the time' -f $diskAverage))
    if ($cpuAverage -ge 80) { $findings.Add(('CPU is busy ({0:N0}% average). Using most: {1}.' -f $cpuAverage, (Get-TopName $rows 'CpuPct'))) }
    if ($freeAverage -lt $totalMB * 0.1 -or $commitAverage -ge 90) {
        $findings.Add(('Memory is nearly full ({0:N0} MB free). Using most: {1}.' -f $freeAverage, (Get-TopName $rows 'MemoryMB')))
    }
    if ($diskAverage -ge 80) { $findings.Add(('The disk is busy {0:N0}% of the time. Most reads and writes: {1}.' -f $diskAverage, (Get-TopName $rows 'IoMBps'))) }
}
foreach ($row in $rows | Where-Object { $_.CpuPct -ge 25 } | Sort-Object CpuPct -Descending | Select-Object -First 3) {
    $findings.Add(('{0} is using {1:N0}% of the whole CPU.' -f $row.Name, $row.CpuPct))
}
$uptime = (Get-Date) - $os.LastBootUpTime
$details.Add(('Last restart: {0:yyyy-MM-dd HH:mm} ({1:N0} days ago)' -f $os.LastBootUpTime, [Math]::Floor($uptime.TotalDays)))
if ($uptime.TotalDays -ge 14) { $findings.Add(('The PC has not restarted for {0:N0} days. Restart it before deeper work.' -f [Math]::Floor($uptime.TotalDays))) }

foreach ($view in @(
    @{ Title = 'Most CPU'; Property = 'CpuPct'; Format = '{0,8:N1} %     {1} ({2})' }
    @{ Title = 'Most memory'; Property = 'MemoryMB'; Format = '{0,8:N0} MB    {1} ({2})' }
    @{ Title = 'Most reads and writes (disk, network and devices)'; Property = 'IoMBps'; Format = '{0,8:N2} MB/s  {1} ({2})' }
)) {
    $details.Add('')
    $details.Add("$($view.Title), by app (number of processes)")
    foreach ($row in $rows | Sort-Object $view.Property -Descending | Select-Object -First 8) {
        $details.Add((('  ' + $view.Format) -f $row.($view.Property), $row.Name, $row.Count))
    }
}

Write-HelpdeskReport -Name 'PerformanceNow' -Title "What is slowing this PC ($Seconds second sample)" -TicketId $TicketId -Finding $findings -Skipped $skipped -Detail $details
