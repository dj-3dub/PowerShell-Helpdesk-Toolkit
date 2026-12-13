<#
.SYNOPSIS
    Diagnose low free space on the local Windows C: drive.
.EXAMPLE
    .\Test-CDriveSpace.ps1 -TicketId INC123 -MinimumFreeGiB 15 -MinimumFreePercent 10
#>
[CmdletBinding()]
param(
    [ValidatePattern('\A[A-Za-z0-9_-]{1,64}\z')][string]$TicketId,
    [ValidateRange(0, 2147483647)][int]$MinimumFreeGiB = 10,
    [ValidateRange(0, 100)][int]$MinimumFreePercent = 10,
    [ValidateRange(1, 1000000)][int]$MaxEntriesPerLocation = 20000
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Common.ps1')

function Measure-SpaceLocation([string]$Root, [string]$RelativePath, [int]$Limit) {
    $result = [pscustomobject]@{ Location = $RelativePath; Bytes = [long]0; Status = 'Measured' }
    $skip = [IO.FileAttributes]::ReparsePoint -bor [IO.FileAttributes]::Offline
    $path = $Root
    try {
        # Check every parent before descending, including junctions above a target.
        foreach ($part in $RelativePath.Split('\')) {
            $path = [IO.Path]::Combine($path, $part)
            $attributes = [IO.File]::GetAttributes($path)
            if ($attributes -band $skip) {
                $result.Status = 'Skipped linked or offline path'
                return $result
            }
        }
        if (-not ($attributes -band [IO.FileAttributes]::Directory)) {
            $result.Bytes = [IO.FileInfo]::new($path).Length
            return $result
        }
    } catch [IO.FileNotFoundException], [IO.DirectoryNotFoundException] {
        $result.Status = 'Absent'
        return $result
    } catch {
        $result.Status = 'Unavailable'
        return $result
    }

    $pending = [Collections.Generic.Stack[IO.DirectoryInfo]]::new()
    $pending.Push([IO.DirectoryInfo]::new($path))
    $visited = 0
    while ($pending.Count) {
        try {
            foreach ($item in $pending.Pop().EnumerateFileSystemInfos()) {
                if ($visited -ge $Limit) {
                    $result.Status = "Partial (limit of $Limit entries)"
                    return $result
                }
                $visited++
                if ($item.Attributes -band $skip) {
                    $result.Status = 'Partial (entries skipped)'
                } elseif ($item -is [IO.DirectoryInfo]) {
                    $pending.Push($item)
                } else {
                    $result.Bytes += $item.Length
                }
            }
        } catch {
            $result.Status = 'Partial (entries skipped)'
        }
    }
    return $result
}

$now = Get-Date
$lines = [Collections.Generic.List[string]]::new()
$lines.Add("C: drive space on $([Environment]::MachineName) at $($now.ToString('o'))")
if ($TicketId) { $lines.Add("Ticket: $TicketId") }
try {
    $disk = Get-CimInstance -ClassName Win32_LogicalDisk -Filter "DeviceID='C:' AND DriveType=3" -ErrorAction Stop
    if (-not $disk -or $disk.Size -le 0 -or $null -eq $disk.FreeSpace -or $disk.FreeSpace -gt $disk.Size) {
        throw 'Local fixed volume capacity could not be determined.'
    }
    $freePercent = 100.0 * $disk.FreeSpace / $disk.Size
    $status = if ($disk.FreeSpace -lt ([long]$MinimumFreeGiB * 1GB) -or $freePercent -lt $MinimumFreePercent) { 'LOW' } else { 'OK' }
    $lines.Add(('Capacity: {0:N2} GiB total, {1:N2} GiB used, {2:N2} GiB free ({3:N2}%).' -f
        ($disk.Size / 1GB), (($disk.Size - $disk.FreeSpace) / 1GB), ($disk.FreeSpace / 1GB), $freePercent))
    $lines.Add("Status: $status (low below $MinimumFreeGiB GiB or $MinimumFreePercent% free).")

    $root = (Get-Item -LiteralPath 'C:\' -ErrorAction Stop).FullName
    $locations = @('Windows\Temp','Windows\Logs','Windows\SoftwareDistribution\Download','Windows\MEMORY.DMP',
        'Windows\Minidump','Windows.old','$Recycle.Bin','pagefile.sys','hiberfil.sys')
    if ($env:USERPROFILE -match '^C:\\(.+)$') {
        $profilePath = $Matches[1].TrimEnd('\')
        $locations += "$profilePath\Downloads", "$profilePath\AppData\Local\Temp"
    }
    $lines.Add('Common locations ranked by observed logical file size (MiB). Partial scans omit some entries.')
    $results = foreach ($location in $locations) { Measure-SpaceLocation $root $location $MaxEntriesPerLocation }
    foreach ($row in $results | Sort-Object Bytes -Descending) {
        $size = if ($row.Status -eq 'Measured' -or $row.Status -like 'Partial*') {
            '{0:N2} MiB' -f ($row.Bytes / 1MB)
        } else { '-' }
        $lines.Add(('{0,16}  C:\{1}  [{2}]' -f $size, $row.Location, $row.Status))
    }
    $lines.Add('Use Windows Storage settings to review usage across the drive. Logical sizes can differ from allocated or reclaimable space.')
    $lines.Add('Review cleanup candidates with the owner. Leave paging, hibernation and Windows servicing files to Windows.')
} catch {
    $lines.Add("Diagnostic unavailable or incomplete: $($_.Exception.Message)")
}

# Keep the findings visible even if the disk is too full to save the report.
$lines | ForEach-Object { Write-Host $_ }
$directory = Get-HelpdeskLogDirectory
$null = New-Item -Path $directory -ItemType Directory -Force
$name = 'CDriveSpace_{0}_{1}_{2}' -f [Environment]::MachineName, $now.ToString('yyyyMMdd-HHmmss'), [guid]::NewGuid().ToString('N').Substring(0,8)
if ($TicketId) { $name += "_$TicketId" }
$report = Join-Path $directory "$name.txt"
$lines | Out-File -LiteralPath $report -Encoding UTF8
Write-Host "Report saved to $report"
