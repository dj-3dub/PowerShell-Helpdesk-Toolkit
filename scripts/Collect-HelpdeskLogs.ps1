<#
.SYNOPSIS
    Collects common helpdesk logs and diagnostics into a ZIP file.

.DESCRIPTION
    Gathers:
      - System & Application event logs (last N hours)
      - System info
      - Network configuration and basic connectivity tests
      - Installed programs list
      - Microsoft Teams logs (if present)

    Outputs a ZIP file under out\HelpdeskLogs in the repo root.

.PARAMETER Hours
    Lookback window for event logs. Default: 24.

.PARAMETER TicketId
    Optional helpdesk ticket ID to include in the ZIP name.

.PARAMETER OutputRoot
    Optional override for output root folder. Default is repoRoot\out\HelpdeskLogs.

.EXAMPLE
    .\Collect-HelpdeskLogs.ps1 -Verbose
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [int]$Hours = 24,

    [Parameter(Mandatory = $false)]
    [string]$TicketId,

    [Parameter(Mandatory = $false)]
    [string]$OutputRoot
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

. (Join-Path $PSScriptRoot 'Common.ps1')

if (-not $OutputRoot) {
    $OutputRoot = Get-HelpdeskLogDirectory
}

$null = New-Item -Path $OutputRoot -ItemType Directory -Force -ErrorAction SilentlyContinue

$collectionId = '{0}-{1}' -f (Get-Date -Format 'yyyyMMdd-HHmmss'), [guid]::NewGuid().ToString('N')
$sessionName = "HelpdeskLogs_{0}_{1}" -f $env:COMPUTERNAME, $collectionId
$sessionRoot = Join-Path $OutputRoot $sessionName

Write-Verbose "Session folder: $sessionRoot"
$null = New-Item -Path $sessionRoot -ItemType Directory -Force -ErrorAction SilentlyContinue

$systemDir  = Join-Path $sessionRoot 'system'
$networkDir = Join-Path $sessionRoot 'network'
$appsDir    = Join-Path $sessionRoot 'apps'

$null = New-Item -Path $systemDir  -ItemType Directory -Force
$null = New-Item -Path $networkDir -ItemType Directory -Force
$null = New-Item -Path $appsDir    -ItemType Directory -Force

# --- System info ---
Write-Verbose "Collecting system information..."
systeminfo | Out-File -FilePath (Join-Path $systemDir 'systeminfo.txt') -Encoding UTF8

$since = (Get-Date).AddHours(-[math]::Abs($Hours))
Write-Verbose "Exporting event logs since $since..."

function Get-ChannelEvents([string]$LogName, [datetime]$StartTime) {
    try {
        Get-WinEvent -FilterHashtable @{ LogName = $LogName; StartTime = $StartTime } -ErrorAction Stop
    } catch {
        # An accessible channel with no matching events produces an empty export.
        if ($_.FullyQualifiedErrorId -notlike 'NoMatchingEventsFound,*') { throw }
    }
}

$eventFailures = @()
foreach ($channel in 'System', 'Application') {
    $eventFile = Join-Path $systemDir "${channel}Events.xml"
    try {
        Get-ChannelEvents -LogName $channel -StartTime $since |
            Export-Clixml -LiteralPath $eventFile -ErrorAction Stop
    } catch {
        $eventFailures += "Failed to export $channel event log: $($_.Exception.Message)"
        if (Test-Path -LiteralPath $eventFile) { Remove-Item -LiteralPath $eventFile -Force }
    }
}

# --- Network info ---
Write-Verbose "Collecting network diagnostics..."

ipconfig /all | Out-File -FilePath (Join-Path $networkDir 'ipconfig_all.txt') -Encoding UTF8

try {
    ping 8.8.8.8 -n 4 | Out-File -FilePath (Join-Path $networkDir 'ping_8.8.8.8.txt')
}
catch {
    Write-Warning "Ping test failed: $($_.Exception.Message)"
}

# --- Installed applications ---
Write-Verbose "Collecting installed programs list..."

$installed = @()

$paths = @(
    'HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*',
    'HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*'
)

foreach ($path in $paths) {
    try {
        $installed += Get-ItemProperty -Path $path -ErrorAction SilentlyContinue
    }
    catch {
        Write-Warning "Failed to read ${path}: $($_.Exception.Message)"
    }
}

$installed |
    Select-Object DisplayName, DisplayVersion, Publisher, InstallDate |
    Where-Object { $_.DisplayName } |
    Sort-Object DisplayName |
    Export-Csv -Path (Join-Path $appsDir 'InstalledPrograms.csv') -NoTypeInformation -Encoding UTF8

# --- Teams logs ---
$teamsLog = Join-Path $env:APPDATA 'Microsoft\Teams\logs.txt'
if (Test-Path $teamsLog) {
    Copy-Item $teamsLog -Destination (Join-Path $appsDir 'Teams_logs.txt') -ErrorAction SilentlyContinue
}

# --- Create ZIP ---
$zipName = if ($TicketId) {
    "HelpdeskLogs_{0}_{1}_{2}.zip" -f $TicketId, $env:COMPUTERNAME, $collectionId
}
else {
    "HelpdeskLogs_{0}_{1}.zip" -f $env:COMPUTERNAME, $collectionId
}

if ($eventFailures.Count) {
    $zipName = [IO.Path]::GetFileNameWithoutExtension($zipName) + '-partial.zip'
    $eventFailures | Set-Content -LiteralPath (Join-Path $sessionRoot 'CollectionErrors.txt') -Encoding UTF8
}

$zipPath = Join-Path $OutputRoot $zipName

Write-Verbose "Creating ZIP archive: $zipPath"

Compress-Archive -Path (Join-Path $sessionRoot '*') -DestinationPath $zipPath -ErrorAction Stop

if ($eventFailures.Count) {
    Write-Warning "Partial helpdesk bundle saved to $zipPath. $($eventFailures -join ' ')"
} else {
    Write-Host "Helpdesk logs collected: $zipPath" -ForegroundColor Green
}
