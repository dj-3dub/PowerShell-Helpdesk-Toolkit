<#
.SYNOPSIS
  Triage a Company Portal app install or a stalled Windows Autopilot setup.
.DESCRIPTION
  Reads local evidence on the affected Windows endpoint. Times are endpoint local time.
  With an incident time, searches one hour either side. Otherwise searches the last 24 hours.
.EXAMPLE
  .\Test-IntuneDeployment.ps1 -AppName 'Contoso Desktop' -IncidentTime '2026-11-10 09:30'
.EXAMPLE
  .\Test-IntuneDeployment.ps1 -Setup -CollectAutopilotBundle
#>
[CmdletBinding(DefaultParameterSetName='App')]
param(
    [Parameter(Mandatory, ParameterSetName='App')]
    [ValidateNotNullOrEmpty()][string]$AppName,
    [Parameter(Mandatory, ParameterSetName='Setup')][switch]$Setup,
    [Parameter(ParameterSetName='Setup')][switch]$CollectAutopilotBundle,
    [datetime]$IncidentTime,
    [ValidatePattern('\A[A-Za-z0-9_-]{1,64}\z')][string]$TicketId
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Common.ps1')

function Get-LatestMdmEvent([hashtable]$Filter) {
    try {
        Get-WinEvent -FilterHashtable $Filter -MaxEvents 1 -ErrorAction Stop
    } catch {
        if ($_.FullyQualifiedErrorId -notlike 'NoMatchingEventsFound*') { throw }
    }
}

function Get-AppLogEvidence([string]$Path, [string]$SearchText, [datetime]$Start, [datetime]$End) {
    # Only emit timestamps, record type and numeric codes. Log text can contain deployment arguments.
    $share = [IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete
    $stream = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, $share)
    try {
        $reader = [IO.StreamReader]::new($stream)
        while ($null -ne ($line = $reader.ReadLine())) {
            if ($line.IndexOf($SearchText, [StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
            if ($line -notmatch '<!\[LOG\[(?<message>.*?)\]LOG\]!><time="(?<clock>\d{1,2}:\d{2}:\d{2})(?:\.\d+)?(?:[+-]\d+)?"\s+date="(?<date>[^"]+)"') { continue }
            $message = $Matches.message
            if ($message.IndexOf($SearchText, [StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
            $stamp = [datetime]::MinValue
            if (-not [datetime]::TryParseExact("$($Matches.date) $($Matches.clock)", 'M-d-yyyy H:mm:ss',
                [cultureinfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$stamp)) { continue }
            if ($stamp -lt $Start -or $stamp -gt $End) { continue }

            $code = 'unavailable'
            if ($message -match '(?i)\b(?:error(?:\s*code)?|exit\s*code|hresult)\s*[:=]?\s*(-?0x[0-9a-f]+|-?\d+)\b') {
                $code = $Matches[1]
            }
            [pscustomobject]@{
                Time = $stamp
                Source = [IO.Path]::GetFileName($Path)
                ErrorRecord = ($line -match '\btype="3"' -or $message -match '(?i)\b(failed|failure)\b')
                Code = $code
            }
        }
    } finally {
        $stream.Dispose()
    }
}

$now = Get-Date
$start = $now.AddHours(-24)
$end = $now
if ($PSBoundParameters.ContainsKey('IncidentTime')) {
    $start = $IncidentTime.AddHours(-1)
    $end = $IncidentTime.AddHours(1)
}
$directory = Get-HelpdeskLogDirectory
$null = New-Item -Path $directory -ItemType Directory -Force
$base = 'IntuneDiag_{0}_{1}_{2}' -f [Environment]::MachineName, $now.ToString('yyyyMMdd-HHmmss'), [guid]::NewGuid().ToString('N').Substring(0,8)
if ($TicketId) { $base += "_$TicketId" }
$report = Join-Path $directory "$base.txt"

function Write-ReportLine([string]$Line) {
    $Line | Out-File -LiteralPath $report -Append -Encoding UTF8
    Write-Host $Line
}

Write-ReportLine "Device: $([Environment]::MachineName)"
Write-ReportLine "Local evidence window: $($start.ToString('s')) through $($end.ToString('s'))"
if ($Setup) { Write-ReportLine 'Scenario: stalled Autopilot setup' }
else { Write-ReportLine "Application search: $AppName" }

$channel = 'Microsoft-Windows-DeviceManagement-Enterprise-Diagnostics-Provider/Admin'
try {
    $event = Get-LatestMdmEvent @{ LogName=$channel; Id=75,76; EndTime=$end }
    if ($event) {
        $outcome = if ($event.Id -eq 75) { 'succeeded' } else { 'failed' }
        Write-ReportLine "Latest recorded MDM auto-enrollment attempt through window end: $outcome at $($event.TimeCreated.ToString('s')) (event $($event.Id))."
    } else { Write-ReportLine 'No historical auto-enrollment event 75 or 76 found through the window end.' }
} catch { Write-ReportLine "Auto-enrollment evidence unavailable: $($_.Exception.Message)" }
try {
    $event = Get-LatestMdmEvent @{ LogName=$channel; StartTime=$start; EndTime=$end }
    if ($event) {
        Write-ReportLine "Latest MDM event in window: $($event.TimeCreated.ToString('s')), ID $($event.Id), level $($event.LevelDisplayName)."
    } else { Write-ReportLine 'No MDM admin events in the incident window.' }
} catch { Write-ReportLine "MDM event channel unavailable: $($_.Exception.Message)" }

if ($Setup) {
    Write-ReportLine 'Tenant check: match the device serial number to its Autopilot record. Check profile assignment, Enrollment Status Page phase and blocking app installation status.'
    if ($CollectAutopilotBundle) {
        $cab = Join-Path $directory "$base.cab"
        try {
            & MdmDiagnosticsTool.exe -area Autopilot -cab $cab | Out-Null
            if ($LASTEXITCODE -ne 0) { throw "MdmDiagnosticsTool exited with code $LASTEXITCODE." }
            if ((Get-Item -LiteralPath $cab).Length -le 0) { throw 'The diagnostic CAB is empty.' }
            Write-ReportLine "Autopilot diagnostic CAB: $cab"
        } catch { Write-ReportLine "Autopilot CAB collection failed: $($_.Exception.Message)" }
    }
} else {
    try {
        $service = Get-Service -Name IntuneManagementExtension -ErrorAction Stop
        Write-ReportLine "Intune Management Extension service: $($service.Status)"
    } catch { Write-ReportLine "Intune Management Extension service unavailable: $($_.Exception.Message)" }

    $lastRecord = $null
    $lastError = $null
    foreach ($file in 'AppWorkload.log','AppActionProcessor.log','IntuneManagementExtension.log') {
        try {
            $path = Join-Path $env:ProgramData "Microsoft\IntuneManagementExtension\Logs\$file"
            Get-AppLogEvidence $path $AppName $start $end | ForEach-Object {
                if ($null -eq $lastRecord -or $_.Time -gt $lastRecord.Time) { $lastRecord = $_ }
                if ($_.ErrorRecord -and ($null -eq $lastError -or $_.Time -gt $lastError.Time)) { $lastError = $_ }
            }
        } catch { Write-ReportLine "Could not read ${file}: $($_.Exception.Message)" }
    }
    if ($lastRecord) {
        Write-ReportLine "Latest matching app record: $($lastRecord.Time.ToString('s')) in $($lastRecord.Source). Reported code: $($lastRecord.Code)"
    }
    if ($lastError) {
        Write-ReportLine "Latest matching error: $($lastError.Time.ToString('s')) in $($lastError.Source). Reported code: $($lastError.Code)"
    } else {
        Write-ReportLine 'No matching error found in the readable current Win32 app logs. Records may use the Intune app ID or reside in older logs.'
    }
    Write-ReportLine 'Tenant check: verify app assignment, exclusions, device filters and requirements for the affected user/device. Check device install status, detection result, last check-in and compliance in Intune.'
}
Write-ReportLine "Report: $report"
