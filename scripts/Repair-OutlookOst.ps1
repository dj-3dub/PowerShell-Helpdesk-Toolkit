<#
.SYNOPSIS
    Rebuilds Outlook OST files by renaming them so Outlook downloads a fresh copy.

.DESCRIPTION
    Common Outlook fix for slowness, sync issues, or OST corruption:

      - Locates OST files under the current user's profile
      - Optionally filters OSTs by Identity (e.g. UPN/email substring)
      - Closes Outlook in this Windows session
      - Optionally copies each OST to a backup folder first
      - Renames each OST to <name>.rebuilt-<timestamp> so Outlook rebuilds it

    The renamed OST stays in place, so the original data is kept even without -Backup.
    scanpst.exe is not used: Microsoft supports it for PST files, not OST files.

    Run in the affected user's own session. The script refuses to run when PowerShell
    was started as a different account than the signed-in user.

.PARAMETER Identity
    Optional string to filter OST file names. For example, pass part of the user's
    UPN or email address. If omitted, all OST files under the Outlook data path
    are processed.

.PARAMETER Backup
    If specified, copies OST files into out\OutlookOstRepair\<session>\backups before
    renaming. An OST whose backup fails is not renamed.

.EXAMPLE
    .\Repair-OutlookOst.ps1 -Verbose

.EXAMPLE
    .\Repair-OutlookOst.ps1 -Identity 'user@contoso.com' -Backup -Verbose

.EXAMPLE
    .\Repair-OutlookOst.ps1 -WhatIf
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [Parameter(Mandatory = $false)]
    [string]$Identity,

    [Parameter(Mandatory = $false)]
    [switch]$Backup
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# Load common utilities
. (Join-Path $PSScriptRoot 'Common.ps1')

Write-Verbose "Starting Outlook OST rebuild. Identity='$Identity', Backup=$Backup"

$outputRoot  = Join-Path $global:RepoRoot 'out\OutlookOstRepair'
$sessionTs   = Get-Date -Format 'yyyyMMdd-HHmmss'
$sessionRoot = Join-Path $outputRoot ("Session_{0}_{1}" -f $env:COMPUTERNAME, $sessionTs)
$backupsRoot = Join-Path $sessionRoot 'backups'
$logsRoot    = Join-Path $sessionRoot 'logs'

foreach ($folder in $backupsRoot, $logsRoot) {
    $null = New-Item -Path $folder -ItemType Directory -Force -WhatIf:$false
}

function Write-Log {
    param([Parameter(Mandatory = $true)][string]$Message)
    $logPath = Join-Path $logsRoot 'Repair-OutlookOst.log'
    $entry = "[{0}] {1}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Message
    $entry | Out-File -FilePath $logPath -Encoding UTF8 -Append -WhatIf:$false
}

try {
    Assert-SessionUserContext -Operation 'Outlook OST rebuild'
} catch {
    Write-AuditLog -Severity ERROR -Action "RepairOutlookOst" -Message "Refused Outlook OST rebuild." -Details $_.Exception.Message
    throw
}

Write-Log "=== Outlook OST rebuild started (Identity='$Identity', Backup=$Backup) ==="

# --- Locate OST files ---
$outlookDataPath = Join-Path $env:LOCALAPPDATA 'Microsoft\Outlook'
Write-Verbose "Outlook data path: $outlookDataPath"

if (-not (Test-Path -LiteralPath $outlookDataPath)) {
    Write-Warning "Outlook data path not found at '$outlookDataPath'. No OST files to process."
    Write-Log "Outlook data path not found. Exiting."
    return
}

$targetOsts = @(Get-ChildItem -LiteralPath $outlookDataPath -Filter '*.ost' -File -Recurse -ErrorAction SilentlyContinue)
if ($Identity) {
    $targetOsts = @($targetOsts | Where-Object { $_.FullName -like "*$Identity*" })
}

if ($targetOsts.Count -eq 0) {
    $reason = if ($Identity) { "matched Identity filter '$Identity'" } else { "found under '$outlookDataPath'" }
    Write-Warning "No OST files $reason."
    Write-Log "No OST files $reason. Exiting."
    return
}

Write-Host "=== OST files to process ===" -ForegroundColor Cyan
$targetOsts | ForEach-Object { Write-Host (" - {0}" -f $_.FullName) }
Write-Log ("OST files to process:`n" + ($targetOsts.FullName -join "`n"))

# Outlook holds its OST files open, so it must be closed before they can be copied or renamed.
if ($PSCmdlet.ShouldProcess('Outlook', 'Close Outlook in this session')) {
    Stop-SessionProcess -Name outlook
    # Give Outlook a moment to release file handles.
    Start-Sleep -Seconds 2
}

# --- Process each OST ---
$rebuilt = [Collections.Generic.List[string]]::new()
$failed  = [Collections.Generic.List[string]]::new()

foreach ($ost in $targetOsts) {
    Write-Host ""
    Write-Host ("Processing OST: {0}" -f $ost.FullName) -ForegroundColor Cyan
    Write-Log ("Processing OST: {0}" -f $ost.FullName)

    if ($Backup) {
        $backupPath = Join-Path $backupsRoot ("{0}_{1}.bak" -f $ost.Name, $sessionTs)
        if ($PSCmdlet.ShouldProcess($ost.FullName, "Back up OST to $backupPath")) {
            try {
                Copy-Item -LiteralPath $ost.FullName -Destination $backupPath -Force -ErrorAction Stop
                Write-Log ("Backed up to: {0}" -f $backupPath)
            } catch {
                Write-Warning "Backup failed, so this OST was not renamed: $($_.Exception.Message)"
                Write-Log ("Backup failed; skipped rename: {0}" -f $_.Exception.Message)
                $failed.Add("$($ost.FullName) (backup failed: $($_.Exception.Message))")
                continue
            }
        }
    }

    $newName = "{0}.rebuilt-{1}" -f $ost.Name, $sessionTs
    $newPath = Join-Path $ost.DirectoryName $newName
    if ($PSCmdlet.ShouldProcess($ost.FullName, "Rename OST to $newName (force rebuild)")) {
        try {
            Rename-Item -LiteralPath $ost.FullName -NewName $newName -ErrorAction Stop
            Write-Host ("OST renamed to '{0}'. Outlook will rebuild it on next launch." -f $newPath) -ForegroundColor Green
            Write-Log ("OST renamed successfully to: {0}" -f $newPath)
            $rebuilt.Add($ost.FullName)
        } catch {
            Write-Warning "Failed to rename OST: $($_.Exception.Message)"
            Write-Log ("Failed to rename OST: {0}" -f $_.Exception.Message)
            $failed.Add("$($ost.FullName) (rename failed: $($_.Exception.Message))")
        }
    }
}

Write-Host ""
Write-Log ("Outlook OST rebuild finished. Renamed: {0}. Failed: {1}." -f $rebuilt.Count, $failed.Count)
if ($failed.Count -gt 0) {
    Write-AuditLog -Severity WARNING -Action "RepairOutlookOst" -Message ("Renamed {0} of {1} OST file(s); {2} failed. Session root: {3}" -f $rebuilt.Count, $targetOsts.Count, $failed.Count, $sessionRoot) -Details ($failed -join '; ')
    Write-Host "Outlook OST rebuild finished with failures. Logs at: $logsRoot" -ForegroundColor Yellow
} elseif ($rebuilt.Count -gt 0) {
    Write-AuditLog -Severity INFO -Action "RepairOutlookOst" -Message ("Renamed {0} OST file(s) for rebuild. Session root: {1}" -f $rebuilt.Count, $sessionRoot)
    Write-Host "Outlook OST rebuild complete. Logs at: $logsRoot" -ForegroundColor Green
}
