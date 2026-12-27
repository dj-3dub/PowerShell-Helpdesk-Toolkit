<#
.SYNOPSIS
    Checks the Windows component store and system files, and repairs them.
.DESCRIPTION
    Scans the component store (DISM), repairs it if Windows says it can be repaired, then runs
    System File Checker (SFC), which takes its good copies from that store. Needs an elevated
    PowerShell and can take 30 minutes or more. With -WhatIf only the read-only scan runs.
.EXAMPLE
    .\Repair-SystemFiles.ps1 -TicketId INC123
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param([ValidatePattern('\A[A-Za-z0-9_-]{1,64}\z')][string]$TicketId)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Common.ps1')

$windows = if ($env:SystemRoot) { $env:SystemRoot } else { 'C:\Windows' }

function Invoke-SystemFileChecker {
    # Runs in this console so its progress stays visible.
    (Start-Process -FilePath (Join-Path $windows 'System32\sfc.exe') -ArgumentList '/scannow' -NoNewWindow -Wait -PassThru -WhatIf:$false).ExitCode
}
function Get-SfcLogLine([datetime]$Since) {
    # SFC prints in the Windows language, but its [SR] lines in CBS.log are always English.
    $stream = [IO.File]::Open((Join-Path $windows 'Logs\CBS\CBS.log'), 'Open', 'Read', 'ReadWrite, Delete')
    $reader = [IO.StreamReader]::new($stream)
    try {
        while ($null -ne ($line = $reader.ReadLine())) {
            if (-not $line.Contains('[SR]') -or $line.Length -lt 19) { continue }
            $when = [datetime]::MinValue
            $parsed = [datetime]::TryParseExact($line.Substring(0, 19), 'yyyy-MM-dd HH:mm:ss', [cultureinfo]::InvariantCulture, 'None', [ref]$when)
            if ($parsed -and $when -ge $Since) { $line }
        }
    } finally {
        $reader.Dispose()
    }
}

if (-not (Test-HelpdeskElevated)) { throw 'Repairing system files needs an elevated PowerShell. Open PowerShell as administrator and try again.' }

$findings = [Collections.Generic.List[string]]::new()
$skipped = [Collections.Generic.List[string]]::new()
$details = [Collections.Generic.List[string]]::new()
$action = 'RepairSystemFiles'

try {
    if (Test-Path -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending') {
        $findings.Add('Windows is waiting for a restart to finish earlier changes. Restart the PC, then run this again. Nothing was scanned or changed.')
        return
    }

    Write-Host 'Step 1 of 2: scanning the Windows component store. This can take several minutes.' -ForegroundColor Cyan
    $state = "$((Repair-WindowsImage -Online -ScanHealth -ErrorAction Stop).ImageHealthState)"
    $details.Add("Component store before repair: $state")
    if ($state -eq 'NonRepairable') {
        $findings.Add('The component store is damaged beyond repair. Do an in-place upgrade or reinstall Windows. SFC was not run, because it would use this store.')
        return
    }
    if ($state -eq 'Repairable' -and $PSCmdlet.ShouldProcess('Windows component store', 'Repair with DISM RestoreHealth')) {
        Write-Host 'Damage found. Repairing it, usually with files from Windows Update.' -ForegroundColor Cyan
        try {
            $result = Repair-WindowsImage -Online -RestoreHealth -ErrorAction Stop
        } catch {
            Write-AuditLog -Severity ERROR -Action $action -Message 'DISM could not repair the component store.' -Details $_.Exception.Message
            $findings.Add("DISM could not repair the component store: $($_.Exception.Message)")
            if ($_.Exception.HResult -eq 0x800f081f -or $_.Exception.Message -match '0x800f081f') { $findings.Add('It could not find the repair files. Check that the PC can reach Windows Update or WSUS, or use matching Windows installation media.') }
            $findings.Add('SFC was not run, because it would use the damaged store.')
            return
        }
        $state = "$($result.ImageHealthState)"
        $details.Add("Component store after repair: $state")
        Write-AuditLog -Severity INFO -Action $action -Message "Repaired the component store with DISM (state now $state)."
        $findings.Add($(if ($state -eq 'Healthy') { 'The component store was damaged and is now repaired.' } else { "The component store is still $state after the repair." }))
        if ($result.RestartNeeded) { $findings.Add('Restart the PC to finish the repair.') }
    } elseif ($state -eq 'Repairable') {
        $findings.Add('The component store is damaged and can be repaired. Nothing was changed.')
    }

    if ($PSCmdlet.ShouldProcess('Protected Windows files', 'Check and repair with SFC')) {
        Write-Host 'Step 2 of 2: checking Windows system files.' -ForegroundColor Cyan
        # Log times have no fractions of a second.
        $since = (Get-Date).AddSeconds(-1)
        $exitCode = Invoke-SystemFileChecker
        $details.Add("SFC exit code: $exitCode")
        try { $log = @(Get-SfcLogLine $since) }
        catch { $log = @(); $skipped.Add("The SFC result in CBS.log: $($_.Exception.Message)") }
        $failed = @($log | Where-Object { $_ -match 'Cannot repair member file' })
        $repaired = @($log | Where-Object { $_ -match 'Repairing (corrupted )?file|Repaired file' })
        $outcome = if ($failed.Count) { 'SFC found damaged system files it could not repair.' }
            elseif ($repaired.Count) { 'SFC found damaged system files and repaired them.' }
            elseif ($log | Where-Object { $_ -match 'Verify complete' }) { 'SFC found no damaged system files.' }
            else { "SFC's result could not be confirmed. Read its message in the console above." }
        $findings.Add($outcome)
        if ($failed.Count) { $findings.Add('Restart the PC and run this again. If the same files fail, plan an in-place upgrade.') }
        $lines = @(@($failed) + @($repaired) | Select-Object -First 20)
        if ($lines.Count) { $details.Add(''); $details.Add('From CBS.log (first 20)'); foreach ($line in $lines) { $details.Add("  $line") } }
        Write-AuditLog -Severity $(if ($failed.Count) { 'WARNING' } else { 'INFO' }) -Action $action -Message "Ran SFC. $outcome"
    }
} catch {
    Write-AuditLog -Severity ERROR -Action $action -Message 'System file repair stopped.' -Details $_.Exception.Message
    $findings.Add("Stopped before finishing: $($_.Exception.Message)")
    throw
} finally {
    Write-HelpdeskReport -Name 'SystemFiles' -Title 'Windows system file check and repair' -TicketId $TicketId -Finding $findings -Skipped $skipped -Detail $details
}
