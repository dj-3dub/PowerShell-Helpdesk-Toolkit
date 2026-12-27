<#
.SYNOPSIS
    Repairs the Windows network stack (DNS flush, Winsock reset, IP renew).

.DESCRIPTION
    Runs a set of network troubleshooting commands used by helpdesk teams. Requires an
    elevated PowerShell. Releasing the IP address drops the network for a moment, which
    also disconnects remote-control and RDP sessions.

    Once the release has started, renew always runs, even if the release reports an
    error, so the machine is not left without an address. Release and renew report
    non-zero exit codes when any adapter fails (for example, one with its cable
    unplugged), so their exit codes are recorded as warnings, not treated as failures.

    The TCP/IP reset is handled the same way. On Windows 10 and 11, "netsh int ip reset"
    often exits with code 1 because Windows denies access to one protected registry key,
    even though the other components were reset. When that is the only failure netsh
    reports, the repair finishes normally with a note. Any other failure is a warning that
    includes the lines netsh did not mark as OK. The check reads netsh's English text, so
    Windows in another language shows the warning instead.

.EXAMPLE
    .\Repair-NetworkStack.ps1 -Verbose
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param()

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# Load common utilities
. (Join-Path $PSScriptRoot 'Common.ps1')

function Invoke-NetworkRepairStep {
    param(
        [Parameter(Mandatory = $true)][string]$Program,
        [string[]]$Arguments = @(),
        [switch]$AllowFailure,
        # A failure message matching this pattern is returned without showing a warning.
        [string]$ExpectedFailure
    )
    $step = "$Program $($Arguments -join ' ')"
    Write-Verbose "Running $step"
    $output = @(& $Program @Arguments)
    $code = $LASTEXITCODE
    if ($code -ne 0) {
        # netsh says which component failed and why. ipconfig lists every adapter, so leave it out.
        $detail = ''
        if ($Program -eq 'netsh') {
            $lines = @($output | ForEach-Object { "$_".Trim() } | Where-Object { $_ -and $_ -notmatch 'OK!$' })
            if ($lines.Count -gt 0) { $detail = " Output: $($lines -join ' ')" }
        }
        if (-not $AllowFailure) { throw "$step failed with exit code $code.$detail" }
        $message = "$step exited with code $code.$detail"
        if ($ExpectedFailure -and $message -match $ExpectedFailure) { Write-Verbose $message }
        else { Write-Warning $message }
        return $message
    }
}

try {
    if (-not (Test-HelpdeskElevated)) {
        throw "Network stack repair needs an elevated PowerShell (Run as administrator)."
    }

    if ($PSCmdlet.ShouldProcess("Network Interfaces", "Flush DNS, Reset Winsock, Renew IP")) {
        Invoke-NetworkRepairStep ipconfig /flushdns
        Invoke-NetworkRepairStep netsh @('winsock', 'reset')

        $warnings = [Collections.Generic.List[string]]::new()
        # The common denial on Windows 10 and 11 (see the description above): one item, which
        # netsh prints without a name. A named or second failure does not match.
        $knownDenial = 'exited with code 1\. Output: Resetting\s*, failed\. Access is denied\.( Restart the computer to complete this action\.)?$'
        $note = ''
        $result = Invoke-NetworkRepairStep netsh @('int', 'ip', 'reset') -AllowFailure -ExpectedFailure $knownDenial
        if ($result -match $knownDenial) { $note = $result }
        elseif ($result) { $warnings.Add($result) }

        try {
            $result = Invoke-NetworkRepairStep ipconfig /release -AllowFailure
            if ($result) { $warnings.Add($result) }
        } finally {
            # Never leave the machine without an address because release failed part-way.
            $result = Invoke-NetworkRepairStep ipconfig /renew -AllowFailure
            if ($result) { $warnings.Add($result) }
        }

        if ($warnings.Count -gt 0) {
            Write-AuditLog -Severity WARNING -Action "RepairNetworkStack" -Message "Repaired the local network stack with warnings. Check the adapter has an address (ipconfig)." -Details ((@($note) + $warnings | Where-Object { $_ }) -join ' ')
            Write-Host "Network stack repair finished with warnings. Run 'ipconfig' to check the adapter has an address, then restart the PC to finish the reset." -ForegroundColor Yellow
        } elseif ($note) {
            Write-AuditLog -Severity INFO -Action "RepairNetworkStack" -Message "Repaired the local network stack. Windows blocked the reset of one protected item, which is common." -Details $note
            Write-Host "Network stack repair complete. Windows blocked the reset of one protected item, which is common and usually harmless. Restart the PC to finish." -ForegroundColor Green
        } else {
            Write-AuditLog -Severity INFO -Action "RepairNetworkStack" -Message "Successfully repaired the local network stack (DNS flushed, Winsock/TCP reset, IP renewed)."
            Write-Host "Network stack repair complete. A reboot may be required." -ForegroundColor Green
        }
    }
}
catch {
    Write-AuditLog -Severity ERROR -Action "RepairNetworkStack" -Message "Failed to repair network stack." -Details $_.Exception.Message -ErrorAction Continue
    throw
}
