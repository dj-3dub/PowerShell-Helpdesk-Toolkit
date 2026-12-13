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
        [switch]$AllowFailure
    )
    $step = "$Program $($Arguments -join ' ')"
    Write-Verbose "Running $step"
    & $Program @Arguments | Out-Null
    $code = $LASTEXITCODE
    if ($code -ne 0) {
        if (-not $AllowFailure) { throw "$step failed with exit code $code." }
        $message = "$step exited with code $code."
        Write-Warning $message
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
        Invoke-NetworkRepairStep netsh @('int', 'ip', 'reset')

        $warnings = [Collections.Generic.List[string]]::new()
        try {
            $result = Invoke-NetworkRepairStep ipconfig /release -AllowFailure
            if ($result) { $warnings.Add($result) }
        } finally {
            # Never leave the machine without an address because release failed part-way.
            $result = Invoke-NetworkRepairStep ipconfig /renew -AllowFailure
            if ($result) { $warnings.Add($result) }
        }

        if ($warnings.Count -gt 0) {
            Write-AuditLog -Severity WARNING -Action "RepairNetworkStack" -Message "Repaired the local network stack with warnings. Check the adapter has an address (ipconfig)." -Details ($warnings -join ' ')
            Write-Host "Network stack repair finished with warnings. Run 'ipconfig' to check the adapter has an address. A reboot may be required." -ForegroundColor Yellow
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
