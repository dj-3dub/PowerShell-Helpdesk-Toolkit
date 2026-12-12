<#
.SYNOPSIS
    Repairs the Windows network stack (DNS flush, Winsock reset, IP renew).

.DESCRIPTION
    Runs a set of safe network troubleshooting commands used by helpdesk teams.

.EXAMPLE
    .\Repair-NetworkStack.ps1 -Verbose
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param()

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# Load common utilities
. (Join-Path $PSScriptRoot 'Common.ps1')

function Invoke-NetworkRepairStep([string]$Program, [string[]]$Arguments) {
    $step = "$Program $($Arguments -join ' ')"
    Write-Verbose "Running $step"
    & $Program @Arguments | Out-Null
    if ($LASTEXITCODE -ne 0) { throw "$step failed with exit code $LASTEXITCODE." }
}

try {
    if ($PSCmdlet.ShouldProcess("Network Interfaces", "Flush DNS, Reset Winsock, Renew IP")) {
        Invoke-NetworkRepairStep ipconfig /flushdns
        Invoke-NetworkRepairStep netsh @('winsock', 'reset')
        Invoke-NetworkRepairStep netsh @('int', 'ip', 'reset')
        Invoke-NetworkRepairStep ipconfig /release
        Invoke-NetworkRepairStep ipconfig /renew
        Write-AuditLog -Severity INFO -Action "RepairNetworkStack" -Message "Successfully repaired the local network stack (DNS flushed, Winsock/TCP reset, IP renewed)."
        Write-Host "Network stack repair complete. A reboot may be required." -ForegroundColor Green
    }
}
catch {
    Write-AuditLog -Severity ERROR -Action "RepairNetworkStack" -Message "Failed to repair network stack." -Details $_.Exception.Message -ErrorAction Continue
    throw
}
