[CmdletBinding(SupportsShouldProcess = $true)]
param()

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# Load common utilities
. (Join-Path $PSScriptRoot 'Common.ps1')

$services = @('wuauserv','bits','cryptsvc')
$systemRoot = if ($env:SystemRoot) { $env:SystemRoot } else { 'C:\Windows' }
$dist = Join-Path $systemRoot 'SoftwareDistribution'

try {
    if ($PSCmdlet.ShouldProcess("Windows Update Components", "Reset cache and restart services")) {
        foreach ($svc in $services) {
            Write-Verbose "Stopping service '$svc'..."
            if (Get-Service -Name $svc -ErrorAction SilentlyContinue) {
                Stop-Service -Name $svc -Force
            }
        }

        # Rename rather than delete, so the update history database (DataStore) can be recovered.
        $archived = $null
        if (Test-Path -LiteralPath $dist) {
            $archived = 'SoftwareDistribution.old-{0}' -f (Get-Date -Format 'yyyyMMdd-HHmmss')
            Write-Verbose "Renaming '$dist' to '$archived'..."
            Rename-Item -LiteralPath $dist -NewName $archived
        }

        foreach ($svc in $services) {
            Write-Verbose "Starting service '$svc'..."
            if (Get-Service -Name $svc -ErrorAction SilentlyContinue) {
                Start-Service -Name $svc
            }
        }

        $outcome = if ($archived) { "renamed SoftwareDistribution to $archived" } else { 'SoftwareDistribution was not present' }
        Write-AuditLog -Severity INFO -Action "RepairWindowsUpdate" -Message "Reset Windows Update components (stopped services, $outcome, restarted services)."
        Write-Host "Windows Update repair completed." -ForegroundColor Green
        if ($archived) {
            Write-Host "The previous folder is kept at $(Join-Path $systemRoot $archived). Delete it once updates install successfully." -ForegroundColor Yellow
        }
    }
}
catch {
    # Attempt to restart services in case of failure
    foreach ($svc in $services) {
        try {
            if (Get-Service -Name $svc -ErrorAction SilentlyContinue) {
                Start-Service -Name $svc -ErrorAction SilentlyContinue
            }
        } catch {}
    }
    
    Write-AuditLog -Severity ERROR -Action "RepairWindowsUpdate" -Message "Failed to repair Windows Update components." -Details $_.Exception.Message
    throw
}
