[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [switch]$Restart
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# Load common utilities
. (Join-Path $PSScriptRoot 'Common.ps1')

try {
    Assert-SessionUserContext -Operation 'Teams cache reset'

    $classicCache = Join-Path $env:APPDATA 'Microsoft\Teams'
    $modernCache = Join-Path $env:LOCALAPPDATA 'Packages\MSTeams_8wekyb3d8bbwe\LocalCache\Microsoft\MSTeams'
    $installation = Join-Path $env:LOCALAPPDATA 'Microsoft\Teams'
    if ([IO.Path]::GetFullPath($classicCache) -eq [IO.Path]::GetFullPath($installation)) {
        throw "The classic Teams cache path resolves to the installation directory."
    }

    $sessionId = [System.Diagnostics.Process]::GetCurrentProcess().SessionId
    $cleared = @()
    foreach ($client in @(
        @{ Name = 'ms-teams'; Cache = $modernCache }
        @{ Name = 'Teams'; Cache = $classicCache }
    )) {
        if (-not (Test-Path -LiteralPath $client.Cache -PathType Container)) { continue }
        if (-not $PSCmdlet.ShouldProcess($client.Cache, "Close $($client.Name) and clear cache contents")) { continue }

        Get-Process -Name $client.Name -ErrorAction SilentlyContinue |
            Where-Object { $_.SessionId -eq $sessionId } | Stop-Process -Force
        Get-ChildItem -LiteralPath $client.Cache -Force | ForEach-Object {
            Remove-Item -LiteralPath $_.FullName -Recurse -Force
        }
        $cleared += $client.Cache
    }

    if ($cleared.Count -eq 0) {
        Write-Verbose "No Teams cache was cleared."
        return
    }
    Write-AuditLog -Severity INFO -Action "ResetTeamsCache" -Message ("Cleared Teams cache contents in " + ($cleared -join ', '))
    Write-Host "Teams cache reset complete." -ForegroundColor Green

    if ($Restart) {
        if ($cleared -contains $modernCache) {
            $package = Get-AppxPackage -Name MSTeams -ErrorAction Stop
            if ($package) {
                Start-Process -FilePath (Join-Path $package.InstallLocation 'ms-teams.exe')
                return
            }
        }
        $launcher = Join-Path $installation 'Update.exe'
        if ($cleared -contains $classicCache -and (Test-Path -LiteralPath $launcher -PathType Leaf)) {
            Start-Process -FilePath $launcher -ArgumentList "--processStart Teams.exe"
        } else {
            Write-Warning "Could not find the Teams client to restart."
        }
    }
}
catch {
    Write-AuditLog -Severity ERROR -Action "ResetTeamsCache" -Message "Failed to reset Microsoft Teams cache." -Details $_.Exception.Message
    Write-Error "Failed to reset Microsoft Teams cache: $($_.Exception.Message)"
}
