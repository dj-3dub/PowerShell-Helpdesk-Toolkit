# Common.ps1 - Central utilities and logging helper for PowerShell Helpdesk Toolkit
# Ensures secure, auditable, and governance-compliant operations.

# Correct calculation of repository root (PSScriptRoot is scripts/)
if ($PSScriptRoot) {
    $global:RepoRoot = Split-Path -Path $PSScriptRoot -Parent
} else {
    $scriptDir = Split-Path -Path $MyInvocation.MyCommand.Path -Parent
    $global:RepoRoot = Split-Path -Path $scriptDir -Parent
}

function Get-HelpdeskLogDirectory {
    Join-Path $global:RepoRoot 'out\HelpdeskLogs'
}

$global:AuditLogPath = Join-Path (Get-HelpdeskLogDirectory) 'audit.log'

function Test-TcpPort([string]$ComputerName, [int]$Port, [int]$TimeoutMs = 2000) {
    $client = New-Object System.Net.Sockets.TcpClient
    try {
        $connection = $client.BeginConnect($ComputerName, $Port, $null, $null)
        if (-not $connection.AsyncWaitHandle.WaitOne($TimeoutMs)) { return $false }
        $client.EndConnect($connection)
        return $true
    } catch {
        return $false
    } finally {
        $client.Close()
    }
}

function Get-HelpdeskADUser {
    # Get-ADUser -Identity does not accept a UPN or DOMAIN\user, so resolve those forms first.
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Identity,
        [string[]]$Properties = @('Enabled')
    )

    $value = $Identity.Trim()
    if ($value -match '@') {
        $escaped = $value -replace "'", "''"
        $users = @(Get-ADUser -Filter "UserPrincipalName -eq '$escaped'" -Properties $Properties -ErrorAction Stop)
        if ($users.Count -eq 0) { throw "No AD user found with UPN '$value'." }
        if ($users.Count -gt 1) { throw "More than one AD user has UPN '$value'." }
        return $users[0]
    }
    if ($value -match '\\') { $value = $value.Split('\')[-1] }
    Get-ADUser -Identity $value -Properties $Properties -ErrorAction Stop
}

function Write-AuditLog {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [ValidateSet('INFO', 'WARNING', 'ERROR')]
        [string]$Severity,

        [Parameter(Mandatory = $true)]
        [string]$Action,

        [Parameter(Mandatory = $true)]
        [string]$Message,

        [Parameter(Mandatory = $false)]
        [string]$Details = ''
    )

    $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
    $username = $env:USERNAME
    if (-not $username) { $username = "SYSTEM" }
    $computer = $env:COMPUTERNAME
    if (-not $computer) { $computer = "localhost" }

    $scriptName = $MyInvocation.ScriptName
    if (-not $scriptName) {
        $scriptName = "Interactive/CLI"
    } else {
        $scriptName = Split-Path $scriptName -Leaf
    }

    # Format standard entry
    $logEntry = "[{0}] [{1}] [{2}\{3}] [{4} / {5}] {6}" -f $timestamp, $Severity, $computer, $username, $scriptName, $Action, $Message
    if (-not [string]::IsNullOrWhiteSpace($Details)) {
        $logEntry += " | Details: $Details"
    }

    # 1. Log to local file
    try {
        $null = New-Item -Path (Split-Path $global:AuditLogPath -Parent) -ItemType Directory -Force -ErrorAction Stop
        $logEntry | Out-File -LiteralPath $global:AuditLogPath -Append -Encoding UTF8 -ErrorAction Stop
    } catch {
        Write-Warning "Could not write audit file '$global:AuditLogPath': $($_.Exception.Message)"
    }

    if ($env:OS -eq 'Windows_NT') {
        try {
            $source = 'PowerShellHelpdeskToolkit'
            if (-not [System.Diagnostics.EventLog]::SourceExists($source)) {
                [System.Diagnostics.EventLog]::CreateEventSource($source, 'Application')
            }
            $entryType = @{ INFO = 'Information'; WARNING = 'Warning'; ERROR = 'Error' }[$Severity]
            [System.Diagnostics.EventLog]::WriteEntry($source, $logEntry, $entryType, 1000)
        } catch {
            Write-Warning "Could not write Application event log: $($_.Exception.Message)"
        }
    }

    # Output to console
    switch ($Severity) {
        'INFO' {
            Write-Verbose $logEntry
        }
        'WARNING' {
            Write-Warning "${Action}: ${Message}"
        }
        'ERROR' {
            # Report without terminating the caller, which is usually already in a catch block.
            Write-Error "${Action}: ${Message}" -ErrorAction Continue
        }
    }
}
