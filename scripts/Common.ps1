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

function Get-CurrentSessionId {
    [System.Diagnostics.Process]::GetCurrentProcess().SessionId
}

function Stop-SessionProcess {
    # Stops matching processes in this Windows session only. On shared Citrix/RDS hosts,
    # other users' sessions must be left alone, even when running elevated.
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string[]]$Name)

    $sessionId = Get-CurrentSessionId
    foreach ($process in @(Get-Process -Name $Name -ErrorAction SilentlyContinue | Where-Object { $_.SessionId -eq $sessionId })) {
        Write-Verbose "Stopping $($process.ProcessName) (PID $($process.Id)) in session $sessionId"
        try {
            Stop-Process -Id $process.Id -Force -ErrorAction Stop
        } catch {
            # A process that exited on its own between listing and stopping is fine.
            $process.Refresh()
            if (-not $process.HasExited) { throw }
        }
    }
}

function Get-CurrentAccountName {
    try { [System.Security.Principal.WindowsIdentity]::GetCurrent().Name } catch { $null }
}

function Get-SessionDesktopUser {
    # The owner of explorer.exe in this session is the person signed in at this desktop.
    try {
        $sessionId = Get-CurrentSessionId
        $shell = Get-CimInstance -ClassName Win32_Process -Filter "Name = 'explorer.exe' AND SessionId = $sessionId" -ErrorAction Stop |
            Select-Object -First 1
        if (-not $shell) { return $null }
        $owner = Invoke-CimMethod -InputObject $shell -MethodName GetOwner -ErrorAction Stop
        if ($owner.ReturnValue -ne 0 -or -not $owner.User) { return $null }
        if ($owner.Domain) { return '{0}\{1}' -f $owner.Domain, $owner.User }
        return $owner.User
    } catch {
        Write-Verbose "Could not identify the desktop user: $($_.Exception.Message)"
        return $null
    }
}

function Assert-SessionUserContext {
    # User-profile repairs change the profile of the account running PowerShell. If an analyst
    # starts PowerShell as a separate admin account, that is the admin's profile, not the user's.
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Operation)

    $running = Get-CurrentAccountName
    $desktop = Get-SessionDesktopUser
    if (-not $running -or -not $desktop) {
        Write-Warning "$Operation changes the profile of the account running PowerShell. Could not confirm that this is the signed-in user; continue only if it is."
        return
    }
    if ($running -ne $desktop) {
        throw "$Operation would change the profile of $running, but $desktop is signed in to this session. Run it from $desktop's own PowerShell session, without 'Run as different user'."
    }
}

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
