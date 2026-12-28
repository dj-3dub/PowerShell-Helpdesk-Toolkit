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

function Test-HelpdeskRemoteSession {
    # True over Remote Desktop, where a firewall change can cut the connection.
    if ($env:OS -ne 'Windows_NT') { return $false }
    Add-Type -AssemblyName System.Windows.Forms
    [System.Windows.Forms.SystemInformation]::TerminalServerSession
}

function Get-HelpdeskSecurityProduct([string]$ClassName) {
    # Antivirus or firewall products registered with Windows. Windows Server doesn't keep this list.
    foreach ($product in @(Get-CimInstance -Namespace 'root/SecurityCenter2' -ClassName $ClassName -ErrorAction Stop)) {
        # Microsoft doesn't document productState. These bits are the commonly used reading of it.
        $state = [int64]$product.productState
        [pscustomobject]@{
            Name = "$($product.displayName)"
            Defender = "$($product.displayName)" -match '^(Windows|Microsoft) Defender'
            On = ($state -band 0xF000) -eq 0x1000
            Outdated = ($state -band 0xF0) -ne 0
        }
    }
}

function Get-HelpdeskProtectionPolicy {
    # Policy settings on this PC that turn off Microsoft Defender, part of it, or Windows Firewall.
    $defender = 'SOFTWARE\Policies\Microsoft\Windows Defender'
    $firewall = 'SOFTWARE\Policies\Microsoft\WindowsFirewall'
    foreach ($item in @(
        @{ Area = 'Defender'; Key = $defender; Off = 1; Names = @('DisableAntiSpyware', 'DisableAntiVirus') }
        @{ Area = 'Defender'; Key = "$defender\Real-Time Protection"; Off = 1; Names = @('DisableRealtimeMonitoring', 'DisableBehaviorMonitoring', 'DisableOnAccessProtection', 'DisableIOAVProtection', 'DisableScriptScanning') }
        @{ Area = 'Domain'; Key = "$firewall\DomainProfile"; Off = 0; Names = @('EnableFirewall') }
        @{ Area = 'Private'; Key = "$firewall\PrivateProfile"; Off = 0; Names = @('EnableFirewall') }
        # Older policies call the private profile "Standard".
        @{ Area = 'Private'; Key = "$firewall\StandardProfile"; Off = 0; Names = @('EnableFirewall') }
        @{ Area = 'Public'; Key = "$firewall\PublicProfile"; Off = 0; Names = @('EnableFirewall') }
    )) {
        foreach ($name in $item.Names) {
            $value = Get-HelpdeskRegistryValue "HKLM:\$($item.Key)" $name
            if ($null -ne $value -and $value -eq $item.Off) { [pscustomobject]@{ Area = $item.Area; Key = $item.Key; Name = $name; Value = $value } }
        }
    }
}

function Get-HelpdeskPCManager {
    # Says how an organization manages this PC, or returns nothing if it doesn't. A check that
    # fails counts as managed, so nobody removes a policy because of a guess.
    try {
        $computer = Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop
        if ($computer.PartOfDomain) { return "joined to the domain $($computer.Domain)" }
        $join = @(Invoke-HelpdeskCommand dsregcmd.exe '/status')
        if (-not ($join -match '^\s*AzureAdJoined\s*:\s*(YES|NO)\s*$')) { throw 'dsregcmd did not report the join state.' }
        if ($join -match '^\s*(AzureAdJoined|EnterpriseJoined)\s*:\s*YES\s*$') { return 'joined to Microsoft Entra' }
        $enrollments = 'HKLM:\SOFTWARE\Microsoft\Enrollments'
        foreach ($key in @(Get-HelpdeskRegistrySubkey $enrollments)) {
            if ((Get-HelpdeskRegistryValue "$enrollments\$key" 'ProviderID') -eq 'MS DM Server' -or (Get-HelpdeskRegistryValue "$enrollments\$key" 'DiscoveryServiceFullURL')) { return 'enrolled in Intune or another device management service' }
        }
        if ((Get-HelpdeskRegistryValue 'HKLM:\SOFTWARE\Microsoft\Windows Advanced Threat Protection\Status' 'OnboardingState') -eq 1) { return 'connected to Microsoft Defender for Endpoint' }
        if (Get-Service -Name CcmExec -ErrorAction SilentlyContinue) { return 'managed by Configuration Manager' }
    } catch {
        return "possibly managed: this could not be checked ($($_.Exception.Message))"
    }
}

function Test-HelpdeskElevated {
    try {
        $principal = [System.Security.Principal.WindowsPrincipal][System.Security.Principal.WindowsIdentity]::GetCurrent()
        $principal.IsInRole([System.Security.Principal.WindowsBuiltInRole]::Administrator)
    } catch {
        $false
    }
}

function Set-HelpdeskPrivateFileAcl {
    # Limits a file to the current account, SYSTEM and Administrators. Used before writing secrets.
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path)

    if ($env:OS -ne 'Windows_NT') { return }
    $acl = Get-Acl -LiteralPath $Path
    $acl.SetAccessRuleProtection($true, $false)
    foreach ($rule in @($acl.Access)) { $null = $acl.RemoveAccessRule($rule) }
    $owners = @(
        [System.Security.Principal.WindowsIdentity]::GetCurrent().User
        [System.Security.Principal.SecurityIdentifier]::new('S-1-5-18')      # SYSTEM
        [System.Security.Principal.SecurityIdentifier]::new('S-1-5-32-544')  # Administrators
    )
    foreach ($sid in $owners) {
        $acl.AddAccessRule([System.Security.AccessControl.FileSystemAccessRule]::new($sid, 'FullControl', 'Allow'))
    }
    Set-Acl -LiteralPath $Path -AclObject $acl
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
        throw "$Operation requires a verified desktop user. Open PowerShell in the affected user's signed-in desktop session and try again."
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

function Resolve-HelpdeskADAccount {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Identity,
        [string[]]$Properties = @('Enabled')
    )

    $value = $Identity.Trim()
    $query = @{ Properties = $Properties; ErrorAction = 'Stop' }
    if ($value.Contains('\')) {
        $parts = $value.Split('\')
        if ($parts.Count -ne 2 -or -not $parts[0] -or -not $parts[1]) {
            throw "Expected an AD identity in DOMAIN\user format."
        }
        $domain = Get-ADDomain -Identity $parts[0] -Server $parts[0] -ErrorAction Stop
        if ($parts[0] -notin $domain.NetBIOSName, $domain.DNSRoot) {
            throw "The directory returned for '$($parts[0])' belongs to '$($domain.DNSRoot)'."
        }
        $query.Server = $domain.DNSRoot
        $query.Identity = $parts[1]
    } elseif ($value -match '@') {
        $escaped = $value -replace "'", "''"
        $query.Filter = "UserPrincipalName -eq '$escaped'"
    } else {
        $query.Identity = $value
    }

    $users = @(Get-ADUser @query)
    if ($users.Count -eq 0) { throw "No AD user found for '$value'." }
    if ($users.Count -gt 1) { throw "More than one AD user matched '$value'." }
    $writeParameters = @{ Identity = $users[0]; ErrorAction = 'Stop' }
    if ($query.ContainsKey('Server')) { $writeParameters.Server = $query.Server }
    [pscustomobject]@{ User = $users[0]; WriteParameters = $writeParameters }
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

    # Registering the source needs admin rights. Without it, non-elevated sessions (which the
    # user-profile repairs require) cannot write the event log, so warn once and use the file only.
    $eventLogOff = (Test-Path Variable:global:HelpdeskEventLogUnavailable) -and $global:HelpdeskEventLogUnavailable
    if ($env:OS -eq 'Windows_NT' -and -not $eventLogOff) {
        try {
            $source = 'PowerShellHelpdeskToolkit'
            if (-not [System.Diagnostics.EventLog]::SourceExists($source)) {
                [System.Diagnostics.EventLog]::CreateEventSource($source, 'Application')
            }
            $entryType = @{ INFO = 'Information'; WARNING = 'Warning'; ERROR = 'Error' }[$Severity]
            [System.Diagnostics.EventLog]::WriteEntry($source, $logEntry, $entryType, 1000)
        } catch {
            $global:HelpdeskEventLogUnavailable = $true
            Write-Warning (("Audit entries go to '{0}' only for the rest of this session: the Application event log could not be written ({1}). " +
                "To fix this, run once in an elevated PowerShell: New-EventLog -LogName Application -Source PowerShellHelpdeskToolkit") -f $global:AuditLogPath, $_.Exception.Message)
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

function Get-HelpdeskEvent {
    # Get-WinEvent treats "nothing found" as an error. Return nothing for that, and throw for
    # real failures, so a report never shows an unreadable log as a clean one.
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][hashtable]$Filter, [int]$MaxEvents = 500)

    try {
        Get-WinEvent -FilterHashtable $Filter -MaxEvents $MaxEvents -ErrorAction Stop
    } catch {
        if ($_.FullyQualifiedErrorId -notlike 'NoMatchingEventsFound*') { throw }
    }
}

function Get-HelpdeskEventValue($Record, [int]$Index) {
    # Reads event data by position, because message text changes with the Windows language.
    $values = @($Record.Properties)
    if ($Index -lt $values.Count) { "$($values[$Index].Value)" } else { '' }
}

function Get-HelpdeskRegistryValue([string]$Path, [string]$Name) {
    # Returns nothing when the key or value is absent.
    if (-not (Test-Path -LiteralPath $Path)) { return }
    $property = (Get-ItemProperty -LiteralPath $Path -ErrorAction Stop).PSObject.Properties[$Name]
    if ($property) { $property.Value }
}

function Get-HelpdeskRegistrySubkey([string]$Path) {
    if (Test-Path -LiteralPath $Path) { Get-ChildItem -LiteralPath $Path -ErrorAction Stop | ForEach-Object { $_.PSChildName } }
}

function Invoke-HelpdeskCommand([string]$Name, [string[]]$Arguments) {
    # Returns a Windows command's output as text. Windows PowerShell 5.1 would otherwise stop
    # at the first line a command writes to its error stream.
    $ErrorActionPreference = 'Continue'
    & $Name @Arguments 2>&1 | ForEach-Object { "$_" }
}

function Get-DeviceProblemText([int]$Code) {
    # Device Manager problem codes.
    $text = @{
        1 = 'is not configured correctly'; 3 = 'has a corrupted driver, or the PC is low on memory'; 10 = 'cannot start'
        12 = 'cannot find enough free resources'; 14 = 'needs a restart to work'; 18 = 'needs its driver reinstalled'
        19 = 'has damaged registry settings'; 22 = 'is disabled'; 24 = 'is missing or not working properly'
        28 = 'has no driver installed'; 29 = 'is disabled in firmware'; 31 = 'is not working properly'
        32 = 'has its driver service disabled'; 37 = 'has a driver that failed to initialize'
        39 = 'has a missing or corrupted driver'; 43 = 'reported a problem and was stopped'
        48 = 'has a driver blocked by Windows'; 52 = 'has a driver without a valid signature'
    }[$Code]
    if ($text) { "$text (code $Code)" } else { "has a problem (code $Code)" }
}

function Write-HelpdeskReport {
    # Shows findings first, then the evidence, and saves the same text as a report.
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Name,
        [Parameter(Mandatory = $true)][string]$Title,
        [string]$TicketId,
        [string]$Problem,
        [string[]]$Finding = @(),
        [string[]]$Skipped = @(),
        [string[]]$Detail = @(),
        # Also returns the report text.
        [switch]$PassThru
    )

    $now = Get-Date
    $lines = @("$Title on $([Environment]::MachineName) at $($now.ToString('yyyy-MM-dd HH:mm:ss'))")
    if ($TicketId) { $lines += "Ticket: $TicketId" }
    if ($Problem) { $lines += "Problem: $Problem" }
    $lines += '', 'Findings'
    if ($Finding.Count) { $lines += $Finding | ForEach-Object { "- $_" } }
    elseif ($Skipped.Count) { $lines += '- No problems found in the checks that finished. Some did not; see below.' }
    else { $lines += '- No problems found.' }
    if ($Skipped.Count) { $lines += '', 'Could not check'; $lines += $Skipped | ForEach-Object { "- $_" } }
    if ($Detail.Count) { $lines += ''; $lines += $Detail }
    $lines | ForEach-Object { Write-Host $_ }

    # -WhatIf on a repair still saves the report of what was checked.
    $directory = Get-HelpdeskLogDirectory
    $null = New-Item -Path $directory -ItemType Directory -Force -WhatIf:$false
    $file = '{0}_{1}_{2}_{3}' -f $Name, [Environment]::MachineName, $now.ToString('yyyyMMdd-HHmmss'), [guid]::NewGuid().ToString('N').Substring(0, 8)
    if ($TicketId) { $file += "_$TicketId" }
    $report = Join-Path $directory "$file.txt"
    $lines | Out-File -LiteralPath $report -Encoding UTF8 -WhatIf:$false
    Write-Host "Report saved to $report"
    if ($PassThru) { $lines }
}
