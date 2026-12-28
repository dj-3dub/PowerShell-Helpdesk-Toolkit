<#
.SYNOPSIS
    Interactive Helpdesk Automation Toolkit launcher.

.DESCRIPTION
    Provides a simple menu to run common helpdesk automations.

    Notes:
      - Run in Windows PowerShell (or PowerShell 7) for Windows-only tasks.
      - Some tasks (Security log reads, repair operations) may require "Run as Administrator".
      - Logs are written under: out\HelpdeskLogs

.PARAMETER Option
    Run these menu options in order, then stop, instead of showing the menu.
    Separate several with commas. Start-HelpdeskWindow.ps1 uses this.

.PARAMETER TicketId
    Ticket ID to use wherever an option would ask for one.

.EXAMPLE
    .\Invoke-HelpdeskToolkit.ps1

.EXAMPLE
    .\Invoke-HelpdeskToolkit.ps1 -Option '14,16' -TicketId INC12345
#>

[CmdletBinding()]
param(
    [ValidatePattern('\A[0-9]{1,2}(,[0-9]{1,2})*\z')][string]$Option,
    [ValidatePattern('\A[A-Za-z0-9_-]{1,64}\z')][string]$TicketId
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# Resolve the folder that contains the helpdesk scripts
$scriptDir = Split-Path -Path $MyInvocation.MyCommand.Path -Parent
. (Join-Path $scriptDir 'Common.ps1')
$presetTicketId = $TicketId

function Read-TicketId([string]$Prompt = 'Ticket ID (optional)') {
    if ($presetTicketId) {
        Write-Host "Ticket ID: $presetTicketId"
        return $presetTicketId
    }
    Read-Host $Prompt
}

function Invoke-ResetPrinter {
    $script = Join-Path $scriptDir 'Reset-PrinterSubsystem.ps1'
    if (-not (Test-Path $script)) { throw "Missing: $script" }
    & $script -Verbose
}

function Invoke-ResetTeams {
    $script = Join-Path $scriptDir 'Reset-TeamsCache.ps1'
    if (-not (Test-Path $script)) { throw "Missing: $script" }

    $restart = Read-Host "Restart Teams after clearing cache? (Y/N)"
    if ($restart -match '^[Yy]') {
        & $script -Restart -Verbose
    } else {
        & $script -Verbose
    }
}

function Invoke-ResetOutlook {
    $script = Join-Path $scriptDir 'Reset-OutlookProfile.ps1'
    if (-not (Test-Path $script)) { throw "Missing: $script" }

    $confirm = Read-Host "This will reset the Outlook profile for the current user. Continue? (Y/N)"
    if ($confirm -notmatch '^[Yy]') {
        throw [OperationCanceledException]::new("Cancelled by operator.")
    }
    & $script -Verbose
}

function Invoke-RepairNetwork {
    $script = Join-Path $scriptDir 'Repair-NetworkStack.ps1'
    if (-not (Test-Path $script)) { throw "Missing: $script" }

    Write-Host "This resets Winsock and TCP/IP and releases and renews the IP address." -ForegroundColor Yellow
    Write-Host "The network drops for a moment: remote-control and RDP sessions to this PC will disconnect." -ForegroundColor Yellow
    $confirm = Read-Host "Continue? (Y/N, default N)"
    if ($confirm -notmatch '^[Yy]') {
        throw [OperationCanceledException]::new("Cancelled by operator.")
    }
    & $script -Verbose
}

function Invoke-RepairWindowsUpdate {
    $params = @{}
    $ticket = Read-TicketId
    if ($ticket) { $params.TicketId = $ticket.Trim() }
    $kb = Read-Host "KB number (optional, blank for all recent installations)"
    if ($kb) { $params.KB = $kb.Trim() }
    & (Join-Path $scriptDir 'Test-WindowsUpdateHealth.ps1') @params
    $answer = Read-Host "Reset Windows Update components now? This stops update services and renames SoftwareDistribution. (Y/N, default N)"
    if ($answer -in 'Y','Yes') {
        & (Join-Path $scriptDir 'Repair-WindowsUpdate.ps1') -Verbose
    }
}

function Invoke-CollectHelpdeskLogs {
    $script = Join-Path $scriptDir 'Collect-HelpdeskLogs.ps1'
    if (-not (Test-Path $script)) { throw "Missing: $script" }

    $ticket = Read-TicketId "Enter Ticket ID (optional, press Enter to skip)"
    $hoursInput = Read-Host "How many hours of event logs to collect? (default 24)"
    $hours = 24
    if ($hoursInput -match '^\d+$') { $hours = [int]$hoursInput }

    if ([string]::IsNullOrWhiteSpace($ticket)) {
        & $script -Hours $hours -Verbose
    } else {
        & $script -TicketId $ticket -Hours $hours -Verbose
    }
}

function Invoke-ResetBrowser {
    $script = Join-Path $scriptDir 'Reset-BrowserProfile.ps1'
    if (-not (Test-Path $script)) { throw "Missing: $script" }

    $browser = Read-Host "Browser to reset? (Chrome/Edge/All, default All)"
    if ([string]::IsNullOrWhiteSpace($browser)) { $browser = 'All' }

    $mode = Read-Host "Mode? (C = Clear cache only, R = Full reset, default C)"
    $clearCacheOnly = $true
    if ($mode -match '^[Rr]') { $clearCacheOnly = $false }

    $backupAns = Read-Host "Backup profile(s) before changes? (Y/N, default Y)"
    $backupSwitch = $true
    if ($backupAns -match '^[Nn]') { $backupSwitch = $false }

    $restartAns = Read-Host "Restart browser after reset? (Y/N, default N)"
    $restartSwitch = $false
    if ($restartAns -match '^[Yy]') { $restartSwitch = $true }

    $params = @{
        Browser = $browser
        Verbose = $true
    }
    if ($clearCacheOnly) { $params.ClearCacheOnly = $true }
    if ($backupSwitch)   { $params.Backup        = $true }
    if ($restartSwitch)  { $params.Restart       = $true }

    & $script @params
}

function Invoke-MailboxCapacityCheck {
    $script = Join-Path $scriptDir 'Test-MailboxCapacityAndRetention.ps1'
    if (-not (Test-Path $script)) { throw "Missing: $script" }

    Write-Host "NOTE: You must be connected to Exchange (Exchange Online or EMS) before running this option." -ForegroundColor Yellow
    # -Option runs in its own console, which cannot see a connection made in another one.
    if ($Option -and -not (Get-Command Get-Mailbox -ErrorAction SilentlyContinue) -and
        (Get-Command Connect-ExchangeOnline -ErrorAction SilentlyContinue)) {
        $connect = Read-Host "Connect to Exchange Online now? (Y/N, default Y)"
        if ($connect -notmatch '^[Nn]') { Connect-ExchangeOnline -ShowBanner:$false }
    }
    $scope = Read-Host "Check Single mailbox (S) or All mailboxes (A)? (default S)"
    if ([string]::IsNullOrWhiteSpace($scope)) { $scope = 'S' }

    $thresholdInput = Read-Host "Warning threshold percent for 'NearCapacity' flag? (default 90)"
    $threshold = 90
    if ($thresholdInput -match '^\d+$') { $threshold = [int]$thresholdInput }

    $exportAns = Read-Host "Export results to CSV? (Y/N, default Y)"
    $exportSwitch = $true
    if ($exportAns -match '^[Nn]') { $exportSwitch = $false }

    $params = @{
        WarningThresholdPercent = $threshold
        Verbose                 = $true
    }

    if ($scope.ToUpper() -eq 'A') {
        $params.AllMailboxes = $true
    } else {
        $id = Read-Host "Enter mailbox identity (UPN/alias)"
        if ([string]::IsNullOrWhiteSpace($id)) {
            throw [OperationCanceledException]::new("No mailbox identity supplied.")
        }
        $params.Identity = $id
    }

    if ($exportSwitch) { $params.ExportCsv = $true }

    & $script @params
}

function Invoke-OneDriveRepair {
    $script = Join-Path $scriptDir 'Repair-OneDriveSync.ps1'
    if (-not (Test-Path $script)) { throw "Missing: $script" }

    $modeInput = Read-Host "Repair mode: Soft (stop/start) or Reset (/reset)? (S/R, default R)"
    $mode = 'Reset'
    if ($modeInput -match '^[Ss]') { $mode = 'Soft' }

    $backupAns = Read-Host "Backup OneDrive logs before changes? (Y/N, default Y)"
    $backupSwitch = $true
    if ($backupAns -match '^[Nn]') { $backupSwitch = $false }

    $restartAns = Read-Host "Restart OneDrive after repair? (Y/N, default Y)"
    $restartSwitch = $true
    if ($restartAns -match '^[Nn]') { $restartSwitch = $false }

    $params = @{
        Mode    = $mode
        Verbose = $true
    }
    if ($backupSwitch)  { $params.BackupLogs = $true }
    if ($restartSwitch) { $params.Restart    = $true }

    & $script @params
}

function Invoke-VpnDiagnostics {
    $script = Join-Path $scriptDir 'Test-VpnDiagnostics.ps1'
    if (-not (Test-Path $script)) { throw "Missing: $script" }

    $vpnName = Read-Host "VPN connection name to focus on (optional, press Enter to skip)"
    $internal = Read-Host "Internal/VPN-only hostname or IP to test (optional, press Enter to skip)"
    $public = Read-Host "Public test host (default 8.8.8.8, press Enter to accept)"
    if ([string]::IsNullOrWhiteSpace($public)) { $public = '8.8.8.8' }

    $logsAns = Read-Host "Collect logs and bundle diagnostics into ZIP? (Y/N, default Y)"
    $logsSwitch = $true
    if ($logsAns -match '^[Nn]') { $logsSwitch = $false }

    $params = @{
        PublicTestHost = $public
        Verbose        = $true
    }

    if (-not [string]::IsNullOrWhiteSpace($vpnName)) { $params.VpnName = $vpnName }
    if (-not [string]::IsNullOrWhiteSpace($internal)) { $params.InternalTestHost = $internal }
    if ($logsSwitch) { $params.CollectLogs = $true }

    & $script @params
}

function Invoke-BitLockerHealth {
    $script = Join-Path $scriptDir 'Test-BitLockerHealth.ps1'
    if (-not (Test-Path $script)) { throw "Missing: $script" }

    $exportAns = Read-Host "Export BitLocker report to CSV? (Y/N, default Y)"
    $params = @{ Verbose = $true }
    if ($exportAns -notmatch '^[Nn]') {
        $params.ExportCsv = $true
        $recoveryAns = Read-Host "Include recovery keys in CSV? (Y/N, default N) (Sensitive!)"
        if ($recoveryAns -match '^[Yy]') { $params.IncludeRecoveryKeys = $true }
    }

    & $script @params
}

function Invoke-OutlookOstRepair {
    $script = Join-Path $scriptDir 'Repair-OutlookOst.ps1'
    if (-not (Test-Path $script)) { throw "Missing: $script" }

    $identity = Read-Host "Filter OSTs by identity (email/UPN substring)? (optional, press Enter to process all)"

    $confirm = Read-Host "This closes Outlook and renames the matching OST files so Outlook rebuilds them. Continue? (Y/N)"
    if ($confirm -notmatch '^[Yy]') {
        throw [OperationCanceledException]::new("Cancelled by operator.")
    }

    $backupAns = Read-Host "Also copy OST files to a backup folder first? Renamed OSTs are kept either way. (Y/N, default N)"
    $backupSwitch = $backupAns -match '^[Yy]'

    $params = @{ Verbose = $true }
    if (-not [string]::IsNullOrWhiteSpace($identity)) { $params.Identity = $identity }
    if ($backupSwitch) { $params.Backup = $true }

    & $script @params
}

function Invoke-PreflightChecks {
    $script = Join-Path $scriptDir 'Test-EndpointPreflight.ps1'
    if (-not (Test-Path $script)) { throw "Missing: $script" }

    $hoursInput = Read-Host "How many hours of event logs to include? (default 4)"
    $hours = 4
    if ($hoursInput -match '^\d+$') { $hours = [int]$hoursInput }

    $testHost = Read-Host "Test connectivity to a specific host? (optional hostname/IP, press Enter to skip)"
    $logsAns = Read-Host "Collect logs and bundle pre-flight diagnostics into ZIP? (Y/N, default Y)"
    $logsSwitch = $true
    if ($logsAns -match '^[Nn]') { $logsSwitch = $false }

    $params = @{ HoursForEvents = $hours; Verbose = $true }
    if (-not [string]::IsNullOrWhiteSpace($testHost)) { $params.TestHost = $testHost }
    if ($logsSwitch) { $params.CollectLogs = $true }

    & $script @params
}

function Invoke-NetworkPerformance {
    $script = Join-Path $scriptDir 'Test-NetworkPerformance.ps1'
    if (-not (Test-Path $script)) { throw "Missing: $script" }

    $ticket = Read-TicketId
    $remedAns = Read-Host "Run safe remediation (DNS flush) if suggested? (Y/N, default N)"

    $params = @{ Verbose = $true }
    if (-not [string]::IsNullOrWhiteSpace($ticket)) { $params.TicketId = $ticket }
    if ($remedAns -match '^[Yy]') { $params.EnableSafeRemediation = $true }

    & $script @params
}

function Invoke-ViewLogsByPrefix {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Prefix,
        [Parameter(Mandatory)][string]$Title
    )

    $logsDir = Get-HelpdeskLogDirectory
    if (-not (Test-Path $logsDir)) {
        Write-Host "Log directory not found: $logsDir" -ForegroundColor Yellow
        return
    }

    Write-Host ""
    Write-Host ("=== {0} ===" -f $Title) -ForegroundColor Cyan

    $files = @(
        Get-ChildItem -Path $logsDir -File -ErrorAction SilentlyContinue |
            Where-Object { $_.Name -like ($Prefix + '*') -and $_.Extension -in @('.txt', '.zip') } |
            Sort-Object -Property LastWriteTime -Descending
    )

    if ($files.Count -lt 1) {
        Write-Host ("No logs found matching prefix: {0}" -f $Prefix) -ForegroundColor Yellow
        return
    }

    $max = [Math]::Min($files.Count, 20)
    for ($i = 0; $i -lt $max; $i++) {
        Write-Host ("[{0}] {1}  ({2})" -f ($i + 1), $files[$i].Name, $files[$i].LastWriteTime)
    }

    Write-Host ""
    $pick = Read-Host "Open which log? Enter 1-$max (or press Enter to cancel)"
    if ([string]::IsNullOrWhiteSpace($pick)) { return }
    if ($pick -notmatch '^\d+$') { Write-Host "Invalid selection." -ForegroundColor Yellow; return }

    $idx = [int]$pick - 1
    if ($idx -lt 0 -or $idx -ge $max) { Write-Host "Invalid selection." -ForegroundColor Yellow; return }

    $selected = $files[$idx].FullName
    if ($selected.EndsWith('.txt')) {
        try {
            Start-Process notepad.exe $selected | Out-Null
            Write-Host "Opened in Notepad." -ForegroundColor Green
        } catch {
            Get-Content -Path $selected -ErrorAction Stop | Select-Object -First 400 | ForEach-Object { $_ }
        }
    } else {
        try {
            $folder = Split-Path -Path $selected -Parent
            Start-Process explorer.exe $folder | Out-Null
            Write-Host "Opened containing folder in Explorer." -ForegroundColor Green
        } catch {
            Write-Host ("ZIP is at: {0}" -f $selected) -ForegroundColor Yellow
        }
    }
}

function Invoke-ViewNetworkPerformanceLogs {
    Invoke-ViewLogsByPrefix -Prefix 'NetPerf_' -Title 'Network Performance Logs'
}

function Invoke-ProxyDiagnostics {
    $script = Join-Path $scriptDir 'Test-ProxyConfiguration.ps1'
    if (-not (Test-Path $script)) { throw "Missing: $script" }

    $ticket = Read-TicketId
    $remedAns = Read-Host "Offer remediation after the checks (flush DNS, restart the WPAD service, and a WinHTTP proxy reset that asks first)? (Y/N, default N)"

    $params = @{ Verbose = $true }
    if (-not [string]::IsNullOrWhiteSpace($ticket)) { $params.TicketId = $ticket }
    if ($remedAns -match '^[Yy]') { $params.EnableSafeRemediation = $true }

    & $script @params
}

function Invoke-ViewProxyLogs {
    Invoke-ViewLogsByPrefix -Prefix 'ProxyDiag_' -Title 'Proxy Diagnostics Logs'
}

function Invoke-IdentitySignInHealth {
    $script = Join-Path $scriptDir 'Test-UserSignInHealth.ps1'
    if (-not (Test-Path $script)) { throw "Missing: $script" }

    $user = Read-Host "Enter username or UPN (default current user)"
    if ([string]::IsNullOrWhiteSpace($user)) { $user = $env:USERNAME }

    $ticket = Read-TicketId

    $params = @{ Identity = $user; Verbose = $true }
    if (-not [string]::IsNullOrWhiteSpace($ticket)) { $params.TicketId = $ticket }

    & $script @params
}

function Invoke-UnlockAdAccount {
    $script = Join-Path $scriptDir 'Unlock-UserAccount.ps1'
    if (-not (Test-Path $script)) { throw "Missing: $script" }

    $user = Read-Host "Enter AD username, UPN or DOMAIN\user to unlock"
    if ([string]::IsNullOrWhiteSpace($user)) { throw [OperationCanceledException]::new("Cancelled by operator.") }

    $ticket = Read-TicketId

    $params = @{ Identity = $user; Verbose = $true }
    if (-not [string]::IsNullOrWhiteSpace($ticket)) { $params.TicketId = $ticket }

    & $script @params
}

function Invoke-ForceAdPasswordReset {
    $script = Join-Path $scriptDir 'Force-PasswordReset.ps1'
    if (-not (Test-Path $script)) { throw "Missing: $script" }

    $user = Read-Host "Enter AD username, UPN or DOMAIN\user to reset password"
    if ([string]::IsNullOrWhiteSpace($user)) { throw [OperationCanceledException]::new("Cancelled by operator.") }

    $ticket = Read-TicketId

    $params = @{ Identity = $user; Verbose = $true }
    if (-not [string]::IsNullOrWhiteSpace($ticket)) { $params.TicketId = $ticket }

    & $script @params
}

function Invoke-FindLockoutSource {
    $script = Join-Path $scriptDir 'Find-UserLockoutSource.ps1'
    if (-not (Test-Path $script)) { throw "Missing: $script" }

    $user = Read-Host "Enter username or UPN to investigate lockout"
    if ([string]::IsNullOrWhiteSpace($user)) { throw [OperationCanceledException]::new("Cancelled by operator.") }

    $hoursInput = Read-Host "Look back how many hours? (default 24)"
    $hours = 24
    if ($hoursInput -match '^\d+$') { $hours = [int]$hoursInput }

    $ticket = Read-TicketId

    $params = @{ Identity = $user; Hours = $hours; Verbose = $true }
    if (-not [string]::IsNullOrWhiteSpace($ticket)) { $params.TicketId = $ticket }

    & $script @params
}



function Invoke-WiFiDiagnostics {
    $script = Join-Path $scriptDir 'Collect-WiFiDiagnostics.ps1'
    if (-not (Test-Path $script)) { throw "Missing: $script" }

    $ticket = Read-TicketId
    $wlanAns = Read-Host "Include Windows WLAN report (HTML)? (Y/N, default Y)"
    $includeWlan = $true
    if ($wlanAns -match '^[Nn]') { $includeWlan = $false }

    $remedAns = Read-Host "Run remediation (flush DNS, renew IP, restart Wi-Fi service)? Wi-Fi drops briefly and remote sessions may disconnect. (Y/N, default N)"
    $enableRemed = $false
    if ($remedAns -match '^[Yy]') { $enableRemed = $true }

    $params = @{ Verbose = $true }
    if ($ticket)      { $params.TicketId = $ticket }
    if ($includeWlan) { $params.IncludeWlanReport = $true }
    if ($enableRemed) { $params.EnableSafeRemediation = $true }

    & $script @params
}

function Invoke-LogonGpoDiagnostics {
    $script = Join-Path $scriptDir 'Test-LogonGpoPerformance.ps1'
    if (-not (Test-Path $script)) { throw "Missing: $script" }

    $ticket = Read-TicketId
    $hoursInput = Read-Host "Look back how many hours? (default 24)"
    $hours = 24
    if ($hoursInput -match '^\d+$') { $hours = [int]$hoursInput }

    $htmlAns = Read-Host "Generate gpresult HTML report? (Y/N, default Y)"
    $includeHtml = $true
    if ($htmlAns -match '^[Nn]') { $includeHtml = $false }

    $zipAns = Read-Host "Create ZIP bundle of artifacts? (Y/N, default Y)"
    $createZip = $true
    if ($zipAns -match '^[Nn]') { $createZip = $false }

    $params = @{ Hours = $hours; Verbose = $true }
    if ($ticket)      { $params.TicketId = $ticket }
    if ($includeHtml) { $params.IncludeGpResultHtml = $true }
    if ($createZip)   { $params.CreateZipBundle = $true }

    & $script @params
}

function Invoke-ViewLogonGpoLogs {
    Invoke-ViewLogsByPrefix -Prefix 'LogonGpoDiag_' -Title 'Logon + GPO Diagnostics Logs'
}



function Invoke-EndpointDelta {
    $script = Join-Path $scriptDir 'Get-EndpointDelta.ps1'
    if (-not (Test-Path $script)) { throw "Missing: $script" }

    $ticket = Read-TicketId
    $hoursInput = Read-Host "Look back how many hours? (default 24)"
    $hours = 24
    if ($hoursInput -match '^\d+$') { $hours = [int]$hoursInput }

    $zipAns = Read-Host "Create ZIP bundle of artifacts? (Y/N, default Y)"
    $createZip = $true
    if ($zipAns -match '^[Nn]') { $createZip = $false }

    $params = @{ Hours = $hours; Verbose = $true }
    if ($ticket)    { $params.TicketId = $ticket }
    if ($createZip) { $params.CreateZipBundle = $true }

    & $script @params
}

function Invoke-ViewEndpointDeltaLogs {
    Invoke-ViewLogsByPrefix -Prefix 'EndpointDelta_' -Title 'Endpoint Delta (What changed) Logs'
}

function Invoke-StartupDelta {
    $script = Join-Path $scriptDir 'Get-StartupDelta.ps1'
    if (-not (Test-Path $script)) { throw "Missing: $script" }

    $ticket = Read-TicketId
    $hoursInput = Read-Host "Look back how many hours? (default 24)"
    $hours = 24
    if ($hoursInput -match '^\d+$') { $hours = [int]$hoursInput }

    $zipAns = Read-Host "Create ZIP bundle of artifacts? (Y/N, default Y)"
    $createZip = $true
    if ($zipAns -match '^[Nn]') { $createZip = $false }

    $params = @{ Hours = $hours; Verbose = $true }
    if ($ticket)    { $params.TicketId = $ticket }
    if ($createZip) { $params.CreateZipBundle = $true }

    & $script @params
}

function Invoke-ViewStartupDeltaLogs {
    Invoke-ViewLogsByPrefix -Prefix 'StartupDelta_' -Title 'Startup Delta Logs'
}


function Invoke-FileShareDiagnostics {
    $script = Join-Path $scriptDir 'Test-FileShareAndMappedDrives.ps1'
    if (-not (Test-Path $script)) { throw "Missing: $script" }

    $ticket = Read-TicketId
    $servers = Read-Host "File server(s) to test (comma-separated, optional)"
    $shares  = Read-Host "Share path(s) to test (comma-separated UNC, optional)"

    $remedAns = Read-Host "Enable SAFE remediation prompts (net use cleanup / klist purge)? (Y/N, default N)"
    $zipAns   = Read-Host "Create ZIP bundle of artifacts? (Y/N, default Y)"

    $params = @{ Verbose = $true }
    if ($ticket) { $params.TicketId = $ticket }

    if ($servers) {
        $params.Servers = ($servers -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    }
    if ($shares) {
        $params.Shares = ($shares -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    }

    if ($remedAns -match '^[Yy]') { $params.EnableSafeRemediation = $true }
    if ($zipAns -match '^[Nn]')   { } else { $params.CreateZipBundle = $true }

    & $script @params
}

function Invoke-ViewFileShareDiagLogs {
    Invoke-ViewLogsByPrefix -Prefix 'FileShareDiag_' -Title 'File Share Diagnostics Logs'
}


function Invoke-PrintDiagnostics {
    $script = Join-Path $scriptDir 'Test-PrintDiagnostics.ps1'
    if (-not (Test-Path $script)) { throw "Missing: $script" }

    $ticket  = Read-TicketId
    $printer = Read-Host "Filter by printer name (optional substring)"
    $targets = Read-Host "Test targets (printer IPs/print servers, comma-separated, optional)"
    $zipAns  = Read-Host "Create ZIP bundle of artifacts? (Y/N, default Y)"

    $params = @{ Verbose = $true }
    if ($ticket)  { $params.TicketId = $ticket }
    if ($printer) { $params.PrinterName = $printer }

    if ($targets) {
        $params.TestTargets = ($targets -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    }

    if ($zipAns -match '^[Nn]') { } else { $params.CreateZipBundle = $true }

    & $script @params
}

function Invoke-ViewPrintDiagLogs {
    Invoke-ViewLogsByPrefix -Prefix 'PrintDiag_' -Title 'Print Diagnostics Logs'
}


function Invoke-OutlookAuthDiagnostics {
    $script = Join-Path $scriptDir 'Test-OutlookAuthPrompts.ps1'
    if (-not (Test-Path $script)) { throw "Missing: $script" }

    $ticket = Read-TicketId
    $tenant = Read-Host "Tenant hint (optional, e.g. contoso.com)"
    $affected = Read-Host "Affected user's DOMAIN\user or UPN (optional for device-only triage)"
    $cmdkey = Read-Host "Include cmdkey /list output? (Y/N, default N) (Review before sharing!)"

    $params = @{ Verbose = $true }
    if ($ticket) { $params.TicketId = $ticket }
    if ($tenant) { $params.TenantHint = $tenant }
    if ($affected) { $params.AffectedUser = $affected }
    if ($cmdkey -match '^[Yy]') { $params.IncludeCmdKey = $true }

    & $script @params
}

function Invoke-ViewOutlookAuthLogs {
    Invoke-ViewLogsByPrefix -Prefix 'OutlookAuth_' -Title 'Outlook Auth Prompt Logs'
}

function Invoke-InternalDnsDiagnostics {
    $script = Join-Path $scriptDir 'Test-InternalDnsResolution.ps1'
    if (-not (Test-Path $script)) { throw "Missing: $script" }

    $ticket = Read-TicketId
    $names  = Read-Host "Internal names to test (comma-separated, e.g. fileserver01,intranet.contoso.com)"
    $dns    = Read-Host "DNS servers to query directly (comma-separated, optional)"
    $remed  = Read-Host "Run safe remediation (flush DNS cache) if suggested? (Y/N, default N)"

    $params = @{ Verbose = $true }
    if ($ticket) { $params.TicketId = $ticket }

    if ($names) {
        $params.InternalNames = ($names -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    }

    if ($dns) {
        $params.DnsServers = ($dns -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    }

    if ($remed -match '^[Yy]') { $params.EnableSafeRemediation = $true }

    & $script @params
}

function Invoke-ViewInternalDnsLogs {
    Invoke-ViewLogsByPrefix -Prefix 'InternalDNS_' -Title 'Internal DNS Diagnostics Logs'
}

function Invoke-CitrixM365Diagnostics {
    $script = Join-Path $scriptDir 'Test-CitrixGatewayAndM365Endpoints.ps1'
    if (-not (Test-Path $script)) { throw "Missing: $script" }

    $gateway = Read-Host "Enter Citrix Gateway/VPN host to test (optional)"
    $ticket  = Read-TicketId "Enter Ticket ID (optional)"

    $params = @{ Verbose = $true }
    if (-not [string]::IsNullOrWhiteSpace($gateway)) { $params.CitrixGateway = $gateway }
    if (-not [string]::IsNullOrWhiteSpace($ticket)) { $params.TicketId = $ticket }

    & $script @params
}


function Invoke-IntuneDiagnostics {
    $mode = Read-Host "App install (A, default) or stalled Autopilot setup (S)?"
    $params = @{}
    if ($mode -in 'S','Setup') {
        $params.Setup = $true
        $collect = Read-Host "Collect a local Autopilot diagnostic CAB with device configuration details? (Y/N, default N)"
        if ($collect -match '^[Yy]') { $params.CollectAutopilotBundle = $true }
    } elseif ($mode -in '','A','App') {
        $app = Read-Host "App display name or Intune app ID"
        if ([string]::IsNullOrWhiteSpace($app)) { throw [OperationCanceledException]::new("No app supplied.") }
        $params.AppName = $app.Trim()
    } else { throw "Choose A for app install or S for setup." }
    $when = Read-Host "Approximate failure time on the device (yyyy-MM-dd HH:mm, blank for last 24 hours)"
    if ($when) {
        $params.IncidentTime = [datetime]::ParseExact($when, 'yyyy-MM-dd HH:mm', [cultureinfo]::InvariantCulture)
    }
    $ticket = Read-TicketId
    if ($ticket) { $params.TicketId = $ticket }
    & (Join-Path $scriptDir 'Test-IntuneDeployment.ps1') @params
}

function Invoke-CDriveSpace {
    $ticket = Read-TicketId
    $params = @{}
    if ($ticket) { $params.TicketId = $ticket.Trim() }
    & (Join-Path $scriptDir 'Test-CDriveSpace.ps1') @params
}

function Read-LookbackHours([int]$Default) {
    $answer = Read-Host "Look back how many hours? (default $Default)"
    if ($answer -match '^\d{1,4}$') { [Math]::Min(8760, [Math]::Max(1, [int]$answer)) } else { $Default }
}

function Invoke-TicketTool([string]$Name, [hashtable]$Parameters = @{}) {
    $ticket = Read-TicketId
    if ($ticket) { $Parameters.TicketId = $ticket.Trim() }
    & (Join-Path $scriptDir $Name) @Parameters
}

function Invoke-CrashHistory { Invoke-TicketTool 'Test-CrashHistory.ps1' @{ Hours = Read-LookbackHours 168 } }
function Invoke-PerformanceNow { Invoke-TicketTool 'Test-PerformanceNow.ps1' }
function Invoke-AudioVideoDevices { Invoke-TicketTool 'Test-AudioVideoDevices.ps1' }
function Invoke-DockAndDisplay { Invoke-TicketTool 'Test-DockAndDisplay.ps1' @{ Hours = Read-LookbackHours 24 } }
function Invoke-BatteryAndDrive { Invoke-TicketTool 'Test-BatteryAndDrive.ps1' }
function Invoke-DomainTrust { Invoke-TicketTool 'Test-DomainTrust.ps1' }
function Invoke-UserProfile { Invoke-TicketTool 'Test-UserProfile.ps1' @{ Hours = Read-LookbackHours 168 } }
function Invoke-SecurityStatus { Invoke-TicketTool 'Test-SecurityStatus.ps1' @{ Hours = Read-LookbackHours 720 } }
function Invoke-SleepAndPower { Invoke-TicketTool 'Test-SleepAndPower.ps1' @{ Hours = Read-LookbackHours 168 } }

function Invoke-SerialAndDrivers {
    $params = @{}
    $serial = "$(Read-Host 'Serial number (leave blank for this PC)')".Trim()
    if ($serial) {
        $params.SerialNumber = $serial
        $params.Manufacturer = "$(Read-Host 'Maker, such as Dell, HP or Lenovo')".Trim()
    }
    $open = Read-Host "Open the maker's driver page and copy the serial number or model? (Y/N, default N)"
    if ($open -match '^[Yy]') { $params.Open = $true }
    Invoke-TicketTool 'Get-SerialAndDrivers.ps1' $params
}

function Invoke-RepairSystemFiles {
    Write-Host "This scans Windows and repairs damaged system files. It can take 30 minutes or more." -ForegroundColor Yellow
    Write-Host "Keep the PC plugged in, and don't close this window while it runs." -ForegroundColor Yellow
    $confirm = Read-Host "Continue? (Y/N, default N)"
    if ($confirm -notmatch '^[Yy]') {
        throw [OperationCanceledException]::new("Cancelled by operator.")
    }
    Invoke-TicketTool 'Repair-SystemFiles.ps1'
}

function Invoke-ClearJunkFiles {
    Write-Host "This permanently deletes temporary files and browser caches. Passwords, bookmarks and history are kept." -ForegroundColor Yellow
    $confirm = Read-Host "Continue? (Y = clear, P = preview sizes only, N = cancel, default N)"
    $params = @{}
    if ($confirm -match '^[Pp]') {
        $params.WhatIf = $true
    } elseif ($confirm -match '^[Yy]') {
        Write-Host "Open browsers are skipped unless you close them. Closing one loses anything typed into a web page." -ForegroundColor Yellow
        $close = Read-Host "Close open browsers now? (Y/N, default N)"
        if ($close -match '^[Yy]') { $params.CloseBrowsers = $true }
    } else {
        throw [OperationCanceledException]::new("Cancelled by operator.")
    }
    Invoke-TicketTool 'Clear-JunkFiles.ps1' $params
}

function Invoke-TicketSummary {
    $params = @{}
    $problem = "$(Read-Host 'What is the problem, in a few words? (optional)')".Trim()
    if ($problem) { $params.Problem = $problem }
    $params.Hours = Read-LookbackHours 24
    $copy = Read-Host "Copy the summary to the clipboard? (Y/N, default Y)"
    if ($copy -notmatch '^[Nn]') { $params.Copy = $true }
    Invoke-TicketTool 'Get-TicketSummary.ps1' $params
}

function Invoke-RepairOffice {
    $params = @{}
    $ticket = Read-TicketId
    if ($ticket) { $params.TicketId = $ticket.Trim() }
    $script = Join-Path $scriptDir 'Repair-Office.ps1'
    & $script @params
    if (-not (Get-HelpdeskRegistryValue 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' 'VersionToReport')) { return }
    if (-not (Test-HelpdeskElevated)) {
        Write-Host "To repair Office, open PowerShell as administrator and run this option again." -ForegroundColor Yellow
        return
    }
    $answer = Read-Host "Repair Office now? (Q = Quick Repair, O = Online Repair, N = no, default N)"
    if ($answer -match '^[Qq]') {
        $params.RepairType = 'Quick'
        Write-Host "Quick Repair replaces damaged Office files. It usually takes a few minutes and works offline." -ForegroundColor Yellow
    } elseif ($answer -match '^[Oo]') {
        $params.RepairType = 'Online'
        Write-Host "Online Repair removes Office and downloads it again. It can take an hour or more, and needs a reliable internet connection." -ForegroundColor Yellow
        Write-Host "Try a Quick Repair first. The user may have to sign in to Office again." -ForegroundColor Yellow
    } else { return }
    Write-Host "Ask the user to save their work and close every Office app, including Outlook." -ForegroundColor Yellow
    $confirm = Read-Host "Continue? (Y/N, default N)"
    if ($confirm -notmatch '^[Yy]') {
        throw [OperationCanceledException]::new("Cancelled by operator.")
    }
    & $script @params
}

function Invoke-RepairStartAndSearch {
    $params = @{}
    $ticket = Read-TicketId
    if ($ticket) { $params.TicketId = $ticket.Trim() }
    $script = Join-Path $scriptDir 'Repair-StartAndSearch.ps1'
    & $script @params -Hours (Read-LookbackHours 168)
    Write-Host "E = restart Explorer, the taskbar and the Start menu"
    Write-Host "S = restart the Windows Search service (needs an elevated PowerShell)"
    Write-Host "R = open Indexing Options to rebuild the search index"
    $answer = "$(Read-Host 'Repair now? (E, S, R or N, default N)')".Trim()
    if ($answer -eq 'E') {
        Write-Host "Open File Explorer windows will close, and file copies in progress will stop. Other apps stay open." -ForegroundColor Yellow
        $confirm = Read-Host "Continue? (Y/N, default N)"
        if ($confirm -notmatch '^[Yy]') {
            throw [OperationCanceledException]::new("Cancelled by operator.")
        }
        & $script @params -Repair Explorer
    } elseif ($answer -eq 'S') {
        & $script @params -Repair Search
    } elseif ($answer -eq 'R') {
        & $script @params -Repair Rebuild
    }
}

function Invoke-RepairSecurity {
    $params = @{}
    $ticket = Read-TicketId
    if ($ticket) { $params.TicketId = $ticket.Trim() }
    $script = Join-Path $scriptDir 'Repair-Security.ps1'
    & $script @params
    if (-not (Test-HelpdeskElevated)) {
        Write-Host "To turn protection on, open PowerShell as administrator and run this option again." -ForegroundColor Yellow
        return
    }
    Write-Host "If you don't know why protection is off, tell the security team first. Malware can turn it off." -ForegroundColor Yellow
    Write-Host "T = turn on Microsoft Defender and Windows Firewall where they are off (keeps firewall rules)"
    # Removing a policy is only offered where no organization is likely to have set it.
    $policy = @(Get-HelpdeskProtectionPolicy).Count -gt 0 -and -not (Get-HelpdeskPCManager)
    if ($policy) { Write-Host "P = remove the policy settings that turn protection off, then do the same as T" }
    Write-Host "D = reset Windows Firewall to its defaults (removes custom rules)"
    $answer = "$(Read-Host "Repair now? ($(if ($policy) { 'T, P, D' } else { 'T, D' }) or N, default N)")".Trim()
    if ($answer -eq 'T') {
        & $script @params -Repair TurnOn
    } elseif ($answer -eq 'P' -and $policy) {
        Write-Host "Only the settings listed in the report will be removed, and a copy is saved first. Someone may have set them on purpose." -ForegroundColor Yellow
        $confirm = Read-Host "Continue? (Y/N, default N)"
        if ($confirm -notmatch '^[Yy]') {
            throw [OperationCanceledException]::new("Cancelled by operator.")
        }
        & $script @params -Repair RemovePolicy
    } elseif ($answer -eq 'D') {
        Write-Host "Every custom firewall rule on this PC will be removed, and remote access to it may stop. The current settings are saved first." -ForegroundColor Yellow
        $confirm = Read-Host "Continue? (Y/N, default N)"
        if ($confirm -notmatch '^[Yy]') {
            throw [OperationCanceledException]::new("Cancelled by operator.")
        }
        & $script @params -Repair FirewallDefaults
    }
}

function Show-Menu {
    Clear-Host
    Write-Host "==========================================" -ForegroundColor Cyan
    Write-Host "   Helpdesk Automation Toolkit (PowerShell)" -ForegroundColor Cyan
    Write-Host "==========================================" -ForegroundColor Cyan
    Write-Host ""
    Write-Host " 1)  Reset printer subsystem"
    Write-Host " 2)  Reset Microsoft Teams cache"
    Write-Host " 3)  Reset Outlook profile"
    Write-Host " 4)  Repair network stack (DNS/Winsock/IP)"
    Write-Host " 5)  Diagnose Windows Update and optionally reset components"
    Write-Host " 6)  Collect helpdesk logs (ZIP)"
    Write-Host " 7)  Reset browser profiles (Chrome/Edge)"
    Write-Host " 8)  Check mailbox capacity and retention"
    Write-Host " 9)  Repair OneDrive sync (Soft/Reset + logs)"
    Write-Host "10)  VPN diagnostics (connectivity + routing)"
    Write-Host "11)  BitLocker health check (local machine)"
    Write-Host "12)  Outlook OST rebuild"
    Write-Host "13)  Endpoint pre-flight checks"
    Write-Host "14)  Network performance diagnostics (slow/intermittent)"
    Write-Host "15)  View Network Performance Logs"
    Write-Host "16)  Proxy diagnostics (WinINET/WinHTTP/PAC/WPAD)"
    Write-Host "17)  View Proxy Diagnostics Logs"
    Write-Host "18)  Identity: Sign-in health triage"
    Write-Host "19)  Identity: Unlock AD account"
    Write-Host "20)  Identity: Force AD password reset"
    Write-Host "21)  Identity: Find lockout source (best effort)"
    Write-Host "22)  Wi-Fi diagnostics bundle (slow/unstable wireless)"
    Write-Host "23)  Logon + GPO performance diagnostics"
    Write-Host "24)  View Logon + GPO Diagnostics Logs"
    Write-Host "25)  Endpoint delta (What changed?) report"
    Write-Host "26)  View Endpoint Delta Logs"
    Write-Host "27)  Startup delta (Scheduled Tasks / Startup entries / Services)"
    Write-Host "28)  View Startup Delta Logs"
    Write-Host "29)  File share / mapped drive diagnostics (SMB 445 + auth + mappings)"
    Write-Host "30)  View File Share Diagnostics Logs"
    Write-Host "31)  Print diagnostics (spooler/queue/ports/drivers/events)"
    Write-Host "32)  View Print Diagnostics Logs"
    Write-Host "33)  Microsoft 365 sign-in prompts (Entra and Outlook diagnostics)"
    Write-Host "34)  View Outlook Auth Prompt Logs"
    Write-Host "35)  VPN connected but nothing resolves (Internal DNS diagnostics)"
    Write-Host "36)  View Internal DNS Diagnostics Logs"
    Write-Host "37)  Citrix Gateway & M365 Endpoint Diagnostics"
    Write-Host "38)  Intune app install and Autopilot setup diagnostics"
    Write-Host "39)  Diagnose low free space on C:"
    Write-Host "40)  Crashes and blue screens"
    Write-Host "41)  What's slowing this PC now"
    Write-Host "42)  Camera, microphone and headset check"
    Write-Host "43)  Docks, monitors and USB devices"
    Write-Host "44)  Battery and drive health"
    Write-Host "45)  Repair Windows system files (DISM and SFC)"
    Write-Host "46)  Domain trust, clock and certificates"
    Write-Host "47)  Missing desktop, files or settings (Windows profile)"
    Write-Host "48)  Serial number and driver lookup"
    Write-Host "49)  Clear junk files (temp files and browser caches)"
    Write-Host "50)  Ticket summary to paste into a ticket"
    Write-Host "51)  Check Microsoft Office and optionally repair it"
    Write-Host "52)  Antivirus and firewall status"
    Write-Host "53)  Start menu, taskbar and search check and repair"
    Write-Host "54)  Sleep, wake and shutdown problems"
    Write-Host "55)  Turn antivirus and firewall back on"
    Write-Host " Q)  Quit"
    Write-Host ""
}

$menuActions = @{
    '1' = 'Invoke-ResetPrinter'
    '2' = 'Invoke-ResetTeams'
    '3' = 'Invoke-ResetOutlook'
    '4' = 'Invoke-RepairNetwork'
    '5' = 'Invoke-RepairWindowsUpdate'
    '6' = 'Invoke-CollectHelpdeskLogs'
    '7' = 'Invoke-ResetBrowser'
    '8' = 'Invoke-MailboxCapacityCheck'
    '9' = 'Invoke-OneDriveRepair'
    '10' = 'Invoke-VpnDiagnostics'
    '11' = 'Invoke-BitLockerHealth'
    '12' = 'Invoke-OutlookOstRepair'
    '13' = 'Invoke-PreflightChecks'
    '14' = 'Invoke-NetworkPerformance'
    '15' = 'Invoke-ViewNetworkPerformanceLogs'
    '16' = 'Invoke-ProxyDiagnostics'
    '17' = 'Invoke-ViewProxyLogs'
    '18' = 'Invoke-IdentitySignInHealth'
    '19' = 'Invoke-UnlockAdAccount'
    '20' = 'Invoke-ForceAdPasswordReset'
    '21' = 'Invoke-FindLockoutSource'
    '22' = 'Invoke-WiFiDiagnostics'
    '23' = 'Invoke-LogonGpoDiagnostics'
    '24' = 'Invoke-ViewLogonGpoLogs'
    '25' = 'Invoke-EndpointDelta'
    '26' = 'Invoke-ViewEndpointDeltaLogs'
    '27' = 'Invoke-StartupDelta'
    '28' = 'Invoke-ViewStartupDeltaLogs'
    '29' = 'Invoke-FileShareDiagnostics'
    '30' = 'Invoke-ViewFileShareDiagLogs'
    '31' = 'Invoke-PrintDiagnostics'
    '32' = 'Invoke-ViewPrintDiagLogs'
    '33' = 'Invoke-OutlookAuthDiagnostics'
    '34' = 'Invoke-ViewOutlookAuthLogs'
    '35' = 'Invoke-InternalDnsDiagnostics'
    '36' = 'Invoke-ViewInternalDnsLogs'
    '37' = 'Invoke-CitrixM365Diagnostics'
    '38' = 'Invoke-IntuneDiagnostics'
    '39' = 'Invoke-CDriveSpace'
    '40' = 'Invoke-CrashHistory'
    '41' = 'Invoke-PerformanceNow'
    '42' = 'Invoke-AudioVideoDevices'
    '43' = 'Invoke-DockAndDisplay'
    '44' = 'Invoke-BatteryAndDrive'
    '45' = 'Invoke-RepairSystemFiles'
    '46' = 'Invoke-DomainTrust'
    '47' = 'Invoke-UserProfile'
    '48' = 'Invoke-SerialAndDrivers'
    '49' = 'Invoke-ClearJunkFiles'
    '50' = 'Invoke-TicketSummary'
    '51' = 'Invoke-RepairOffice'
    '52' = 'Invoke-SecurityStatus'
    '53' = 'Invoke-RepairStartAndSearch'
    '54' = 'Invoke-SleepAndPower'
    '55' = 'Invoke-RepairSecurity'
}

function Invoke-MenuOption([string]$Choice) {
    $action = $menuActions[$Choice]
    Write-AuditLog -Severity INFO -Action $action -Message "Started menu option $Choice."
    try {
        & $action
        Write-AuditLog -Severity INFO -Action $action -Message "Menu option $Choice returned normally."
    } catch [OperationCanceledException] {
        Write-AuditLog -Severity WARNING -Action $action -Message "Menu option $Choice cancelled." -Details $_.Exception.Message
    } catch {
        Write-AuditLog -Severity ERROR -Action $action -Message "Menu option $Choice failed." -Details $_.Exception.Message -ErrorAction Continue
        Write-Warning $_.Exception.Message
    }
}

if ($Option) {
    $choices = @($Option.Split(','))
    $unknown = @($choices | Where-Object { -not $menuActions.ContainsKey($_) })
    if ($unknown.Count) { throw "Unknown menu option: $($unknown -join ', '). Choose from 1-55." }
    $position = 0
    foreach ($choice in $choices) {
        $position++
        Write-Host ""
        Write-Host "=== Option $choice ($position of $($choices.Count)) ===" -ForegroundColor Cyan
        Invoke-MenuOption $choice
    }
    Write-Host ""
    Write-Host "Finished. Reports are in $(Get-HelpdeskLogDirectory)" -ForegroundColor Green
    Pause
    return
}

do {
    Show-Menu
    $choice = Read-Host "Select an option"
    if ($choice -eq 'Q') {
        Write-Host "Exiting Helpdesk Toolkit." -ForegroundColor Green
        break
    }

    if ($menuActions.ContainsKey($choice)) {
        Invoke-MenuOption $choice
    } else {
        Write-Host "Invalid selection. Choose 1-55 or Q." -ForegroundColor Yellow
    }
    Pause
} while ($true)
