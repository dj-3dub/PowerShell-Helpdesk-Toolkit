<#
.SYNOPSIS
    Force an Active Directory password reset (with confirmation).

.DESCRIPTION
    Resets the user's password in AD and (optionally) sets ChangePasswordAtLogon.
    This is an impactful action - script includes confirmation prompts.

.PARAMETER Identity
    sAMAccountName, UPN or DOMAIN\user.

.PARAMETER TicketId
    Optional ticket identifier used in log naming.

.EXAMPLE
    .\Force-PasswordReset.ps1 -Identity jdoe

.EXAMPLE
    .\Force-PasswordReset.ps1 -Identity jdoe@contoso.com -TicketId INC12345
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)]
    [string]$Identity,

    [string]$TicketId
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# Load common utilities
. (Join-Path $PSScriptRoot 'Common.ps1')

$logsRoot  = Join-Path -Path $global:RepoRoot -ChildPath 'out\HelpdeskLogs'

if (-not (Test-Path $logsRoot)) {
    New-Item -Path $logsRoot -ItemType Directory -Force | Out-Null
}

$hostname  = $env:COMPUTERNAME
$timestamp = Get-Date -Format 'yyyyMMdd-HHmmss'

$base = @("ResetPwdAD", $hostname, $timestamp)
if ($TicketId) { $base += $TicketId }
$logPath = Join-Path $logsRoot (($base -join '_') + ".txt")

function LogLine {
    param([string]$Text)
    if ($Text -eq $null) { return }
    $Text | Out-File -FilePath $logPath -Encoding UTF8 -Append
    Write-Host $Text
}

function Section {
    param([string]$Title)
    $line = ('=' * 70)
    LogLine ""
    LogLine $line
    LogLine ("== {0}" -f $Title)
    LogLine $line
}

Section "Force AD password reset"
LogLine ("Identity: {0}" -f $Identity)
LogLine ("Time: {0}" -f (Get-Date))
LogLine ("Log: {0}" -f $logPath)

try {
    Get-Command Get-ADUser -ErrorAction Stop | Out-Null
    Get-Command Set-ADAccountPassword -ErrorAction Stop | Out-Null
    Get-Command Set-ADUser -ErrorAction Stop | Out-Null
} catch {
    LogLine "AD module not available (RSAT required). Cannot reset password."
    LogLine "Done."
    return
}

try {
    $target = Resolve-HelpdeskADAccount -Identity $Identity -Properties Enabled
    $u = $target.User
    $writeParameters = $target.WriteParameters
    LogLine ("Found: {0}, Enabled: {1}" -f $u.SamAccountName, $u.Enabled)

    if (-not $u.Enabled) {
        LogLine "Account is disabled. Resetting password may not help."
    }

    LogLine ""
    LogLine "You will be prompted for a temporary password (secure)."
    LogLine "Best practice: require change at next logon."

    $confirm = Read-Host "Proceed with password reset for $($u.DistinguishedName)? (Y/N)"
    if ($confirm -notmatch '^[Yy]') {
        LogLine "Cancelled by operator."
        return
    }

    $tempPwd = Read-Host -AsSecureString "Enter temporary password"

    $setChange = Read-Host "Require change at next logon? (Y/N, default Y)"
    $requireChange = -not ($setChange -match '^[Nn]')

    if (-not $PSCmdlet.ShouldProcess($u.DistinguishedName, "Set-ADAccountPassword -Reset")) { return }
    Set-ADAccountPassword @writeParameters -Reset -NewPassword $tempPwd
} catch {
    LogLine ("Password reset failed: {0}" -f $_.Exception.Message)
    Write-AuditLog -Severity ERROR -Action "ForceADPasswordReset" -Message "Failed to reset AD password for $Identity." -Details $_.Exception.Message
    throw
}

LogLine "Password reset successful."
Write-AuditLog -Severity INFO -Action "ForceADPasswordReset" -Message "Successfully reset AD password for $($u.DistinguishedName)."

if ($requireChange) {
    try {
        Set-ADUser @writeParameters -ChangePasswordAtLogon $true
    } catch {
        $outcome = "Password reset succeeded for $($u.DistinguishedName), but setting ChangePasswordAtLogon failed. Verify the setting and retry only that step."
        LogLine "$outcome $($_.Exception.Message)"
        Write-AuditLog -Severity ERROR -Action "ForceADPasswordReset" -Message $outcome -Details $_.Exception.Message
        throw "$outcome $($_.Exception.Message)"
    }
    LogLine "Set ChangePasswordAtLogon = true"
    Write-AuditLog -Severity INFO -Action "ForceADPasswordReset" -Message "Set ChangePasswordAtLogon for $($u.DistinguishedName)."
}

Section "Complete"
LogLine "Done."
