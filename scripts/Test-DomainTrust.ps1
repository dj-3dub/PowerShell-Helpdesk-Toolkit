<#
.SYNOPSIS
    Checks the domain trust, clock drift and expiring certificates. Read-only.
.DESCRIPTION
    Testing the domain trust needs an elevated PowerShell. User certificates are those of the
    account running this script.
.EXAMPLE
    .\Test-DomainTrust.ps1 -TicketId INC123 -ExpiringDays 45
#>
[CmdletBinding()]
param(
    [ValidatePattern('\A[A-Za-z0-9_-]{1,64}\z')][string]$TicketId,
    [ValidateRange(1, 365)][int]$ExpiringDays = 30
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Common.ps1')

$now = Get-Date
$findings = [Collections.Generic.List[string]]::new()
$skipped = [Collections.Generic.List[string]]::new()
$details = [Collections.Generic.List[string]]::new()

# --- Domain trust ---
$timeSource = 'time.windows.com'
$joined = $false
try {
    $computer = Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop
    $joined = [bool]$computer.PartOfDomain
    if (-not $joined) {
        $details.Add('Domain trust: this PC is not joined to an Active Directory domain. For Entra join, use option 33.')
    } else {
        $timeSource = $computer.Domain
        $details.Add("Domain: $($computer.Domain)")
        if (-not (Test-HelpdeskElevated)) {
            $skipped.Add('Domain trust: testing it needs an elevated PowerShell.')
        } else {
            # The codes are the same in every Windows language, unlike the text around them.
            $output = @(Invoke-HelpdeskCommand nltest.exe "/sc_verify:$($computer.Domain)")
            $codes = @([regex]::Matches(($output -join "`n"), '=\s*(\d+)\s+0x') | ForEach-Object { [int]$_.Groups[1].Value })
            foreach ($line in $output) { if ($line.Trim()) { $details.Add("  $($line.Trim())") } }
            $bad = @($codes | Where-Object { $_ -ne 0 } | Select-Object -Unique)
            if (-not $codes.Count) { $skipped.Add('Domain trust: nltest gave no result. Its output is below.') }
            elseif (-not $bad.Count) { $details.Add('Domain trust: working') }
            elseif ($bad | Where-Object { $_ -in 1311, 1355, 1722 }) { $findings.Add('No domain controller could be reached, so the trust could not be tested. Connect to the office network or VPN and run this again.') }
            elseif ($bad -contains 5) { $findings.Add('The domain controller refused the trust test (access denied). The computer password may be out of step, or the test may not be allowed.') }
            else { $findings.Add("The trust with $($computer.Domain) is broken (code $($bad -join ', ')). Sign in with a local administrator, then in Windows PowerShell 5.1 run: Test-ComputerSecureChannel -Repair -Credential (Get-Credential)") }
        }
    }
} catch {
    $skipped.Add("Domain trust: $($_.Exception.Message)")
}

# --- Clock ---
try {
    $output = @(Invoke-HelpdeskCommand w32tm.exe '/stripchart', "/computer:$timeSource", '/samples:3', '/dataonly')
    $offsets = @([regex]::Matches(($output -join "`n"), '(?m),\s*([+-]\d+[.,]\d+)s') | ForEach-Object { [double]::Parse($_.Groups[1].Value.Replace(',', '.'), [cultureinfo]::InvariantCulture) })
    if (-not $offsets.Count) {
        $skipped.Add("Clock: $timeSource did not answer. The network may block time traffic (UDP 123).")
    } else {
        $offset = $offsets | Sort-Object { [Math]::Abs($_) } | Select-Object -First 1
        $drift = [Math]::Abs($offset)
        $details.Add(('Clock: {0:N1} seconds away from {1}' -f $drift, $timeSource))
        if ($drift -ge 300) { $findings.Add(('The clock is {0:N0} seconds out. Domain sign-in fails beyond 5 minutes by default. In an elevated PowerShell run: w32tm /resync' -f $drift)) }
        elseif ($drift -ge 60) { $findings.Add(('The clock is {0:N0} seconds out. This is not enough to block sign-in by default, but check time sync.' -f $drift)) }
    }
} catch {
    $skipped.Add("Clock: $($_.Exception.Message)")
}

# --- Certificates ---
foreach ($store in @(@{ Path = 'Cert:\LocalMachine\My'; Label = 'computer' }, @{ Path = 'Cert:\CurrentUser\My'; Label = 'user' })) {
    try {
        $certificates = @(Get-ChildItem -Path $store.Path -ErrorAction Stop | Sort-Object NotAfter)
        $owner = if ($store.Label -eq 'user') { " for $(Get-CurrentAccountName)" } else { '' }
        $details.Add('')
        $details.Add("Personal certificates: $($store.Label)$owner")
        if (-not $certificates.Count) { $details.Add('  None') }
        foreach ($certificate in $certificates) {
            $purposes = @($certificate.EnhancedKeyUsageList | ForEach-Object { $_.ObjectId })
            # No listed purpose means the certificate can be used for anything.
            $signIn = -not $purposes.Count -or $purposes -contains '1.3.6.1.5.5.7.3.2'
            $status = if ($certificate.NotAfter -lt $now) { 'EXPIRED' }
                elseif ($certificate.NotBefore -gt $now) { 'NOT YET VALID' }
                elseif ($certificate.NotAfter -lt $now.AddDays($ExpiringDays)) { 'EXPIRES SOON' }
                else { 'OK' }
            $name = if ($certificate.Subject) { $certificate.Subject } else { "(no subject) $($certificate.Thumbprint)" }
            $details.Add(('  {0,-13} {1:yyyy-MM-dd}  {2}' -f $status, $certificate.NotAfter, $name))
            $details.Add("                issued by $($certificate.Issuer)$(if ($signIn) { '; can be used for sign-in' })$(if (-not $certificate.HasPrivateKey) { '; private key missing' })")
            # Entra issues peer-to-peer certificates that last a day, and Windows renews them itself.
            if (-not $signIn -or $certificate.Issuer -like '*MS-Organization-P2P-Access*') { continue }
            $shortLived = ($certificate.NotAfter - $certificate.NotBefore).TotalDays -le 2 * $ExpiringDays
            if ($status -eq 'EXPIRES SOON' -and $shortLived) { continue }
            # An old certificate is harmless once its replacement is in place.
            $replaced = @($certificates | Where-Object { $_.Issuer -eq $certificate.Issuer -and $_.Subject -eq $certificate.Subject -and $_.HasPrivateKey -and
                $_.NotBefore -le $now -and $_.NotAfter -ge $now.AddDays($ExpiringDays) }).Count
            if ($status -ne 'OK' -and -not $replaced) { $findings.Add("The $($store.Label) certificate $name $(switch ($status) { 'EXPIRED' { 'has expired' } 'EXPIRES SOON' { 'expires soon' } default { 'is not valid yet' } }) ($($certificate.NotAfter.ToString('yyyy-MM-dd'))). Wi-Fi or VPN sign-in may depend on it.") }
            elseif ($status -eq 'OK' -and -not $certificate.HasPrivateKey) { $findings.Add("The $($store.Label) certificate $name has no private key, so it cannot be used to sign in.") }
        }
    } catch {
        $skipped.Add("The $($store.Label) certificates: $($_.Exception.Message)")
    }
}

Write-HelpdeskReport -Name 'DomainTrust' -Title 'Domain trust, clock and certificates' -TicketId $TicketId -Finding $findings -Skipped $skipped -Detail $details
