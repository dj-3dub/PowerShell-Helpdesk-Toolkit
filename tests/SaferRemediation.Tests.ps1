Describe 'Safer remediation' {
    BeforeAll {
        $hadRoot = Test-Path Variable:global:RepoRoot
        if ($hadRoot) { $previousRoot = $global:RepoRoot }
        $source = Join-Path $PSScriptRoot '../scripts'
        $toolkit = Join-Path $TestDrive 'toolkit'
        $scripts = Join-Path $toolkit 'scripts'
        New-Item $scripts -ItemType Directory -Force | Out-Null
        foreach ($name in 'Invoke-HelpdeskToolkit','Repair-NetworkStack','Test-ProxyConfiguration') {
            Copy-Item (Join-Path $source "$name.ps1") $scripts
        }
        # Stubbed shared helpers: elevation is controlled by the test, audit entries are recorded.
        Set-Content (Join-Path $scripts 'Common.ps1') @'
$global:RepoRoot = Split-Path $PSScriptRoot -Parent
function Get-HelpdeskLogDirectory { Join-Path $global:RepoRoot 'out/HelpdeskLogs' }
function Test-HelpdeskElevated { $global:FixtureElevated }
function Write-AuditLog($Severity, $Action, $Message, $Details) {
    $global:FixtureAudit.Add("$Severity|$Action|$Message|$Details")
}
'@
        $logs = Join-Path $toolkit 'out/HelpdeskLogs'
    }

    AfterAll {
        if ($hadRoot) { $global:RepoRoot = $previousRoot }
        else { Remove-Variable RepoRoot -Scope Global -ErrorAction SilentlyContinue }
        Remove-Variable FixtureElevated, FixtureAudit, FixtureCalls, FixtureExitCodes -Scope Global -ErrorAction SilentlyContinue
    }

    BeforeEach {
        $global:FixtureElevated = $true
        $global:FixtureAudit = [Collections.Generic.List[string]]::new()
        $global:FixtureCalls = [Collections.Generic.List[string]]::new()
        # Exit code per command line; anything not listed succeeds.
        $global:FixtureExitCodes = @{}
        function Invoke-FixtureCommand([string]$Line) {
            $global:FixtureCalls.Add($Line)
            $global:LASTEXITCODE = if ($global:FixtureExitCodes.ContainsKey($Line)) { $global:FixtureExitCodes[$Line] } else { 0 }
        }
        function ipconfig { Invoke-FixtureCommand ("ipconfig " + ($args -join ' ')) }
        function netsh { Invoke-FixtureCommand ("netsh " + ($args -join ' ')) }
    }

    Context 'Network stack repair' {
        It 'still renews the IP address when release reports a failure' {
            $global:FixtureExitCodes['ipconfig /release'] = 1
            & (Join-Path $scripts 'Repair-NetworkStack.ps1') 3>$null
            $global:FixtureCalls | Should -Be @('ipconfig /flushdns','netsh winsock reset','netsh int ip reset','ipconfig /release','ipconfig /renew')
            $global:FixtureAudit | Should -HaveCount 1
            $global:FixtureAudit[0] | Should -Match '^WARNING\|RepairNetworkStack\|.*ipconfig /release exited with code 1'
        }
        It 'still renews the IP address when release throws' {
            function ipconfig {
                Invoke-FixtureCommand ("ipconfig " + ($args -join ' '))
                if ($args[0] -eq '/release') { throw 'fixture release crash' }
            }
            { & (Join-Path $scripts 'Repair-NetworkStack.ps1') } | Should -Throw '*fixture release crash*'
            $global:FixtureCalls[-1] | Should -Be 'ipconfig /renew'
            $global:FixtureAudit[-1] | Should -Match '^ERROR\|RepairNetworkStack'
        }
        It 'records INFO when every step succeeds' {
            & (Join-Path $scripts 'Repair-NetworkStack.ps1')
            $global:FixtureCalls | Should -HaveCount 5
            $global:FixtureAudit | Should -HaveCount 1
            $global:FixtureAudit[0] | Should -Match '^INFO\|RepairNetworkStack'
        }
        Context 'when the TCP/IP reset partly fails' {
            BeforeEach {
                $global:FixtureExitCodes['netsh int ip reset'] = 1
                $resetOutput = @('Resetting Interface, OK!', 'Resetting , failed.', 'Access is denied.', '',
                    'Restart the computer to complete this action.')
                function netsh {
                    $line = "netsh " + ($args -join ' ')
                    Invoke-FixtureCommand $line
                    if ($line -eq 'netsh int ip reset') { $resetOutput }
                }
            }
            It 'finishes normally with a note for the common single denial' {
                $warnings = & (Join-Path $scripts 'Repair-NetworkStack.ps1') 3>&1 6>$null
                $warnings | Should -BeNullOrEmpty
                $global:FixtureCalls | Should -HaveCount 5
                $global:FixtureCalls[-1] | Should -Be 'ipconfig /renew'
                $global:FixtureAudit | Should -HaveCount 1
                $global:FixtureAudit[0] | Should -Match '^INFO\|RepairNetworkStack\|.*netsh int ip reset exited with code 1\. Output: Resetting , failed\. Access is denied\.'
            }
            It 'still warns when <case>' -ForEach @(
                @{ case = 'a named component fails'; output = @('Resetting Interface, failed.', 'Access is denied.') }
                @{ case = 'a second component fails'; output = @('Resetting , failed.', 'Access is denied.', 'Resetting Route, failed.', 'Access is denied.') }
                @{ case = 'the reason is different'; output = @('Resetting , failed.', 'The system cannot find the file specified.') }
                @{ case = 'netsh gives no reason'; output = @() }
            ) {
                $resetOutput = $output
                $warnings = & (Join-Path $scripts 'Repair-NetworkStack.ps1') 3>&1 6>$null
                "$warnings" | Should -Match 'netsh int ip reset exited with code 1'
                $global:FixtureCalls[-1] | Should -Be 'ipconfig /renew'
                $global:FixtureAudit[0] | Should -Match '^WARNING\|'
            }
            It 'still warns when renew also fails, and records both' {
                $global:FixtureExitCodes['ipconfig /renew'] = 1
                & (Join-Path $scripts 'Repair-NetworkStack.ps1') 3>$null 6>$null
                $global:FixtureAudit | Should -HaveCount 1
                $global:FixtureAudit[0] | Should -Match '^WARNING\|.*Access is denied\..*ipconfig /renew exited with code 1'
            }
        }
        It 'stops before releasing the address when the Winsock reset fails' {
            $global:FixtureExitCodes['netsh winsock reset'] = 1
            { & (Join-Path $scripts 'Repair-NetworkStack.ps1') } | Should -Throw '*winsock reset failed*'
            $global:FixtureCalls | Should -Not -Contain 'ipconfig /release'
        }
        It 'refuses to run without elevation' {
            $global:FixtureElevated = $false
            { & (Join-Path $scripts 'Repair-NetworkStack.ps1') } | Should -Throw '*elevated*'
            $global:FixtureCalls | Should -HaveCount 0
        }
        It 'changes nothing under -WhatIf' {
            & (Join-Path $scripts 'Repair-NetworkStack.ps1') -WhatIf
            $global:FixtureCalls | Should -HaveCount 0
        }
        It 'menu option 4 runs nothing unless the analyst confirms' {
            $answers = [Collections.Generic.Queue[string]]::new()
            foreach ($answer in '4','','Q') { $answers.Enqueue($answer) }
            function Read-Host { $answers.Dequeue() }
            function Pause {}
            function Clear-Host {}
            & (Join-Path $scripts 'Invoke-HelpdeskToolkit.ps1') 6>$null
            $global:FixtureCalls | Should -HaveCount 0
            $global:FixtureAudit | Where-Object { $_ -match 'Menu option 4 cancelled' } | Should -Not -BeNullOrEmpty
        }
    }

    Context 'Proxy remediation' {
        BeforeEach {
            $global:FixtureWinHttp = "Current WinHTTP proxy settings:`n    Proxy Server(s) :  proxy.example.test:8080`n    Bypass List     :  (none)"
            function netsh {
                Invoke-FixtureCommand ("netsh " + ($args -join ' '))
                if (($args -join ' ') -eq 'winhttp show proxy') { $global:FixtureWinHttp }
            }
            function reg.exe { Invoke-FixtureCommand ("reg " + $args[0]) }
            function Invoke-WebRequest { [pscustomobject]@{ StatusCode = 200 } }
            function Get-Service {}
            $global:FixtureAnswer = 'N'
            function Read-Host { $global:FixtureAnswer }
        }
        AfterAll { Remove-Variable FixtureWinHttp, FixtureAnswer -Scope Global -ErrorAction SilentlyContinue }

        It 'leaves a Direct WinHTTP setting alone without asking' {
            $global:FixtureWinHttp = "Current WinHTTP proxy settings:`n    Direct access (no proxy server)."
            Mock Read-Host { 'Y' }
            & (Join-Path $scripts 'Test-ProxyConfiguration.ps1') -EnableSafeRemediation -TicketId direct 6>$null
            $global:FixtureCalls | Should -Not -Contain 'netsh winhttp reset proxy'
            Should -Invoke Read-Host -Times 0 -Exactly
            Get-Content (Join-Path $logs '*_direct.txt') -Raw | Should -Match 'already Direct'
        }
        It 'leaves a configured WinHTTP proxy alone unless the analyst confirms' {
            & (Join-Path $scripts 'Test-ProxyConfiguration.ps1') -EnableSafeRemediation -TicketId declined 6>$null
            $global:FixtureCalls | Should -Not -Contain 'netsh winhttp reset proxy'
            $global:FixtureCalls | Should -Contain 'ipconfig /flushdns'
            Get-Content (Join-Path $logs '*_declined.txt') -Raw | Should -Match 'proxy\.example\.test:8080[\s\S]*left unchanged'
        }
        It 'backs up the setting before resetting it when the analyst confirms' {
            $global:FixtureAnswer = 'Y'
            & (Join-Path $scripts 'Test-ProxyConfiguration.ps1') -EnableSafeRemediation -TicketId confirmed 6>$null
            $export = $global:FixtureCalls.IndexOf('reg export')
            $reset = $global:FixtureCalls.IndexOf('netsh winhttp reset proxy')
            $export | Should -BeGreaterThan -1
            $reset | Should -BeGreaterThan $export
            $global:FixtureAudit | Should -HaveCount 1
            $global:FixtureAudit[0] | Should -Match '^INFO\|ProxyRemediation\|.*_confirmed_WinHttpSettings\.reg'
        }
        It 'does not reset the proxy when the backup fails' {
            $global:FixtureAnswer = 'Y'
            $global:FixtureExitCodes['reg export'] = 1
            & (Join-Path $scripts 'Test-ProxyConfiguration.ps1') -EnableSafeRemediation -TicketId nobackup 6>$null
            $global:FixtureCalls | Should -Not -Contain 'netsh winhttp reset proxy'
            $global:FixtureAudit | Should -HaveCount 0
            Get-Content (Join-Path $logs '*_nobackup.txt') -Raw | Should -Match 'proxy was left unchanged'
        }
        It 'makes no changes without -EnableSafeRemediation' {
            $global:FixtureAnswer = 'Y'
            & (Join-Path $scripts 'Test-ProxyConfiguration.ps1') -TicketId readonly 6>$null
            $global:FixtureCalls | Should -Be @('netsh winhttp show proxy','netsh winhttp show proxy')
        }
    }
}

Describe 'Audit trail' {
    BeforeAll {
        $hadRoot = Test-Path Variable:global:RepoRoot
        if ($hadRoot) { $previousRoot = $global:RepoRoot }
        $hadAudit = Test-Path Variable:global:AuditLogPath
        if ($hadAudit) { $previousAudit = $global:AuditLogPath }
        $previousOs = $env:OS
        $source = Join-Path $PSScriptRoot '../scripts'
        $toolkit = Join-Path $TestDrive 'toolkit'
        $scripts = Join-Path $toolkit 'scripts'
        New-Item $scripts -ItemType Directory -Force | Out-Null
        foreach ($name in 'Common','Test-BitLockerHealth') {
            Copy-Item (Join-Path $source "$name.ps1") $scripts
        }
    }

    AfterAll {
        $env:OS = $previousOs
        if ($hadRoot) { $global:RepoRoot = $previousRoot }
        else { Remove-Variable RepoRoot -Scope Global -ErrorAction SilentlyContinue }
        if ($hadAudit) { $global:AuditLogPath = $previousAudit }
        else { Remove-Variable AuditLogPath -Scope Global -ErrorAction SilentlyContinue }
        Remove-Variable HelpdeskEventLogUnavailable -Scope Global -ErrorAction SilentlyContinue
    }

    It 'warns once when the event log cannot be written and keeps writing the audit file' {
        # Off Windows the event log API is unavailable, which stands in for an unregistered source.
        $env:OS = 'Windows_NT'
        Remove-Variable HelpdeskEventLogUnavailable -Scope Global -ErrorAction SilentlyContinue
        . (Join-Path $scripts 'Common.ps1')
        $warnings = @(
            Write-AuditLog -Severity INFO -Action Fixture -Message 'first' 3>&1
            Write-AuditLog -Severity INFO -Action Fixture -Message 'second' 3>&1
        )
        $warnings | Should -HaveCount 1
        "$($warnings[0])" | Should -Match 'New-EventLog -LogName Application -Source PowerShellHelpdeskToolkit'
        (Get-Content $global:AuditLogPath) -match 'Fixture / *\w*.*(first|second)|(first|second)' | Should -HaveCount 2
    }

    It 'records a BitLocker recovery key export without the key itself' {
        $env:OS = $null
        . (Join-Path $scripts 'Common.ps1')
        function Get-Tpm {}
        function Get-BitLockerVolume {
            [pscustomobject]@{
                MountPoint = 'C:'; VolumeType = 'OperatingSystem'; ProtectionStatus = 'On'
                VolumeStatus = 'FullyEncrypted'; EncryptionPercentage = 100; EncryptionMethod = 'XtsAes256'
                CapacityGB = 100; AutoUnlockEnabled = $null
                KeyProtector = @([pscustomobject]@{ KeyProtectorType = 'RecoveryPassword'; RecoveryPassword = 'fixture-secret' })
            }
        }
        $export = Join-Path $TestDrive 'keys.csv'
        & (Join-Path $scripts 'Test-BitLockerHealth.ps1') -ExportCsv -IncludeRecoveryKeys -OutputPath $export 6>$null 3>$null
        (Import-Csv $export).RecoveryPasswords | Should -Be 'fixture-secret'
        $audit = Get-Content $global:AuditLogPath -Raw
        $audit | Should -Match 'WARNING.*BitLockerRecoveryKeyExport.*1 of 1 volume.*keys\.csv'
        $audit | Should -Not -Match 'fixture-secret'
    }
}
