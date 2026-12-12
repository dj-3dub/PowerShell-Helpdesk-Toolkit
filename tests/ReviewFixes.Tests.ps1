Describe 'Review fixes' {
    BeforeAll {
        $hadRoot = Test-Path Variable:global:RepoRoot
        if ($hadRoot) { $previousRoot = $global:RepoRoot }
        $hadAudit = Test-Path Variable:global:AuditLogPath
        if ($hadAudit) { $previousAudit = $global:AuditLogPath }
        $source = Join-Path $PSScriptRoot '../scripts'
        $toolkit = Join-Path $TestDrive 'toolkit'
        $scripts = Join-Path $toolkit 'scripts'
        New-Item $scripts -ItemType Directory -Force | Out-Null
        # The real Common.ps1 writes only under the copied toolkit; the event log is skipped off Windows.
        foreach ($name in 'Common','Unlock-UserAccount','Force-PasswordReset','Find-UserLockoutSource','Test-BitLockerHealth') {
            Copy-Item (Join-Path $source "$name.ps1") $scripts
        }
        $env:OS = $null
        . (Join-Path $scripts 'Common.ps1')
        $logs = Get-HelpdeskLogDirectory
    }

    AfterAll {
        if ($hadRoot) { $global:RepoRoot = $previousRoot }
        else { Remove-Variable RepoRoot -Scope Global -ErrorAction SilentlyContinue }
        if ($hadAudit) { $global:AuditLogPath = $previousAudit }
        else { Remove-Variable AuditLogPath -Scope Global -ErrorAction SilentlyContinue }
        # Stubs run inside the scripts under test, so they record calls in global variables.
        Remove-Variable ReviewAdCalls, ReviewUnlocked, ReviewChanges -Scope Global -ErrorAction SilentlyContinue
    }

    Context 'Output locations and Program Files (x86) paths' {
        It 'resolves the repository root one level above scripts' {
            $bad = Get-ChildItem $source -Filter *.ps1 |
                Select-String -SimpleMatch 'Split-Path -Path (Split-Path -Path $PSScriptRoot -Parent) -Parent'
            $bad | Should -BeNullOrEmpty
        }
        It 'uses the braced form for ProgramFiles(x86) inside strings' {
            $bad = Get-ChildItem $source -Filter *.ps1 | Select-String -SimpleMatch '"$env:ProgramFiles(x86)'
            $bad | Should -BeNullOrEmpty
        }
        It 'writes the BitLocker CSV under the repository out folder' {
            function Get-Tpm {}
            function Get-BitLockerVolume {
                [pscustomobject]@{
                    MountPoint = 'C:'; VolumeType = 'OperatingSystem'; ProtectionStatus = 'On'
                    VolumeStatus = 'FullyEncrypted'; EncryptionPercentage = 100; EncryptionMethod = 'XtsAes256'
                    CapacityGB = 100; AutoUnlockEnabled = $null
                    KeyProtector = @([pscustomobject]@{ KeyProtectorType = 'Tpm'; RecoveryPassword = $null })
                }
            }
            & (Join-Path $scripts 'Test-BitLockerHealth.ps1') -ExportCsv
            @(Get-ChildItem (Join-Path $toolkit 'out/BitLocker') -Filter *.csv).Count | Should -Be 1
            Test-Path (Join-Path $TestDrive 'exports') | Should -BeFalse
        }
    }

    Context 'Audit log errors' {
        It 'records an ERROR entry without terminating a caller that uses Stop' {
            $ErrorActionPreference = 'Stop'
            $reached = $false
            try { throw 'boom' } catch {
                Write-AuditLog -Severity ERROR -Action Fixture -Message 'failed' 2>$null
                $reached = $true
            }
            $reached | Should -BeTrue
            Get-Content $global:AuditLogPath -Raw | Should -Match '\[ERROR\].*Fixture / *\w*.*failed|\[ERROR\].*failed'
        }
    }

    Context 'AD identity resolution' {
        BeforeEach {
            $global:ReviewAdCalls = [Collections.Generic.List[string]]::new()
            function Get-ADUser {
                param($Identity, $Filter, $Properties)
                if ($Filter) { $global:ReviewAdCalls.Add("Filter:$Filter") } else { $global:ReviewAdCalls.Add("Identity:$Identity") }
                [pscustomobject]@{ SamAccountName = 'jdoe'; Enabled = $true; LockedOut = $true; DistinguishedName = 'CN=jdoe' }
            }
        }
        It 'looks up a UPN with a filter' {
            (Get-HelpdeskADUser -Identity 'jdoe@contoso.com').SamAccountName | Should -Be 'jdoe'
            $global:ReviewAdCalls | Should -Be @("Filter:UserPrincipalName -eq 'jdoe@contoso.com'")
        }
        It 'strips the domain from DOMAIN\user' {
            $null = Get-HelpdeskADUser -Identity 'CONTOSO\jdoe'
            $global:ReviewAdCalls | Should -Be @('Identity:jdoe')
        }
        It 'escapes quotes in a UPN filter' {
            $null = Get-HelpdeskADUser -Identity "o'brien@contoso.com"
            $global:ReviewAdCalls | Should -Be @("Filter:UserPrincipalName -eq 'o''brien@contoso.com'")
        }
        It 'fails when no user has the UPN' {
            function Get-ADUser { param($Identity, $Filter, $Properties) }
            { Get-HelpdeskADUser -Identity 'nobody@contoso.com' } | Should -Throw '*No AD user*'
        }
        It 'unlocks the account resolved from a UPN' {
            $global:ReviewUnlocked = $null
            function Unlock-ADAccount { param($Identity) $global:ReviewUnlocked = $Identity }
            Mock Read-Host { 'Y' }
            & (Join-Path $scripts 'Unlock-UserAccount.ps1') -Identity 'jdoe@contoso.com'
            $global:ReviewUnlocked.DistinguishedName | Should -Be 'CN=jdoe'
        }
        It 'makes no AD changes during a password reset preview' {
            $global:ReviewChanges = [Collections.Generic.List[string]]::new()
            function Set-ADAccountPassword { param($Identity, [switch]$Reset, $NewPassword) $global:ReviewChanges.Add('password') }
            function Set-ADUser { param($Identity, $ChangePasswordAtLogon) $global:ReviewChanges.Add('mustchange') }
            Mock Read-Host { 'Y' }
            & (Join-Path $scripts 'Force-PasswordReset.ps1') -Identity 'jdoe' -WhatIf
            $global:ReviewChanges.Count | Should -Be 0
            & (Join-Path $scripts 'Force-PasswordReset.ps1') -Identity 'jdoe'
            $global:ReviewChanges | Should -Be @('password','mustchange')
        }
    }

    Context 'Lockout source search' {
        It 'finds the target user behind more than MaxEvents events for other users' {
            function New-FixtureEvent([string]$User, [int]$Id) {
                $xml = "<Event><EventData><Data Name='TargetUserName'>$User</Data><Data Name='CallerComputerName'>PC-$User</Data></EventData></Event>"
                $record = [pscustomobject]@{ TimeCreated = Get-Date; RecordId = $Id; Xml = $xml }
                $record | Add-Member ScriptMethod ToXml { $this.Xml }
                $record
            }
            function Get-WinEvent {
                param($FilterHashtable, $ErrorAction)
                foreach ($i in 1..30) { New-FixtureEvent "other$i" $i }
                New-FixtureEvent 'JDoe' 99
            }
            & (Join-Path $scripts 'Find-UserLockoutSource.ps1') -Identity 'jdoe@contoso.com' -MaxEvents 5
            $report = Get-Content (Get-ChildItem $logs -Filter 'LockoutSource_*.txt' | Select-Object -Last 1).FullName -Raw
            $report | Should -Match 'Found 1 matching 4740 event'
            $report | Should -Match 'PC-JDoe'
            $report | Should -Not -Match 'ERROR reading Security log'
        }
    }
}
