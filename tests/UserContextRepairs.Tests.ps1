Describe 'User-context repairs' {
    BeforeAll {
        $hadRoot = Test-Path Variable:global:RepoRoot
        if ($hadRoot) { $previousRoot = $global:RepoRoot }
        $hadAudit = Test-Path Variable:global:AuditLogPath
        if ($hadAudit) { $previousAudit = $global:AuditLogPath }
        $source = Join-Path $PSScriptRoot '../scripts'
        $toolkit = Join-Path $TestDrive 'toolkit'
        $scripts = Join-Path $toolkit 'scripts'
        New-Item $scripts -ItemType Directory -Force | Out-Null
        foreach ($name in 'Common','Reset-OutlookProfile','Reset-BrowserProfile','Repair-WindowsUpdate','Repair-OutlookOst') {
            Copy-Item (Join-Path $source "$name.ps1") $scripts
        }
        $oldOS = $env:OS
        $oldLocal = $env:LOCALAPPDATA
        $env:OS = $null
        . (Join-Path $scripts 'Common.ps1')

        function New-FixtureProcess([string]$Name, [int]$SessionId, [int]$Id) {
            $process = [pscustomobject]@{ ProcessName = $Name; Id = $Id; SessionId = $SessionId; HasExited = $false }
            $process | Add-Member ScriptMethod Refresh {}
            $process
        }
        function Get-AuditText {
            if (Test-Path $global:AuditLogPath) { Get-Content $global:AuditLogPath -Raw } else { '' }
        }
    }

    AfterAll {
        $env:OS = $oldOS
        $env:LOCALAPPDATA = $oldLocal
        if ($hadRoot) { $global:RepoRoot = $previousRoot }
        else { Remove-Variable RepoRoot -Scope Global -ErrorAction SilentlyContinue }
        if ($hadAudit) { $global:AuditLogPath = $previousAudit }
        else { Remove-Variable AuditLogPath -Scope Global -ErrorAction SilentlyContinue }
    }

    BeforeEach {
        Remove-Item $global:AuditLogPath -ErrorAction SilentlyContinue
        Mock Get-CurrentSessionId { 1 }
        Mock Get-CurrentAccountName { 'CONTOSO\jdoe' }
        Mock Get-SessionDesktopUser { 'CONTOSO\jdoe' }
    }

    Context 'Session-scoped process stop' {
        It 'stops matching processes only in the current session' {
            Mock Get-Process {
                New-FixtureProcess outlook 1 10
                New-FixtureProcess outlook 2 20
                New-FixtureProcess outlook 3 30
            }
            Mock Stop-Process {}
            Stop-SessionProcess -Name outlook
            Should -Invoke Stop-Process -Times 1 -Exactly
            Should -Invoke Stop-Process -Times 1 -Exactly -ParameterFilter { $Id -eq 10 }
        }
        It 'ignores a process that exits before it can be stopped' {
            Mock Get-Process {
                $process = New-FixtureProcess outlook 1 10
                $process | Add-Member ScriptMethod Refresh { $this.HasExited = $true } -Force
                $process
            }
            Mock Stop-Process { throw 'process has exited' }
            { Stop-SessionProcess -Name outlook } | Should -Not -Throw
        }
        It 'closes browsers only in the current session' {
            $env:LOCALAPPDATA = Join-Path $TestDrive 'local-browser'
            Mock Get-Process {
                New-FixtureProcess msedge 1 10
                New-FixtureProcess msedge 7 70
            }
            Mock Stop-Process {}
            & (Join-Path $scripts 'Reset-BrowserProfile.ps1') -Browser Edge -ClearCacheOnly
            Should -Invoke Stop-Process -Times 1 -Exactly -ParameterFilter { $Id -eq 10 }
            Should -Invoke Stop-Process -Times 0 -Exactly -ParameterFilter { $Id -eq 70 }
        }
    }

    Context 'Signed-in user guard' {
        It 'allows the signed-in user, compared case-insensitively' {
            Mock Get-SessionDesktopUser { 'contoso\JDOE' }
            { Assert-SessionUserContext -Operation 'Fixture' } | Should -Not -Throw
        }
        It 'refuses when PowerShell runs as a different account' {
            Mock Get-CurrentAccountName { 'CONTOSO\adm-analyst' }
            { Assert-SessionUserContext -Operation 'Fixture' } | Should -Throw '*CONTOSO\adm-analyst*CONTOSO\jdoe*'
        }
        It 'stops an OST rebuild when the desktop user cannot be verified' {
            Mock Get-SessionDesktopUser { $null }
            Mock Stop-SessionProcess {}
            { & (Join-Path $scripts 'Repair-OutlookOst.ps1') 2>$null } | Should -Throw '*verified desktop user*'
            Should -Invoke Stop-SessionProcess -Times 0 -Exactly
        }
        It 'refuses when the running account cannot be verified' {
            Mock Get-CurrentAccountName { $null }
            { Assert-SessionUserContext -Operation 'Fixture' } | Should -Throw '*verified desktop user*'
        }
        It 'stops an Outlook profile reset before closing Outlook for the wrong account' {
            Mock Get-CurrentAccountName { 'CONTOSO\adm-analyst' }
            Mock Stop-SessionProcess {}
            { & (Join-Path $scripts 'Reset-OutlookProfile.ps1') 2>$null } | Should -Throw '*adm-analyst*'
            Should -Invoke Stop-SessionProcess -Times 0 -Exactly
            Get-AuditText | Should -Match '\[ERROR\].*Failed to reset Outlook profile'
        }
    }

    Context 'Windows Update component reset' {
        BeforeEach {
            $oldSystemRoot = $env:SystemRoot
            $env:SystemRoot = Join-Path $TestDrive "windows-$([guid]::NewGuid().ToString('N'))"
            $dist = Join-Path $env:SystemRoot 'SoftwareDistribution'
            New-Item (Join-Path $dist 'DataStore') -ItemType Directory -Force | Out-Null
            Set-Content (Join-Path $dist 'DataStore/DataStore.edb') 'history'
            # Service cmdlets are Windows-only, so define stand-ins before mocking them.
            function Get-Service { param($Name, $ErrorAction) }
            function Stop-Service { param($Name, [switch]$Force) }
            function Start-Service { param($Name, $ErrorAction) }
            Mock Get-Service { [pscustomobject]@{ Name = $Name } }
            Mock Stop-Service {}
            Mock Start-Service {}
        }
        AfterEach { $env:SystemRoot = $oldSystemRoot }

        It 'renames SoftwareDistribution so the update history is kept' {
            & (Join-Path $scripts 'Repair-WindowsUpdate.ps1')
            Test-Path $dist | Should -BeFalse
            $archived = @(Get-ChildItem $env:SystemRoot -Directory -Filter 'SoftwareDistribution.old-*')
            $archived.Count | Should -Be 1
            Get-Content (Join-Path $archived[0].FullName 'DataStore/DataStore.edb') | Should -Be 'history'
            Should -Invoke Start-Service -Times 3 -Exactly
            Get-AuditText | Should -Match 'renamed SoftwareDistribution to SoftwareDistribution\.old-'
        }
        It 'changes nothing during a preview' {
            & (Join-Path $scripts 'Repair-WindowsUpdate.ps1') -WhatIf
            Test-Path (Join-Path $dist 'DataStore/DataStore.edb') | Should -BeTrue
            Should -Invoke Stop-Service -Times 0 -Exactly
        }
    }

    Context 'Outlook OST rebuild' {
        BeforeEach {
            $env:LOCALAPPDATA = Join-Path $TestDrive "local-$([guid]::NewGuid().ToString('N'))"
            $outlook = Join-Path $env:LOCALAPPDATA 'Microsoft/Outlook'
            New-Item $outlook -ItemType Directory -Force | Out-Null
            Set-Content (Join-Path $outlook 'jdoe@contoso.com.ost') 'mail'
            Set-Content (Join-Path $outlook 'shared@contoso.com.ost') 'mail'
            Mock Stop-SessionProcess {}
            Mock Start-Sleep {}
        }

        It 'closes Outlook in this session and renames only the matching OST' {
            & (Join-Path $scripts 'Repair-OutlookOst.ps1') -Identity 'jdoe@'
            Should -Invoke Stop-SessionProcess -Times 1 -Exactly -ParameterFilter { $Name -contains 'outlook' }
            Test-Path (Join-Path $outlook 'jdoe@contoso.com.ost') | Should -BeFalse
            @(Get-ChildItem $outlook -Filter 'jdoe@contoso.com.ost.rebuilt-*').Count | Should -Be 1
            Test-Path (Join-Path $outlook 'shared@contoso.com.ost') | Should -BeTrue
            Get-AuditText | Should -Match '\[INFO\].*Renamed 1 OST file'
        }
        It 'does not rename an OST whose backup fails, and records a warning' {
            Mock Copy-Item { throw 'disk full' }
            & (Join-Path $scripts 'Repair-OutlookOst.ps1') -Backup 3>$null
            Test-Path (Join-Path $outlook 'jdoe@contoso.com.ost') | Should -BeTrue
            Test-Path (Join-Path $outlook 'shared@contoso.com.ost') | Should -BeTrue
            Get-AuditText | Should -Match '\[WARNING\].*Renamed 0 of 2.*backup failed: disk full'
        }
        It 'records a warning, not success, when a rename fails' {
            Mock Rename-Item { Move-Item -LiteralPath $LiteralPath -Destination (Join-Path (Split-Path $LiteralPath) $NewName) }
            Mock Rename-Item { throw 'file in use' } -ParameterFilter { $LiteralPath -like '*shared*' }
            & (Join-Path $scripts 'Repair-OutlookOst.ps1') 3>$null
            Get-AuditText | Should -Match '\[WARNING\].*Renamed 1 of 2.*rename failed: file in use'
        }
        It 'changes nothing during a preview' {
            & (Join-Path $scripts 'Repair-OutlookOst.ps1') -WhatIf
            Should -Invoke Stop-SessionProcess -Times 0 -Exactly
            @(Get-ChildItem $outlook -Filter '*.ost').Count | Should -Be 2
        }
        It 'refuses to run for a different account' {
            Mock Get-CurrentAccountName { 'CONTOSO\adm-analyst' }
            { & (Join-Path $scripts 'Repair-OutlookOst.ps1') 2>$null } | Should -Throw '*adm-analyst*'
            Should -Invoke Stop-SessionProcess -Times 0 -Exactly
            @(Get-ChildItem $outlook -Filter '*.ost').Count | Should -Be 2
        }
    }
}
