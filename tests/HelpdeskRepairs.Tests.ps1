Describe 'High-priority helpdesk repairs' {
    BeforeAll {
        $hadRoot = Test-Path Variable:global:RepoRoot
        if ($hadRoot) { $previousRoot = $global:RepoRoot }
        $source = Join-Path $PSScriptRoot '../scripts'
        $scripts = Join-Path $TestDrive 'toolkit/scripts'
        New-Item $scripts -ItemType Directory -Force | Out-Null
        foreach ($name in 'Reset-TeamsCache','Test-FileShareAndMappedDrives','Test-CitrixGatewayAndM365Endpoints') {
            Copy-Item (Join-Path $source "$name.ps1") $scripts
        }
        # Keep the real entry points while isolating the shared filesystem and event log sinks.
        Set-Content (Join-Path $scripts 'Common.ps1') @'
$global:RepoRoot = Split-Path $PSScriptRoot -Parent
function Get-HelpdeskLogDirectory { Join-Path $global:RepoRoot 'out\HelpdeskLogs' }
function Write-AuditLog($Severity, $Action, $Message, $Details) {
    if ($Severity -eq 'ERROR') { throw "$Message $Details" }
}
function Assert-SessionUserContext($Operation) {}
'@
    }

    AfterAll {
        if ($hadRoot) { $global:RepoRoot = $previousRoot }
        else { Remove-Variable RepoRoot -Scope Global -ErrorAction SilentlyContinue }
    }

    Context 'Teams cache reset' {
        BeforeEach {
            $oldRoaming = $env:APPDATA
            $oldLocal = $env:LOCALAPPDATA
            $env:APPDATA = Join-Path $TestDrive 'roaming'
            $env:LOCALAPPDATA = Join-Path $TestDrive 'local'
            $classic = Join-Path $env:APPDATA 'Microsoft/Teams'
            $modern = Join-Path $env:LOCALAPPDATA 'Packages/MSTeams_8wekyb3d8bbwe/LocalCache/Microsoft/MSTeams'
            $installation = Join-Path $env:LOCALAPPDATA 'Microsoft/Teams'
            $addin = Join-Path $env:LOCALAPPDATA 'Microsoft/TeamsMeetingAddin'
            foreach ($folder in $classic,$modern,$installation,$addin) {
                New-Item $folder -ItemType Directory -Force | Out-Null
                Set-Content (Join-Path $folder 'sample') 'fixture'
            }
            Set-Content (Join-Path $installation 'Update.exe') 'fixture'
            Mock Get-Process {}
            Mock Start-Process {}
            function Get-AppxPackage { param($Name) [pscustomobject]@{ InstallLocation = $TestDrive } }
        }
        AfterEach {
            $env:APPDATA = $oldRoaming
            $env:LOCALAPPDATA = $oldLocal
        }
        It 'clears both caches, preserves installed files and opens the modern client' {
            & (Join-Path $scripts 'Reset-TeamsCache.ps1') -Restart
            Test-Path (Join-Path $classic 'sample') | Should -BeFalse
            Test-Path (Join-Path $modern 'sample') | Should -BeFalse
            Test-Path (Join-Path $installation 'Update.exe') | Should -BeTrue
            Test-Path (Join-Path $addin 'sample') | Should -BeTrue
            Should -Invoke Start-Process -Times 1 -Exactly -ParameterFilter { $FilePath -like '*ms-teams.exe' }
        }
        It 'previews without closing clients, deleting files or restarting Teams' {
            & (Join-Path $scripts 'Reset-TeamsCache.ps1') -Restart -WhatIf
            Test-Path (Join-Path $classic 'sample') | Should -BeTrue
            Test-Path (Join-Path $modern 'sample') | Should -BeTrue
            Should -Invoke Get-Process -Times 0 -Exactly
            Should -Invoke Start-Process -Times 0 -Exactly
        }
    }

    Context 'SMB cleanup prompt' {
        BeforeEach {
            function Get-NetRoute {}
            function Get-NetAdapter {}
            function Get-NetIPConfiguration {}
            function Get-SmbMapping {}
            function cmd {}
            $calls = [Collections.Generic.List[object]]::new()
            function net.exe { $calls.Add($args); $script:LASTEXITCODE = 0 }
            function Read-Host($Prompt) {
                if ($Prompt -like "Run 'net use'*") { return 'Y' }
                if ($Prompt -like 'Enter server name*') { return $serverInput }
                return 'N'
            }
        }
        It 'passes the server as a single UNC argument' {
            $serverInput = 'files-01.example.test'
            & (Join-Path $scripts 'Test-FileShareAndMappedDrives.ps1') -EnableSafeRemediation
            $calls.Count | Should -Be 1
            ($calls[0] -join '|') | Should -Be 'use|\\files-01.example.test|/delete|/y'
        }
        It 'rejects invalid server input before invoking net.exe' {
            $serverInput = 'files&01'
            & (Join-Path $scripts 'Test-FileShareAndMappedDrives.ps1') -EnableSafeRemediation
            $calls.Count | Should -Be 0
            $logs = Get-ChildItem (Join-Path $TestDrive 'toolkit/out/HelpdeskLogs') -Filter '*.txt'
            ($logs | Select-String -SimpleMatch 'Enter a hostname') | Should -Not -BeNullOrEmpty
        }
    }

    Context 'Citrix gateway TCP result' {
        It 'reports TCP=<tcp> with timing=<timing>' -ForEach @(
            @{ tcp = $true; timing = 'absent'; expected = 'TCP Connection to Citrix Gateway succeeded.' }
            @{ tcp = $true; timing = 'null'; expected = 'TCP Connection to Citrix Gateway succeeded.' }
            @{ tcp = $true; timing = 'present'; expected = 'TCP Connection to Citrix Gateway succeeded. RTT: 8 ms' }
            @{ tcp = $false; timing = 'present'; expected = 'TCP Connection to Citrix Gateway failed!' }
        ) {
            function Get-NetAdapter {}
            function Resolve-DnsName { [pscustomobject]@{ IPAddress = '192.0.2.1' } }
            function Test-NetConnection {
                $result = @{ TcpTestSucceeded = $tcp }
                if ($timing -eq 'null') { $result.PingReplyDetails = $null }
                if ($timing -eq 'present') { $result.PingReplyDetails = [pscustomobject]@{ RoundtripTime = 8 } }
                [pscustomobject]$result
            }
            & (Join-Path $scripts 'Test-CitrixGatewayAndM365Endpoints.ps1') -CitrixGateway gateway.example.test -TicketId "$tcp-$timing"
            $report = Get-ChildItem (Join-Path $TestDrive 'toolkit/out/HelpdeskLogs') -Filter "*_$tcp-$timing.txt"
            $report | Select-String -SimpleMatch $expected | Should -Not -BeNullOrEmpty
        }
    }
}
