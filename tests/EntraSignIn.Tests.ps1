Describe 'Entra sign-in ticket summary' {
    BeforeAll {
        Set-StrictMode -Version Latest
        $source = Join-Path $PSScriptRoot '../scripts'
        . (Join-Path $source 'EntraSignIn.ps1')
        $user = [pscustomobject]@{ Account = 'EXAMPLE\alex'; Upn = 'alex@example.test'; Elevated = $false }
        $status = @(' AzureAdJoined : YES',' DomainJoined : YES',' AzureAdPrt : YES',' NgcSet : NO',' WorkplaceJoined : NO')
    }

    It 'interprets device and user state for matching account <who>' -ForEach @(
        @{ who = 'EXAMPLE\Alex' }, @{ who = 'alex@example.test' }
    ) {
        $summary = Get-EntraSignInSummary $status $user $who
        $summary | Should -Contain 'Device join: Microsoft Entra hybrid joined'
        $summary | Should -Contain 'Primary Refresh Token (PRT): Present'
        $summary | Should -Contain 'Windows Hello key: Absent'
    }

    It 'withholds affected-user findings for <reason>' -ForEach @(
        @{ reason = 'different account'; target = 'EXAMPLE\other'; elevated = $false }
        @{ reason = 'elevated process'; target = 'EXAMPLE\alex'; elevated = $true }
        @{ reason = 'unspecified user'; target = ''; elevated = $false }
        @{ reason = 'unknown elevation'; target = 'EXAMPLE\alex'; elevated = $null }
    ) {
        $context = [pscustomobject]@{ Account = $user.Account; Upn = $user.Upn; Elevated = $elevated }
        $summary = Get-EntraSignInSummary $status $context $target
        $summary | Should -Contain 'Device join: Microsoft Entra hybrid joined'
        $summary -join ' ' | Should -Match 'Unknown \(user context unverified\)'
        $summary -join ' ' | Should -Not -Match 'PRT\): Present'
    }

    It 'distinguishes workplace registration, absent PRT and missing Hello evidence' {
        $summary = Get-EntraSignInSummary @('AzureAdJoined : NO','WorkplaceJoined : YES','AzureAdPrt : NO') $user $user.Upn
        $summary | Should -Contain 'Device join: Not Microsoft Entra joined'
        $summary | Should -Contain 'Workplace registration: Present'
        $summary | Should -Contain 'Primary Refresh Token (PRT): Absent'
        $summary | Should -Contain 'Windows Hello key: Unknown'
        $summary -join ' ' | Should -Match 'last PRT attempt'
    }

    It 'handles absent or unrecognized fields' {
        $summary = Get-EntraSignInSummary @('AzureAdJoined : UNKNOWN','Other : YES') $user $user.Account
        $summary | Should -Contain 'Device join: Unknown'
        $summary | Should -Contain 'Primary Refresh Token (PRT): Unknown'
    }

    It 'records a failed dsregcmd invocation in the report and retains its raw output' {
        $scripts = Join-Path $TestDrive 'scripts'
        New-Item $scripts -ItemType Directory | Out-Null
        foreach ($file in 'EntraSignIn.ps1','Test-OutlookAuthPrompts.ps1') {
            Copy-Item (Join-Path $source $file) $scripts
        }
        Set-Content (Join-Path $scripts 'Common.ps1') 'function Get-HelpdeskLogDirectory { $TestDrive }'
        function dsregcmd.exe { 'AzureAdJoined : YES'; Set-Variable LASTEXITCODE 11 -Scope 1 }
        function whoami.exe { Set-Variable LASTEXITCODE 1 -Scope 1 }
        function cmd {}
        function Get-ItemProperty {}
        function Resolve-DnsName {}
        function Test-NetConnection { [pscustomobject]@{TcpTestSucceeded=$false} }
        & (Join-Path $scripts 'Test-OutlookAuthPrompts.ps1') -TicketId fixture
        $report = Get-Content (Join-Path $TestDrive 'OutlookAuth_*fixture.txt') -Raw
        $report | Should -Match 'dsregcmd exited with code 11'
        $report | Should -Match 'Device join: Unknown'
        Get-Content (Join-Path $TestDrive '*_WORK/dsregcmd_status.txt') | Should -Be 'AzureAdJoined : YES'
    }
}
