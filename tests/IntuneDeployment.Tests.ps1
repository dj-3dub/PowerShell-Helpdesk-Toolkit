Describe 'Intune app and Autopilot triage' {
    BeforeAll {
        $scripts = Join-Path $TestDrive 'scripts'
        New-Item $scripts -ItemType Directory | Out-Null
        $entry = Join-Path $scripts 'Test-IntuneDeployment.ps1'
        Copy-Item (Join-Path $PSScriptRoot '../scripts/Test-IntuneDeployment.ps1') $entry
        Set-Content (Join-Path $scripts 'Common.ps1') 'function Get-HelpdeskLogDirectory { $TestDrive }'
        $previousData = $env:ProgramData
        $env:ProgramData = $TestDrive
        $logs = Join-Path $TestDrive 'Microsoft/IntuneManagementExtension/Logs'
        New-Item $logs -ItemType Directory -Force | Out-Null
        $incident = [datetime]'2026-11-10T09:30:00'
        function Get-Service { [pscustomobject]@{ Status='Running' } }
        function Get-WinEvent($FilterHashtable) {
            if ($FilterHashtable.ContainsKey('Id')) {
                [pscustomobject]@{ Id=75; TimeCreated=$incident.AddDays(-2) }
            } else {
                [pscustomobject]@{ Id=404; TimeCreated=$incident; LevelDisplayName='Error' }
            }
        }
        function Read-Report($ticket) {
            Get-Content (Join-Path $TestDrive "IntuneDiag_*_$ticket.txt") -Raw
        }
    }
    AfterAll { $env:ProgramData = $previousData }

    It 'correlates literal app matches and local time while omitting raw messages' {
        @(
            '<![LOG[Suite [A] install failed ErrorCode=0x80070005 private-fixture]LOG]!><time="09:43:20.123" date="11-10-2026" component="IME" type="3">'
            '<![LOG[Suite [A] failed error code=999]LOG]!><time="11:00:01.000" date="11-10-2026" type="3">'
            '<![LOG[Suite A failed error code=888]LOG]!><time="10:00:01.000" date="11-10-2026" type="3">'
            '<![LOG[Suite [A] detection complete]LOG]!><time="10:00:01.000" date="11-10-2026" type="1">'
        ) | Set-Content (Join-Path $logs 'AppWorkload.log')
        & $entry -AppName 'Suite [A]' -IncidentTime $incident -TicketId match
        $report = Read-Report match
        $report | Should -Match 'Latest matching error: 2026-11-10T09:43:20 in AppWorkload.log. Reported code: 0x80070005'
        $report | Should -Match 'Latest matching app record: 2026-11-10T10:00:01'
        $report | Should -Match 'succeeded at .*event 75'
        $report | Should -Match 'ID 404'
        $report | Should -Not -Match 'private-fixture|999|888'
    }
    It 'reports missing sources and includes tenant checks' {
        function Get-WinEvent { throw 'Access denied' }
        & $entry -AppName 'Other' -TicketId missing
        $report = Read-Report missing
        $report | Should -Match 'MDM event channel unavailable: Access denied'
        $report | Should -Match 'Could not read AppActionProcessor.log'
        $report | Should -Match 'No matching error'
        $report | Should -Match 'Tenant check: verify app assignment'
    }
    It 'leaves Autopilot CAB collection off by default' {
        function MdmDiagnosticsTool.exe { throw 'unexpected tool invocation' }
        & $entry -Setup -TicketId setup
        Read-Report setup | Should -Not -Match 'CAB|unexpected tool invocation'
    }
    It 'collects a CAB only when requested and records the outcome for exit code <code>' -ForEach @(
        @{code=0; expected='Autopilot diagnostic CAB:'}
        @{code=4; expected='Autopilot CAB collection failed: MdmDiagnosticsTool exited with code 4'}
    ) {
        function MdmDiagnosticsTool.exe($area,$cab) {
            if ($area -ne 'Autopilot') { throw 'unexpected diagnostic area' }
            if ($code -eq 0) { Set-Content -LiteralPath $cab 'fixture' }
            Set-Variable LASTEXITCODE $code -Scope 1
        }
        & $entry -Setup -CollectAutopilotBundle -TicketId "cab$code"
        Read-Report "cab$code" | Should -Match $expected
    }
}
