Describe 'Windows Update ticket triage' {
    BeforeAll {
        $scripts = Join-Path $TestDrive 'scripts'
        New-Item $scripts -ItemType Directory | Out-Null
        $source = Join-Path $PSScriptRoot '../scripts'
        foreach ($file in 'Test-WindowsUpdateHealth.ps1','Invoke-HelpdeskToolkit.ps1') {
            Copy-Item (Join-Path $source $file) $scripts
        }
        $entry = Join-Path $scripts 'Test-WindowsUpdateHealth.ps1'
        Set-Content (Join-Path $scripts 'Common.ps1') @'
function Get-HelpdeskLogDirectory { $TestDrive }
function Write-AuditLog($Severity,$Action,$Message,$Details) { }
'@
        function Get-Report($ticket) { Get-Content (Join-Path $TestDrive "WindowsUpdate_*_$ticket.txt") -Raw }
        $savedDrive = $env:SystemDrive
        $env:SystemDrive = 'C:'
        function Get-PSDrive { [pscustomobject]@{Free=8GB} }
        function Test-Path($LiteralPath) { $LiteralPath -like '*RebootPending' }
    }
    AfterAll { $env:SystemDrive = $savedDrive }

    It 'keeps a later successful retry visible and filters history by exact KB and operation' {
        $records = foreach ($row in @(
            @(1,'KB123456',2,0), @(2,'KB123456',4,-1), @(1,'KB1234567',4,-2), @(1,'KB123456',4,-2147024784)
        )) {
            [pscustomobject]@{ Operation=$row[0]; Title=$row[1]; ResultCode=$row[2]; HResult=$row[3]
                Date=[datetime]'2026-10-01'; ServerSelection=1 }
        }
        $searcher = [pscustomobject]@{}
        $searcher | Add-Member ScriptMethod GetTotalHistoryCount { 220 }
        $searcher | Add-Member ScriptMethod QueryHistory { param($start,$count)
            if ($start -ne 0 -or $count -ne 200) { throw 'unexpected query bounds' }
            $records
        }
        $session = [pscustomobject]@{}
        $session | Add-Member ScriptMethod CreateUpdateSearcher { $searcher }
        function New-Object($ComObject) {
            if ($ComObject -eq 'Microsoft.Update.Session') { return $session }
            [pscustomobject]@{ RebootRequired=$false }
        }
        & $entry -KB 123456 -TicketId retry
        $report = Get-Report retry
        $report | Should -Match 'Last installation attempt: .*KB123456 \| Succeeded'
        $report | Should -Match 'Earlier installation issue: .*HRESULT 0x80070070 \| Managed server'
        $report | Should -Match 'Matching attempts: 2'
        $report | Should -Match 'Component servicing restart pending: True'
        $report | Should -Match 'Windows Update restart required: False'
        $report | Should -Match 'System drive C: free: 8'
        $report | Should -Match 'UseWUServer=not configured'
        $report | Should -Not -Match 'KB1234567'
    }

    It 'reports unavailable sources while retaining independent evidence' {
        function New-Object { throw 'Access denied' }
        & $entry -TicketId denied
        $report = Get-Report denied
        $report | Should -Match 'Update history unavailable or incomplete: Access denied'
        $report | Should -Match 'restart status unavailable: Access denied'
        $report | Should -Match 'System drive C: free: 8'
    }

    It 'runs the repair <repairs> times for answer "<answer>" with collection failure=<fails>' -ForEach @(
        @{answer=''; repairs=0; fails=$false}
        @{answer='Yes'; repairs=1; fails=$false}
        @{answer='Yes'; repairs=0; fails=$true}
    ) {
        $actions = [Collections.Generic.List[string]]::new()
        $answers = [Collections.Generic.Queue[string]]::new()
        foreach ($value in '5','ticket','KB123456') { $answers.Enqueue($value) }
        if (-not $fails) { $answers.Enqueue($answer) }
        $answers.Enqueue('Q')
        function Read-Host { $answers.Dequeue() }
        function Clear-Host {}
        function Pause {}
        # Replace both actions in a separate launcher fixture. No Windows service can be touched.
        $menuDir = Join-Path $TestDrive ([guid]::NewGuid().ToString())
        Copy-Item $scripts $menuDir -Recurse
        Set-Content (Join-Path $menuDir 'Test-WindowsUpdateHealth.ps1') @'
param($KB,$TicketId)
$actions.Add("triage $TicketId $KB")
if ($fails) { throw 'Could not save report' }
'@
        Set-Content (Join-Path $menuDir 'Repair-WindowsUpdate.ps1') '$actions.Add("repair")'
        & (Join-Path $menuDir 'Invoke-HelpdeskToolkit.ps1')
        $actions[0] | Should -Be 'triage ticket KB123456'
        $actions.Count | Should -Be (1 + $repairs)
        if ($repairs) { $actions[1] | Should -Be 'repair' }
        $answers.Count | Should -Be 0
    }
}
