Describe 'C drive space triage' {
    BeforeAll {
        $scripts = Join-Path $TestDrive 'scripts'
        $null = New-Item -Path $scripts -ItemType Directory
        foreach ($file in 'Test-CDriveSpace.ps1','Invoke-HelpdeskToolkit.ps1') {
            Copy-Item (Join-Path $PSScriptRoot "../scripts/$file") $scripts
        }
        Set-Content (Join-Path $scripts 'Common.ps1') @'
function Get-HelpdeskLogDirectory { $TestDrive }
function Write-AuditLog($Severity,$Action,$Message,$Details) {}
'@
        $entry = Join-Path $scripts 'Test-CDriveSpace.ps1'
        $oldProfile = $env:USERPROFILE
        function Get-Report($ticket) { Get-Content (Join-Path $TestDrive "CDriveSpace_*_${ticket}.txt") -Raw }
        function Get-CimInstance($ClassName,$Filter) {
            if ($ClassName -ne 'Win32_LogicalDisk' -or $Filter -ne "DeviceID='C:' AND DriveType=3") { throw 'Unexpected disk query' }
            $disk
        }
    }
    BeforeEach {
        $env:USERPROFILE = 'C:\Users\Tester'
        $disk = [pscustomobject]@{ Size=100GB; FreeSpace=10GB }
        $root = New-Item (Join-Path $TestDrive ([guid]::NewGuid().ToString())) -ItemType Directory
        Mock Get-Item { $root } -ParameterFilter { $LiteralPath -eq 'C:\' }
    }
    AfterEach { $env:USERPROFILE = $oldProfile }

    It 'uses both thresholds and treats equality as sufficient (<ticket>)' -ForEach @(
        @{ticket='absolute'; sizeGiB=20; freeGiB=5; expected='LOW'}
        @{ticket='percentage'; sizeGiB=500; freeGiB=20; expected='LOW'}
        @{ticket='boundary'; sizeGiB=100; freeGiB=10; expected='OK'}
        @{ticket='full'; sizeGiB=100; freeGiB=0; expected='LOW'}
    ) {
        $disk.Size = $sizeGiB * 1GB
        $disk.FreeSpace = $freeGiB * 1GB
        & $entry -TicketId $ticket
        Get-Report $ticket | Should -Match "Status: $expected "
    }
    It 'marks unavailable capacity without reporting a healthy drive' {
        $disk.FreeSpace = $null
        & $entry -TicketId unknown
        $report = Get-Report unknown
        $report | Should -Match 'capacity could not be determined'
        $report | Should -Not -Match 'Status: (OK|LOW)'
    }
    It 'ranks logical sizes and distinguishes partial and missing locations' {
        $temp = New-Item (Join-Path $root 'Windows/Temp') -ItemType Directory -Force
        [IO.File]::WriteAllBytes((Join-Path $temp 'sample'), [byte[]]::new(1MB))
        $downloads = New-Item (Join-Path $root 'Users/Tester/Downloads') -ItemType Directory -Force
        Set-Content (Join-Path $downloads 'a') 'a'
        Set-Content (Join-Path $downloads 'b') 'b'
        & $entry -TicketId sizes -MaxEntriesPerLocation 1 -MinimumFreeGiB 11
        $report = Get-Report sizes
        $report | Should -Match 'Status: LOW'
        $report | Should -Match '1[.,]00 MiB  C:\\Windows\\Temp  \[Measured\]'
        $report | Should -Match 'Downloads  \[Partial \(limit of 1 entries\)\]'
        $report | Should -Match 'MEMORY.DMP  \[Absent\]'
        $report.IndexOf('C:\Windows\Temp') | Should -BeLessThan $report.IndexOf('C:\Users\Tester\Downloads')
        (Get-ChildItem $downloads).Count | Should -Be 2
    }
    It 'skips a linked ancestor of a target directory' {
        $outside = New-Item (Join-Path $TestDrive 'outside/Temp') -ItemType Directory -Force
        $type = if ($env:OS -eq 'Windows_NT') { 'Junction' } else { 'SymbolicLink' }
        $null = New-Item (Join-Path $root 'Windows') -ItemType $type -Target $outside.Parent.FullName
        & $entry -TicketId linked
        Get-Report linked | Should -Match 'Windows\\Temp  \[Skipped linked or offline path\]'
    }
    It 'runs option 39 with a ticket' {
        $answers = [Collections.Generic.Queue[string]]::new()
        foreach ($answer in '39','menu','Q') { $answers.Enqueue($answer) }
        function Read-Host { $answers.Dequeue() }
        function Clear-Host {}
        function Pause {}
        & (Join-Path $scripts 'Invoke-HelpdeskToolkit.ps1')
        Get-Report menu | Should -Match 'Ticket: menu'
    }
}
