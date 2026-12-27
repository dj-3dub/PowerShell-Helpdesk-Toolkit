Describe 'Option 53: Start menu, taskbar and search' {
    BeforeAll {
        $scripts = Join-Path $TestDrive 'kit/scripts'
        $null = New-Item $scripts -ItemType Directory -Force
        foreach ($file in 'Common', 'Repair-StartAndSearch', 'Invoke-HelpdeskToolkit') { Copy-Item (Join-Path $PSScriptRoot "../scripts/$file.ps1") $scripts }
        # Never look at, stop or start real processes and services.
        Add-Content (Join-Path $scripts 'Common.ps1') @'

function Test-HelpdeskElevated { $fake.Elevated }
function Get-CurrentAccountName { $fake.Account }
function Get-SessionDesktopUser { 'PC\user' }
function Get-CurrentSessionId { 1 }
function Get-HelpdeskRegistryValue([string]$Path, [string]$Name) { $fake.Registry["$Path|$Name"] }
function Get-HelpdeskRegistrySubkey([string]$Path) { if ($fake.Subkeys[$Path]) { $fake.Subkeys[$Path] } }
function Stop-SessionProcess([string[]]$Name) {
    $fake.Calls += "stop $($Name -join '+')"
    if ($Name -contains 'explorer') { $fake.Processes = @($fake.Processes | Where-Object { $_.ProcessName -ne 'explorer' }) }
}
'@
        $hadRoot = Test-Path Variable:global:RepoRoot
        if ($hadRoot) { $oldRoot = $global:RepoRoot; $oldAudit = $global:AuditLogPath }
        $oldOS = $env:OS; $env:OS = $null

        function New-Proc($Name, $Id, $Session = 1) { [pscustomobject]@{ ProcessName = $Name; Id = $Id; SessionId = $Session } }
        function Get-Process($Name) { $fake.Processes | Where-Object { $_.ProcessName -in $Name } }
        function Start-Sleep { $fake.Slept++; if ($fake.Slept -eq $fake.RestartsAfter) { $fake.Processes += New-Proc 'explorer' 200 } }
        function Start-Process($FilePath, $ArgumentList) {
            $fake.Calls += "start $FilePath $ArgumentList".Trim()
            if ($FilePath -eq 'explorer.exe' -and $fake.StartWorks) { $fake.Processes += New-Proc 'explorer' 201 }
        }
        function Restart-Service { [CmdletBinding()]param($Name, [switch]$Force) $fake.Calls += "restart $Name" }
        function Get-CimInstance($ClassName, $Filter) {
            if ($ClassName -eq 'Win32_OperatingSystem') { return $fake.System }
            if ($fake.Broken -contains 'Services') { throw 'services are broken' }
            $fake.Services[($Filter -replace "^Name='|'$")]
        }
        function Get-AppxPackage { [CmdletBinding()]param($Name) if ($fake.Broken -contains 'Packages') { throw 'packages are broken' }; $fake.Packages[$Name] }
        function Get-WinEvent([hashtable]$FilterHashtable, $MaxEvents) {
            if ($fake.Events.Count) { $fake.Events } else { Write-Error 'No events were found.' -ErrorId 'NoMatchingEventsFound' -ErrorAction Stop }
        }
        function Test-Path {
            [CmdletBinding()]
            param([Parameter(Position = 0)][string]$Path, [string]$LiteralPath)
            if ("$Path$LiteralPath" -like 'HKLM:*') { return $fake.Pending }
            Microsoft.PowerShell.Management\Test-Path "$Path$LiteralPath"
        }
        function New-Crash($App, $Module) { [pscustomobject]@{ TimeCreated = (Get-Date).AddHours(-1); Properties = @($App, 'x', 'x', $Module | ForEach-Object { [pscustomobject]@{ Value = $_ } }) } }
        function Get-Report { Get-Content (Get-ChildItem (Join-Path $TestDrive 'kit') -Recurse -Filter 'StartSearch_*_T1.txt').FullName -Raw }
        function Invoke-Tool($Parameters = @{}) {
            $null = & (Join-Path $scripts 'Repair-StartAndSearch.ps1') -TicketId T1 @Parameters 6>&1 3>$null 2>$null
            Get-Report
        }
    }
    BeforeEach {
        Get-ChildItem (Join-Path $TestDrive 'kit') -Recurse -File | Where-Object { $_.Name -like '*_T1.txt' -or $_.Name -eq 'audit.log' } | Remove-Item
        $ok = { param($Version) [pscustomobject]@{ Status = 'Ok'; Version = $Version } }
        $fake = @{
            Elevated = $true; Account = 'PC\user'; Registry = @{}; Subkeys = @{}; Broken = @(); Calls = @(); Slept = 0; RestartsAfter = 2; StartWorks = $true; Pending = $false; Events = @()
            System = [pscustomobject]@{ Caption = 'Windows 11 Pro'; BuildNumber = '26100'; ProductType = 1 }
            Services = @{ WSearch = [pscustomobject]@{ State = 'Running'; StartMode = 'Auto' }; BrokerInfrastructure = [pscustomobject]@{ State = 'Running'; StartMode = 'Auto' } }
            Processes = @((New-Proc 'explorer' 100), (New-Proc 'StartMenuExperienceHost' 101), (New-Proc 'SearchHost' 102), (New-Proc 'explorer' 900 2))
            Packages = @{
                'Microsoft.Windows.StartMenuExperienceHost' = & $ok '10.0'; 'Microsoft.Windows.ShellExperienceHost' = & $ok '10.0'; 'MicrosoftWindows.Client.CBS' = & $ok '1000.1'
            }
        }
    }
    AfterAll {
        $env:OS = $oldOS
        if ($hadRoot) { $global:RepoRoot = $oldRoot; $global:AuditLogPath = $oldAudit }
        else { Remove-Variable RepoRoot, AuditLogPath -Scope Global -ErrorAction SilentlyContinue }
        Remove-Variable StartCalls -Scope Global -ErrorAction SilentlyContinue
    }

    Context 'Check only' {
        It 'finds nothing wrong on a healthy PC, and changes nothing' {
            $report = Invoke-Tool
            $report | Should -Match '- No problems found\.'
            $report | Should -Match 'Windows Search: Running, start type Auto'
            $report | Should -Match 'Start menu: Ok, version 10\.0'
            $report | Should -Not -Match 'Could not check'
            $fake.Calls | Should -HaveCount 0
        }
        It 'flags missing and damaged packages, and a stopped or disabled search service' {
            $fake.Packages.Remove('Microsoft.Windows.StartMenuExperienceHost')
            $fake.Packages['MicrosoftWindows.Client.CBS'].Status = 'Modified'
            $fake.Services.WSearch.State = 'Stopped'
            $report = Invoke-Tool
            $report | Should -Match 'package for Start menu is not registered'
            $report | Should -Match 'taskbar features is damaged \(Modified\)'
            $report | Should -Match 'Search service is not running'
            Get-ChildItem (Join-Path $TestDrive 'kit') -Recurse -Filter '*_T1.txt' | Remove-Item
            $fake.Services.WSearch.StartMode = 'Disabled'
            Invoke-Tool | Should -Match 'Search service is disabled'
        }
        It 'accepts Windows Server without search indexing' {
            $fake.System.ProductType = 3; $fake.Services.WSearch = [pscustomobject]@{ State = 'Stopped'; StartMode = 'Disabled' }
            $fake.Packages.Remove('MicrosoftWindows.Client.CBS')
            Invoke-Tool | Should -Match '(?s)- No problems found\..+leaves search indexing off by default'
        }
        It 'ignores Explorer in another session' {
            $fake.Processes = @(New-Proc 'explorer' 900 2)
            Invoke-Tool | Should -Match 'Explorer is not running in this session'
        }
        It 'flags taskbar apps, a needed restart and repeated crashes' {
            $root = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall'
            $fake.Subkeys[$root] = @('{1}', '{2}'); $fake.Registry = @{ "$root\{1}|DisplayName" = 'ExplorerPatcher'; "$root\{2}|DisplayName" = 'Office' }
            $fake.Pending = $true
            $fake.Events = @(1..3 | ForEach-Object { New-Crash 'explorer.exe' 'bad.dll' }) + @(1..4 | ForEach-Object { New-Crash 'excel.exe' 'x.dll' })
            $report = Invoke-Tool
            $report | Should -Match 'taskbar are installed: ExplorerPatcher\.'
            ([regex]::Matches($report, 'waiting for a restart')).Count | Should -Be 1
            $report | Should -Match 'explorer\.exe crashed 3 times in bad\.dll'
            $report | Should -Not -Match 'excel'
        }
        It 'does not report another account''s packages, and lists failed checks' {
            $fake.Account = 'PC\admin'; $fake.Broken = @('Services')
            $report = Invoke-Tool
            $report | Should -Match 'Start menu packages: they belong to the signed-in user \(PC\\user\)'
            $report | Should -Match 'Windows Search service: services are broken'
            $report | Should -Match 'No problems found in the checks that finished'
        }
    }

    Context 'Repair' {
        It 'restarts Explorer and lets Windows bring it back' {
            Invoke-Tool @{ Repair = 'Explorer' } | Should -Match 'Start menu were restarted'
            $fake.Calls | Should -Be @('stop StartMenuExperienceHost+ShellExperienceHost+SearchHost+SearchApp', 'stop explorer')
            Get-Content $global:AuditLogPath -Raw | Should -Match '\[INFO\].*Restarted Explorer'
        }
        It 'starts Explorer itself when Windows does not, and reports a failure honestly' {
            $fake.RestartsAfter = -1
            Invoke-Tool @{ Repair = 'Explorer' } | Should -Match 'were restarted'
            $fake.Calls[-1] | Should -Be 'start explorer.exe'
            Get-ChildItem (Join-Path $TestDrive 'kit') -Recurse -Filter '*_T1.txt' | Remove-Item
            $fake.StartWorks = $false; $fake.Slept = 0
            { & (Join-Path $scripts 'Repair-StartAndSearch.ps1') -TicketId T1 -Repair Explorer 6>$null 2>$null } | Should -Throw '*did not start again*'
            Get-Report | Should -Not -Match 'were restarted'
        }
        It 'does not restart Explorer from another account' {
            $fake.Account = 'PC\admin'
            { & (Join-Path $scripts 'Repair-StartAndSearch.ps1') -TicketId T1 -Repair Explorer 6>$null 2>$null } | Should -Throw '*PC\user is signed in*'
            $fake.Calls | Should -HaveCount 0
        }
        It 'restarts the search service' {
            Invoke-Tool @{ Repair = 'Search' } | Should -Match 'Search service was restarted'
            $fake.Calls | Should -Be @('restart WSearch')
        }
        It 'leaves the search service alone when <case>' -ForEach @(
            @{ case = 'not elevated'; change = { $fake.Elevated = $false }; message = '*elevated*' }
            @{ case = 'it is disabled'; change = { $fake.Services.WSearch.StartMode = 'Disabled' }; message = '*disabled*' }
            @{ case = 'it is missing'; change = { $fake.Services.Remove('WSearch') }; message = '*not installed*' }
        ) {
            . $change
            { & (Join-Path $scripts 'Repair-StartAndSearch.ps1') -TicketId T1 -Repair Search 6>$null 2>$null } | Should -Throw $message
            $fake.Calls | Should -HaveCount 0
            Get-Content $global:AuditLogPath -Raw | Should -Match '\[ERROR\].*\(Search\) stopped'
        }
        It 'opens Indexing Options for a rebuild without claiming it ran' {
            Invoke-Tool @{ Repair = 'Rebuild' } | Should -Match 'Nothing changes until you do'
            $fake.Calls | Should -Be @('start control.exe srchadmin.dll')
        }
        It 'changes nothing with -WhatIf (<_>)' -ForEach 'Explorer', 'Search', 'Rebuild' {
            Invoke-Tool @{ Repair = $_; WhatIf = $true } | Should -Match 'Nothing was changed'
            $fake.Calls | Should -HaveCount 0
        }
    }

    It 'checks first, then runs only the repair chosen in the menu (<answer>, <confirm>)' -ForEach @(
        @{ answer = ''; confirm = 'Y'; calls = 'INC9/168/' }, @{ answer = 'E'; confirm = ''; calls = 'INC9/168/' }, @{ answer = 'e'; confirm = 'y'; calls = 'INC9/168/ INC9//Explorer' }
        @{ answer = 'S'; confirm = 'x'; calls = 'INC9/168/ INC9//Search' }, @{ answer = 'R'; confirm = 'x'; calls = 'INC9/168/ INC9//Rebuild' }
    ) {
        $menuKit = Join-Path $TestDrive 'menu/scripts'
        $null = New-Item $menuKit -ItemType Directory -Force
        Copy-Item (Join-Path $scripts 'Invoke-HelpdeskToolkit.ps1'), (Join-Path $scripts 'Common.ps1') $menuKit
        'param($TicketId, $Hours, $Repair) $global:StartCalls += "$TicketId/$Hours/$Repair"' | Set-Content (Join-Path $menuKit 'Repair-StartAndSearch.ps1')
        $global:StartCalls = @()
        function Read-Host($Prompt) { if ($Prompt -match '^Repair') { $answer } elseif ($Prompt -match 'Continue') { $confirm } else { '' } }
        function Pause {}
        & (Join-Path $menuKit 'Invoke-HelpdeskToolkit.ps1') -Option '53' -TicketId INC9 6>$null 3>$null
        $global:StartCalls -join ' ' | Should -Be $calls
    }
}
