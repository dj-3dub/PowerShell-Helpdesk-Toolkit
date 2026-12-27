Describe 'Option 51: Office check and repair' {
    BeforeAll {
        $scripts = Join-Path $TestDrive 'kit/scripts'
        $null = New-Item $scripts -ItemType Directory -Force
        foreach ($file in 'Common', 'Repair-Office', 'Invoke-HelpdeskToolkit') { Copy-Item (Join-Path $PSScriptRoot "../scripts/$file.ps1") $scripts }
        Add-Content (Join-Path $scripts 'Common.ps1') @'

function Test-HelpdeskElevated { $fake.Elevated }
function Get-CurrentAccountName { $fake.Account }
function Get-SessionDesktopUser { 'PC\user' }
function Get-HelpdeskRegistryValue([string]$Path, [string]$Name) { if ($Path -like '*\ClickToRun\Configuration') { $fake.Office[$Name] } else { $fake.Registry["$Path|$Name"] } }
function Get-HelpdeskRegistrySubkey([string]$Path) { if ($fake.Subkeys[$Path]) { $fake.Subkeys[$Path] } }
function Invoke-HelpdeskCommand([string]$Name, [string[]]$Arguments) { $fake.Commands += "$Name $Arguments"; $fake.Output[$Name] }
'@
        $hadRoot = Test-Path Variable:global:RepoRoot
        if ($hadRoot) { $oldRoot = $global:RepoRoot; $oldAudit = $global:AuditLogPath }
        $oldOS = $env:OS; $env:OS = $null

        function Get-CimInstance($ClassName, $Filter) { if ($ClassName -eq 'Win32_Service') { $fake.Service } else { [pscustomobject]@{ FreeSpace = $fake.Free } } }
        # Never look at, start or wait for real processes.
        function Get-Process($Name) {
            foreach ($open in $fake.Open) { if ($open -in $Name) { [pscustomobject]@{ ProcessName = $open; Id = 50 } } }
            if ('OfficeClickToRun' -in $Name) {
                [pscustomobject]@{ ProcessName = 'OfficeClickToRun'; Id = 7 }
                if ($fake.Busy -or ($fake.Started -and $fake.Slept -le $fake.RunsFor)) { [pscustomobject]@{ ProcessName = 'OfficeClickToRun'; Id = 99 } }
            }
        }
        function Start-Process($FilePath, $ArgumentList) { $fake.Started += "$FilePath $ArgumentList"; if ($fake.LosesOffice) { $fake.Office = @{} } }
        function Start-Sleep($Seconds) { $fake.Slept += $Seconds }
        function Test-Path {
            [CmdletBinding()]
            param([Parameter(Position = 0)][string]$Path, [string]$LiteralPath)
            $target = "$Path$LiteralPath"
            if ($target -match 'OfficeClickToRun\.exe$|vnextdiag|ospp') { return $target -notin $fake.Missing }
            Microsoft.PowerShell.Management\Test-Path $target
        }
        function Get-Report { Get-Content (Get-ChildItem (Join-Path $TestDrive 'kit') -Recurse -Filter 'Office_*_T1.txt').FullName -Raw }
        function Invoke-Office($Parameters = @{}) {
            $null = & (Join-Path $scripts 'Repair-Office.ps1') -TicketId T1 @Parameters 6>&1 3>$null 2>$null
            Get-Report
        }
    }
    BeforeEach {
        Get-ChildItem (Join-Path $TestDrive 'kit') -Recurse -File | Where-Object { $_.Name -like '*_T1.txt' -or $_.Name -eq 'audit.log' } | Remove-Item
        $fake = @{
            Elevated = $true; Account = 'PC\user'; Registry = @{}; Subkeys = @{}; Commands = @(); Open = @(); Busy = $false; Free = 50GB
            Started = @(); Slept = 0; RunsFor = 300; LosesOffice = $false; Missing = @()
            Service = [pscustomobject]@{ ProcessId = 7; State = 'Running'; StartMode = 'Auto' }
            Output = @{ 'powershell.exe' = @('Type: User|Subscription', 'State: Licensed') }
            Office = @{
                VersionToReport = '16.0.19000.20000'; ProductReleaseIds = 'O365ProPlusRetail'; Platform = 'x86'; ClientCulture = 'de-de'; UpdatesEnabled = 'True'
                UpdateChannel = 'http://officecdn.microsoft.com/pr/55336b82-a18d-4dd6-b5f6-9e5095c314a6'; InstallationPath = 'C:\Program Files (x86)\Microsoft Office'
                ClientFolder = 'C:\C2R'
            }
        }
    }
    AfterAll {
        $env:OS = $oldOS
        if ($hadRoot) { $global:RepoRoot = $oldRoot; $global:AuditLogPath = $oldAudit }
        else { Remove-Variable RepoRoot, AuditLogPath -Scope Global -ErrorAction SilentlyContinue }
        Remove-Variable OfficeCalls -Scope Global -ErrorAction SilentlyContinue
    }

    Context 'Check only' {
        It 'reports the version, channel and activation, and changes nothing' {
            $report = Invoke-Office
            $report | Should -Match '- No problems found\.'
            $report | Should -Match 'Version: 16\.0\.19000\.20000, x86, de-de'
            $report | Should -Match 'Monthly Enterprise Channel'
            $report | Should -Match 'State: Licensed'
            $fake.Commands | Should -HaveCount 1
            $fake.Commands[0] | Should -BeLike '*(x86)\Microsoft Office\Office16*vnextdiag.ps1 -action list'
            $fake.Started | Should -HaveCount 0
        }
        It 'does not mistake Unlicensed for Licensed' {
            $fake.Output['powershell.exe'] = @('State: Unlicensed')
            Invoke-Office | Should -Match 'No active Office license was reported'
        }
        It 'checks a volume license with ospp.vbs only' {
            $fake.Office.ProductReleaseIds = 'ProPlus2021Volume'
            $fake.Output['cscript.exe'] = @('LICENSE STATUS:  ---NOTIFICATIONS--- ')
            Invoke-Office | Should -Match 'No activated volume license'
            $fake.Commands -join ';' | Should -Match '^cscript\.exe .*ospp\.vbs /dstatus$'
        }
        It 'does not report the admin account''s activation as the user''s' {
            $fake.Account = 'PC\admin'
            $report = Invoke-Office
            $report | Should -Match 'Could not check\s+- Activation: it belongs to the signed-in user'
            $fake.Commands | Should -HaveCount 0
        }
        It 'lists add-ins and whether they load' {
            $path = 'HKLM:\SOFTWARE\Microsoft\Office\Outlook\Addins'
            $fake.Subkeys[$path] = @('Zoom.Addin', 'Old.Addin')
            $fake.Registry = @{ "$path\Zoom.Addin|FriendlyName" = 'Zoom'; "$path\Zoom.Addin|LoadBehavior" = 3; "$path\Old.Addin|LoadBehavior" = 2 }
            $report = Invoke-Office
            $report | Should -Match 'Outlook: Zoom - loads at startup \(all users\)'
            $report | Should -Match 'Outlook: Old\.Addin - off, or turned off after a problem'
        }
        It 'flags a disabled service and turned-off updates' {
            $fake.Service.StartMode = 'Disabled'; $fake.Office.UpdatesEnabled = 'False'
            $report = Invoke-Office
            $report | Should -Match 'service is disabled'
            $report | Should -Match 'updates are turned off'
        }
        It 'explains when there is no Click-to-Run Office' {
            $fake.Office = @{}
            Invoke-Office @{ RepairType = 'Quick' } | Should -Match 'No Click-to-Run Office was found'
            $fake.Started | Should -HaveCount 0
        }
    }

    Context 'Repair' {
        It 'runs a <type> Repair for the installed platform and language, and waits for it' -ForEach @(@{ type = 'Quick'; value = 'QuickRepair' }, @{ type = 'Online'; value = 'FullRepair' }) {
            $report = Invoke-Office @{ RepairType = $type }
            $fake.Started | Should -Be @("C:\C2R\OfficeClickToRun.exe scenario=Repair platform=x86 culture=de-de forceappshutdown=False RepairType=$value DisplayLevel=True")
            $fake.Slept | Should -Be 360
            $report | Should -Match "$type Repair ended after about 5 minute"
            $report | Should -Match "can't confirm"
            $audit = Get-Content $global:AuditLogPath -Raw
            $audit | Should -Match "Started Office $type Repair"
            $audit | Should -Match '\[INFO\].*ended after about 5'
        }
        It 'does not call a repair that ended at once, never ended, or lost Office a success' {
            $fake.RunsFor = 5
            Invoke-Office @{ RepairType = 'Quick' } | Should -Match "probably cancelled or didn't run"
            Get-ChildItem (Join-Path $TestDrive 'kit') -Recurse -Filter '*_T1.txt' | Remove-Item
            $fake.Started = @(); $fake.Slept = 0; $fake.RunsFor = 1e6
            Invoke-Office @{ RepairType = 'Quick' } | Should -Match 'still running after 45 minutes'
            Get-ChildItem (Join-Path $TestDrive 'kit') -Recurse -Filter '*_T1.txt' | Remove-Item
            $fake.Started = @(); $fake.Slept = 0; $fake.RunsFor = 300; $fake.LosesOffice = $true
            Invoke-Office @{ RepairType = 'Online' } | Should -Match 'no longer registered'
            Get-Content $global:AuditLogPath -Raw | Should -Not -Match 'ended after about'
        }
        It 'refuses to start when <case>' -ForEach @(
            @{ case = 'not elevated'; change = { $fake.Elevated = $false }; message = '*elevated*' }
            @{ case = 'an Office app is open'; change = { $fake.Open = @('EXCEL') }; message = '*EXCEL*Save the work*' }
            @{ case = 'another repair is running'; change = { $fake.Busy = $true }; message = '*already being updated*' }
            @{ case = 'the platform is unknown'; change = { $fake.Office.Platform = '' }; message = '*platform is not known*' }
            @{ case = 'the language is unsafe'; change = { $fake.Office.ClientCulture = 'en-us x=1' }; message = '*language is not known*' }
            @{ case = 'the service is disabled'; change = { $fake.Service.StartMode = 'Disabled' }; message = '*service is disabled*' }
            @{ case = 'the service is missing'; change = { $fake.Service = $null }; message = '*service is missing*' }
            @{ case = 'the program is missing'; change = { $fake.Missing = @('C:\C2R\OfficeClickToRun.exe') }; message = '*not found*' }
            @{ case = 'the disk is nearly full'; change = { $fake.Free = 4GB }; message = '*4.0 GB*' }
        ) {
            . $change
            { & (Join-Path $scripts 'Repair-Office.ps1') -TicketId T1 -RepairType Online 6>$null 2>$null } | Should -Throw $message
            $fake.Started | Should -HaveCount 0
            Get-Report | Should -Match 'Stopped before finishing'
            Get-Content $global:AuditLogPath -Raw | Should -Match '\[ERROR\].*Online Repair stopped'
        }
        It 'changes nothing with -WhatIf' {
            Invoke-Office @{ RepairType = 'Quick'; WhatIf = $true } | Should -Match 'Nothing was changed'
            $fake.Started | Should -HaveCount 0
        }
    }

    Context 'Menu' {
        BeforeAll {
            $menuKit = Join-Path $TestDrive 'menu/scripts'
            $null = New-Item $menuKit -ItemType Directory -Force
            Copy-Item (Join-Path $scripts 'Invoke-HelpdeskToolkit.ps1'), (Join-Path $scripts 'Common.ps1') $menuKit
            'param($TicketId, $RepairType) $global:OfficeCalls += "$TicketId/$RepairType"' | Set-Content (Join-Path $menuKit 'Repair-Office.ps1')
            function Pause {}
            function Invoke-Menu($Repair, $Confirm) {
                $global:OfficeCalls = @()
                function Read-Host($Prompt) { if ($Prompt -match '^Repair') { $Repair } elseif ($Prompt -match 'Continue') { $Confirm } else { throw "Unexpected prompt: $Prompt" } }
                & (Join-Path $menuKit 'Invoke-HelpdeskToolkit.ps1') -Option '51' -TicketId INC9 6>$null 3>$null
                $global:OfficeCalls -join ' '
            }
        }
        It 'checks first, then repairs only what is chosen and confirmed (<repair>, <confirm>)' -ForEach @(
            @{ repair = ''; confirm = 'Y'; calls = 'INC9/' }, @{ repair = 'N'; confirm = 'Y'; calls = 'INC9/' }
            @{ repair = 'Q'; confirm = ''; calls = 'INC9/' }, @{ repair = 'q'; confirm = 'y'; calls = 'INC9/ INC9/Quick' }, @{ repair = 'O'; confirm = 'Y'; calls = 'INC9/ INC9/Online' }
        ) {
            Invoke-Menu $repair $confirm | Should -Be $calls
        }
        It 'does not offer a repair it cannot run' {
            $fake.Elevated = $false
            Invoke-Menu 'Q' 'Y' | Should -Be 'INC9/'
            $fake.Elevated = $true; $fake.Office = @{}
            Invoke-Menu 'Q' 'Y' | Should -Be 'INC9/'
        }
    }
}
