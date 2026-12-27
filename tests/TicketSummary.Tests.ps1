Describe 'Option 50: ticket summary' {
    BeforeAll {
        $kit = Join-Path $TestDrive 'kit'
        $scripts = Join-Path $kit 'scripts'
        $null = New-Item $scripts, (Join-Path $kit 'gui') -ItemType Directory -Force
        foreach ($file in 'Common', 'Get-TicketSummary', 'Invoke-HelpdeskToolkit') { Copy-Item (Join-Path $PSScriptRoot "../scripts/$file.ps1") $scripts }
        Copy-Item (Join-Path $PSScriptRoot '../gui/tools.json') (Join-Path $kit 'gui')
        Add-Content (Join-Path $scripts 'Common.ps1') @'

function Get-CurrentAccountName { $fake.Account }
function Get-SessionDesktopUser { 'PC\user' }
function Get-HelpdeskRegistryValue([string]$Path, [string]$Name) { @{ DisplayVersion = '24H2'; UBR = 4061 }[$Name] }
'@
        $hadRoot = Test-Path Variable:global:RepoRoot
        if ($hadRoot) { $oldRoot = $global:RepoRoot; $oldAudit = $global:AuditLogPath }
        $oldOS = $env:OS; $oldPc = $env:COMPUTERNAME; $oldDrive = $env:SystemDrive
        $env:OS = $null; $env:COMPUTERNAME = 'PC1'; $env:SystemDrive = 'C:'

        function Get-CimInstance($ClassName, $Filter) {
            if ($fake.Broken -contains $ClassName) { throw "$ClassName is broken" }
            $fake.Cim[$ClassName]
        }
        function Get-WinEvent([hashtable]$FilterHashtable, $MaxEvents) {
            if ($fake.LogError) { throw $fake.LogError }
            $found = @($fake.Events[$FilterHashtable.ProviderName] | Where-Object { $_ })
            if ($found.Count) { $found } else { Write-Error 'No events were found.' -ErrorId 'NoMatchingEventsFound' -ErrorAction Stop }
        }
        function Test-Path {
            [CmdletBinding()]
            param([Parameter(Position = 0)][string]$Path, [string]$LiteralPath)
            $target = "$Path$LiteralPath"
            if ($target -like 'HKLM:*') { return [bool]($fake.Pending | Where-Object { $target -like "*$_" }) }
            Microsoft.PowerShell.Management\Test-Path $target
        }
        function Set-Clipboard {
            [CmdletBinding()]
            param($Value)
            if ($fake.ClipboardError) { throw 'clipboard is busy' }
            $fake.Copied = $Value
        }
        function New-Record([object[]]$Values) {
            [pscustomobject]@{ TimeCreated = (Get-Date).AddHours(-1); Properties = @($Values | ForEach-Object { [pscustomobject]@{ Value = $_ } }) }
        }
        function Add-Audit([string]$Text, [string]$Pc = 'PC1', $Time = (Get-Date).AddHours(-1)) {
            '[{0:yyyy-MM-dd HH:mm:ss}] [INFO] [{1}\user] [Invoke-HelpdeskToolkit.ps1 / {2}' -f $Time, $Pc, $Text | Add-Content (Join-Path $logs 'audit.log') -Encoding UTF8
        }
        function Invoke-Summary($Parameters = @{ TicketId = 'T1' }) {
            $fake.Screen = & (Join-Path $scripts 'Get-TicketSummary.ps1') @Parameters 6>&1 3>&1 | Out-String
            Get-Content (Get-ChildItem $logs -Filter 'TicketSummary_*.txt').FullName -Raw
        }
    }
    BeforeEach {
        # Resolve the folder the way the toolkit does, so this also works where '\' is not a separator.
        $global:RepoRoot = $kit
        $logs = Join-Path $kit 'out\HelpdeskLogs'
        if (Microsoft.PowerShell.Management\Test-Path $logs) { Remove-Item $logs -Recurse }
        $null = New-Item $logs -ItemType Directory -Force
        $fake = @{
            Account = 'PC\user'; Broken = @(); Events = @{}; LogError = $null; Pending = @(); Copied = $null; ClipboardError = $false; Screen = ''
            Cim = @{
                Win32_ComputerSystem = [pscustomobject]@{ Manufacturer = 'Dell Inc.'; Model = 'Latitude 7440'; PartOfDomain = $true; Domain = 'contoso.com' }
                Win32_BIOS = [pscustomobject]@{ SerialNumber = 'ABC1234 ' }
                Win32_OperatingSystem = [pscustomobject]@{ Caption = 'Windows 11 Pro'; BuildNumber = '26100'; LastBootUpTime = (Get-Date).AddDays(-2.5); FreePhysicalMemory = 4MB; TotalVisibleMemorySize = 16MB }
                Win32_LogicalDisk = [pscustomobject]@{ Size = 200GB; FreeSpace = 100GB }
                Win32_NetworkAdapterConfiguration = @(
                    [pscustomobject]@{ Description = 'Intel Wi-Fi'; IPAddress = @('10.0.0.5', 'fe80::1'); DefaultIPGateway = @('10.0.0.1') }
                    [pscustomobject]@{ Description = 'Unused adapter'; IPAddress = @('169.254.3.4'); DefaultIPGateway = $null }
                )
            }
        }
    }
    AfterAll {
        $env:OS = $oldOS; $env:COMPUTERNAME = $oldPc; $env:SystemDrive = $oldDrive
        if ($hadRoot) { $global:RepoRoot = $oldRoot; $global:AuditLogPath = $oldAudit }
        else { Remove-Variable RepoRoot, AuditLogPath -Scope Global -ErrorAction SilentlyContinue }
        Remove-Variable SummaryCall -Scope Global -ErrorAction SilentlyContinue
    }

    It 'lists the key facts and finds nothing wrong on a healthy PC' {
        $report = Invoke-Summary @{ TicketId = 'T1'; Problem = 'Outlook freezes' }
        $report | Should -Match '(?s)Ticket: T1\s+Problem: Outlook freezes\s+Findings\s+- No problems found\.'
        $report | Should -Match 'Model: Dell Inc\. Latitude 7440'
        $report | Should -Match 'Domain: contoso\.com'
        $report | Should -Match 'Serial number: ABC1234\s'
        $report | Should -Match 'Signed-in user: PC\\user'
        $report | Should -Match 'Windows 11 Pro 24H2, build 26100\.4061'
        $report | Should -Match '\(2 day\(s\) ago\)'
        $report | Should -Match 'Memory: 4\.0 GB free of 16\.0 GB'
        $report | Should -Match 'Restart needed: no'
        $report | Should -Match 'Drive C: 100\.0 GB free of 200\.0 GB \(50%\)'
        $report | Should -Match 'Intel Wi-Fi: 10\.0\.0\.5, gateway 10\.0\.0\.1'
        $report | Should -Not -Match 'fe80|Toolkit run by|Could not check'
    }
    It 'puts problems first' {
        $fake.Account = 'PC\admin'
        $fake.Pending = @('RebootRequired')
        $fake.Cim.Win32_OperatingSystem.LastBootUpTime = (Get-Date).AddDays(-20.5)
        $fake.Cim.Win32_LogicalDisk.FreeSpace = 5GB
        $fake.Cim.Win32_NetworkAdapterConfiguration = $fake.Cim.Win32_NetworkAdapterConfiguration[1]
        $fake.Events = @{
            'Microsoft-Windows-WER-SystemErrorReporting' = @(New-Record '0x9f')
            'Microsoft-Windows-Kernel-Power' = @((New-Record 159), (New-Record 0))
            'Microsoft-Windows-WindowsUpdateClient' = @(New-Record '0x80070002')
            'Application Error' = @((1..3 | ForEach-Object { New-Record 'EXCEL.EXE' }), (New-Record 'once.exe') | ForEach-Object { $_ })
        }
        $found = ((Invoke-Summary) -replace "`r" -split 'Findings\n' )[1] -split "\n\n" | Select-Object -First 1
        $found | Should -Match 'not restarted for 20 days'
        $found | Should -Match 'waiting for a restart \(Windows Update\)'
        $found | Should -Match 'Drive C: is low on space: 5\.0 GB'
        $found | Should -Match 'No network adapter has a usable IPv4 address'
        $found | Should -Match '1 blue screen'
        $found | Should -Match '1 shutdown\(s\) without a stop code'
        $found | Should -Match '1 failed Windows update'
        $found | Should -Match 'EXCEL\.EXE crashed 3 times'
        $found | Should -Not -Match 'once\.exe'
        Get-Content (Get-ChildItem $logs -Filter 'TicketSummary_*.txt').FullName -Raw | Should -Match 'Toolkit run by: PC\\admin'
    }
    It 'says what it could not check instead of calling the PC clean' {
        $fake.Broken = @($fake.Cim.Keys)
        $fake.LogError = 'Access is denied'
        $report = Invoke-Summary
        $report | Should -Match 'No problems found in the checks that finished'
        foreach ($item in 'Model and domain', 'Serial number', 'Windows version', 'Disk space', 'Network', 'Blue screens', 'App hangs') { $report | Should -Match "- ${item}[^:]*:.+(broken|denied)" }
    }
    It 'lists recent toolkit options from this PC only' {
        Add-Audit 'Invoke-RepairNetwork] Started menu option 4.'
        Add-Audit 'Invoke-RepairNetwork] Menu option 4 returned normally.'
        Add-Audit 'Invoke-CDriveSpace] Menu option 39 failed. | Details: x'
        Add-Audit 'Invoke-ViewProxyLogs] Menu option 17 returned normally.'
        Add-Audit 'Invoke-TicketSummary] Menu option 50 returned normally.'
        Add-Audit 'Invoke-ResetTeams] Menu option 2 returned normally.' 'PC2'
        Add-Audit 'Invoke-CrashHistory] Menu option 40 returned normally.' 'PC1' (Get-Date).AddDays(-3)
        $report = Invoke-Summary
        ([regex]::Matches($report, '\(option \d+\)').Value -join ' ') | Should -Be '(option 4) (option 39)'
        $report | Should -Match 'Reset network stack \(option 4\): finished'
        $report | Should -Match '\(option 39\): failed'
    }
    It 'adds the findings from reports for this ticket, and no other ticket' {
        "Title`n`nFindings`n- The disk is busy.`n`nCPU: 5%" | Set-Content (Join-Path $logs 'PerformanceNow_PC1_20260101-100000_aaaaaaaa_T1.txt')
        "Title`n`nFindings`n$((1..7 | ForEach-Object { "- item $_" }) -join "`n")`n" | Set-Content (Join-Path $logs 'CrashHistory_PC1_20260101-100000_aaaaaaaa_T1.txt')
        "Title`n`nFindings`n- Wrong ticket." | Set-Content (Join-Path $logs 'PerformanceNow_PC1_20260101-100000_aaaaaaaa_T12.txt')
        'x' | Set-Content (Join-Path $logs 'HelpdeskLogs_T1_PC1_20260101.zip')
        $report = Invoke-Summary
        $report | Should -Match '_T1\.txt\s+- The disk is busy\.'
        $report | Should -Match 'HelpdeskLogs_T1_PC1'
        $report | Should -Match 'item 5\s+- More in the report'
        $report | Should -Not -Match 'Wrong ticket|T12|CPU: 5%|item 6'
    }
    It 'works without a ticket ID, and leaves the clipboard alone unless asked' {
        $report = Invoke-Summary @{}
        $report | Should -Not -Match 'Ticket:|Problem:|Reports saved'
        $fake.Copied | Should -BeNullOrEmpty
    }
    It 'copies the same text it saves, and only warns when the clipboard fails' {
        $report = Invoke-Summary @{ TicketId = 'T1'; Copy = $true }
        ($fake.Copied -replace "`r").Trim() | Should -Be ($report -replace "`r").Trim()
        Remove-Item (Join-Path $logs 'TicketSummary_*')
        $fake.ClipboardError = $true
        $null = Invoke-Summary @{ TicketId = 'T1'; Copy = $true }
        $fake.Screen | Should -Match 'Could not copy the summary'
        $fake.Screen | Should -Not -Match 'Copied\.'
    }
    It 'passes menu answers through (copy answer "<answer>")' -ForEach @(@{ answer = ''; copy = $true }, @{ answer = 'n'; copy = $false }) {
        $menuKit = Join-Path $TestDrive "menu$copy/scripts"
        $null = New-Item $menuKit -ItemType Directory -Force
        Copy-Item (Join-Path $scripts 'Invoke-HelpdeskToolkit.ps1'), (Join-Path $scripts 'Common.ps1') $menuKit
        'param($TicketId, $Problem, $Hours, [switch]$Copy) $global:SummaryCall = "$TicketId|$Problem|$Hours|$Copy"' | Set-Content (Join-Path $menuKit 'Get-TicketSummary.ps1')
        function Read-Host($Prompt) { if ($Prompt -match 'problem') { ' No sound ' } elseif ($Prompt -match 'Copy') { $answer } else { '' } }
        function Pause {}
        & (Join-Path $menuKit 'Invoke-HelpdeskToolkit.ps1') -Option '50' -TicketId INC9 6>$null
        $global:SummaryCall | Should -Be "INC9|No sound|24|$copy"
    }
}
