Describe 'Option 52: security status' {
    BeforeAll {
        $scripts = Join-Path $TestDrive 'kit/scripts'
        $null = New-Item $scripts -ItemType Directory -Force
        foreach ($file in 'Common', 'Test-SecurityStatus', 'Invoke-HelpdeskToolkit') { Copy-Item (Join-Path $PSScriptRoot "../scripts/$file.ps1") $scripts }
        Add-Content (Join-Path $scripts 'Common.ps1') "`nfunction Test-HelpdeskElevated { `$fake.Elevated }"
        $hadRoot = Test-Path Variable:global:RepoRoot
        if ($hadRoot) { $oldRoot = $global:RepoRoot; $oldAudit = $global:AuditLogPath }
        $oldOS = $env:OS; $env:OS = $null

        function Assert-Working($Name) { if ($fake.Broken -contains $Name) { throw "$Name is broken" } }
        function Get-CimInstance($ClassName, $Namespace) {
            Assert-Working $ClassName
            if ($ClassName -eq 'Win32_OperatingSystem') { [pscustomobject]@{ ProductType = $fake.ProductType } } else { $fake[$ClassName] }
        }
        function Get-MpComputerStatus { [CmdletBinding()]param() Assert-Working 'Defender'; $fake.Status }
        function Get-MpThreat { [CmdletBinding()]param() $fake.Threats }
        function Get-MpThreatDetection { [CmdletBinding()]param() Assert-Working 'Detections'; $fake.Detections }
        function Get-MpPreference { [CmdletBinding()]param() [pscustomobject]$fake.Preference }
        function Get-NetConnectionProfile { [CmdletBinding()]param() [pscustomobject]@{ NetworkCategory = 'DomainAuthenticated' } }
        function Get-NetFirewallProfile { [CmdletBinding()]param($PolicyStore) Assert-Working 'Firewall'; if ($PolicyStore -ne 'ActiveStore') { throw 'wrong store' }; $fake.Firewall }
        function New-Product($Name, $State) { [pscustomobject]@{ displayName = $Name; productState = [uint32]$State } }
        function Get-Report($Parameters = @{}) {
            Get-ChildItem (Join-Path $TestDrive 'kit') -Recurse -Filter '*_T1.txt' | Remove-Item
            $null = & (Join-Path $scripts 'Test-SecurityStatus.ps1') -TicketId T1 @Parameters 6>&1
            Get-Content (Get-ChildItem (Join-Path $TestDrive 'kit') -Recurse -Filter 'SecurityStatus_*_T1.txt').FullName -Raw
        }
    }
    BeforeEach {
        # 397568 = 0x61100, on and up to date. 393472 = 0x60100, off.
        $fake = @{
            Elevated = $true; ProductType = 1; Broken = @(); Threats = @(); Detections = @()
            AntiVirusProduct = @(New-Product 'Windows Defender' 397568); FirewallProduct = @()
            Status = [pscustomobject]@{
                AMRunningMode = 'Normal'; AntivirusEnabled = $true; RealTimeProtectionEnabled = $true; IsTamperProtected = $true; AntivirusSignatureVersion = '1.4.1'
                AntivirusSignatureAge = [uint32]0; QuickScanAge = [uint32]1; FullScanAge = [uint32]::MaxValue; RebootRequired = $false
            }
            Preference = @{ ExclusionPath = $null; ExclusionExtension = $null; ExclusionProcess = $null }
            Firewall = @('Domain', 'Private', 'Public' | ForEach-Object { [pscustomobject]@{ Name = $_; Enabled = 'True'; DefaultInboundAction = 'Block' } })
        }
    }
    AfterAll {
        $env:OS = $oldOS
        if ($hadRoot) { $global:RepoRoot = $oldRoot; $global:AuditLogPath = $oldAudit }
        else { Remove-Variable RepoRoot, AuditLogPath -Scope Global -ErrorAction SilentlyContinue }
        Remove-Variable SecurityCall -Scope Global -ErrorAction SilentlyContinue
    }

    It 'finds nothing wrong on a protected PC' {
        $report = Get-Report
        $report | Should -Match '- No problems found\.'
        $report | Should -Match 'Definitions: 1\.4\.1, updated today'
        $report | Should -Match 'Last full scan: never'
        $report | Should -Match 'Domain: on, unmatched incoming connections: Block \(in use now\)'
        $report | Should -Not -Match 'Could not check'
    }
    It 'reports no active antivirus' {
        $fake.Status.RealTimeProtectionEnabled = $false
        $fake.AntiVirusProduct = @(New-Product 'Windows Defender' 393472)
        Get-Report | Should -Match 'No active antivirus was found'
    }
    It 'accepts Defender stepping back for another antivirus (<case>)' -ForEach @(
        @{ case = 'passive'; change = { $fake.Status.AMRunningMode = 'Passive Mode'; $fake.Status.AntivirusSignatureAge = [uint32]30 } }
        @{ case = 'status unavailable'; change = { $fake.Broken = @('Defender') } }
    ) {
        $fake.AntiVirusProduct = @((New-Product 'Windows Defender' 393472), (New-Product 'Contoso AV' 397568))
        . $change
        $report = Get-Report
        $report | Should -Match '- No problems found\.'
        $report | Should -Match 'normal while Contoso AV is on'
    }
    It 'does not trust passive mode when the other antivirus is off' {
        $fake.Status.AMRunningMode = 'Passive Mode'
        $fake.AntiVirusProduct = @(New-Product 'Contoso AV' 393472)
        Get-Report | Should -Match 'No active antivirus was found'
    }
    It 'flags old definitions, two other products and a needed restart' {
        $fake.Status.AntivirusSignatureAge = [uint32]9; $fake.Status.RebootRequired = $true
        Get-Report | Should -Match '(?s)definitions are 9 days old.+needs a restart'
        $fake.Status.AntivirusSignatureAge = [uint32]65535
        Get-Report | Should -Match 'never updated its definitions'
        $fake.AntiVirusProduct = @((New-Product 'Contoso AV' 397584), (New-Product 'Fabrikam AV' 397568))
        $report = Get-Report
        $report | Should -Match 'Contoso AV reports that its definitions are out of date'
        $report | Should -Match 'More than one other antivirus is on: Contoso AV, Fabrikam AV'
    }
    It 'reports recent detections by name, uncleaned ones and active threats' {
        $fake.Threats = @([pscustomobject]@{ ThreatID = 5; ThreatName = 'Trojan:Win32/Test'; IsActive = $true })
        $fake.Detections = @(
            [pscustomobject]@{ ThreatID = 5; InitialDetectionTime = (Get-Date).AddDays(-2); ActionSuccess = $false; DomainUser = 'PC\user'; Resources = @('file:_C:\x.exe') }
            [pscustomobject]@{ ThreatID = 6; InitialDetectionTime = (Get-Date).AddDays(-1); ActionSuccess = $true; DomainUser = 'PC\user'; Resources = $null }
            [pscustomobject]@{ ThreatID = 7; InitialDetectionTime = (Get-Date).AddDays(-90); ActionSuccess = $true; DomainUser = 'PC\user'; Resources = $null }
        )
        $report = Get-Report
        $report | Should -Match 'still active: Trojan:Win32/Test\. Disconnect'
        $report | Should -Match 'detected 2 threat\(s\).+cleanup for 1 of them'
        $report | Should -Match 'Trojan:Win32/Test  NOT CONFIRMED CLEAN  user PC\\user\s+file:_C:\\x\.exe'
        $report | Should -Match 'threat ID 6  handled'
        $report | Should -Not -Match 'threat ID 7'
    }
    It 'does not call detections clean without elevation' {
        $fake.Elevated = $false
        $report = Get-Report
        $report | Should -Match 'No problems found in the checks that finished'
        $report | Should -Match 'Defender detections: none were visible, but the full list needs an elevated'
        $report | Should -Match 'Defender exclusions: this needs an elevated'
    }
    It 'lists exclusions and flags only the broad ones' {
        $fake.Preference = @{ ExclusionPath = @('C:\', 'C:\Users', 'C:\Apps\Payroll'); ExclusionExtension = @('exe', 'ldf'); ExclusionProcess = @('sql.exe') }
        $report = Get-Report
        ([regex]::Matches($report, 'file type: (\S+)\. Ask') | ForEach-Object { $_.Groups[1].Value }) -join ' ' | Should -Be 'C:\ C:\Users exe'
        $report | Should -Match 'Path: C:\\Apps\\Payroll'
        $report | Should -Match 'Process: sql\.exe'
    }
    It 'flags a firewall that is off or open, unless another firewall is on' {
        $fake.Firewall[0].Enabled = 'False'; $fake.Firewall[2].DefaultInboundAction = 'Allow'
        $report = Get-Report
        $report | Should -Match 'Firewall is off for Domain networks, which this PC is using now'
        $report | Should -Match 'lets in all unmatched connections on Public networks\.'
        $fake.Firewall[2].DefaultInboundAction = 'Block'
        $fake.FirewallProduct = @(New-Product 'Contoso Firewall' 397568)
        Get-Report | Should -Match '(?s)- No problems found\..+Another firewall is on: Contoso Firewall'
    }
    It 'works on Windows Server, which has no list of security products' {
        $fake.ProductType = 3; $fake.Broken = @('AntiVirusProduct', 'FirewallProduct')
        Get-Report | Should -Match '(?s)- No problems found\..+Windows Server does not keep this list'
        $fake.Status.RealTimeProtectionEnabled = $false
        $report = Get-Report
        $report | Should -Match 'other antivirus could not be checked'
        $report | Should -Not -Match 'No active antivirus'
    }
    It 'says what it could not check' {
        $fake.Broken = @('AntiVirusProduct', 'Defender', 'Firewall')
        $report = Get-Report
        $report | Should -Match 'No problems found in the checks that finished'
        foreach ($item in 'Antivirus registered with Windows', 'Microsoft Defender', 'Windows Firewall') { $report | Should -Match "- ${item}: .+ is broken" }
    }
    It 'runs from the menu with its ticket ID and a 30-day default' {
        $menuKit = Join-Path $TestDrive 'menu/scripts'
        $null = New-Item $menuKit -ItemType Directory -Force
        Copy-Item (Join-Path $scripts 'Invoke-HelpdeskToolkit.ps1'), (Join-Path $scripts 'Common.ps1') $menuKit
        'param($TicketId, $Hours) $global:SecurityCall = "$TicketId/$Hours"' | Set-Content (Join-Path $menuKit 'Test-SecurityStatus.ps1')
        function Read-Host { '' }
        function Pause {}
        & (Join-Path $menuKit 'Invoke-HelpdeskToolkit.ps1') -Option '52' -TicketId INC9 6>$null
        $global:SecurityCall | Should -Be 'INC9/720'
    }
}
