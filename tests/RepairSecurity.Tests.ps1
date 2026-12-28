Describe 'Option 55: turn antivirus and firewall back on' {
    BeforeAll {
        $scripts = Join-Path $TestDrive 'kit/scripts'
        $null = New-Item $scripts -ItemType Directory -Force
        foreach ($file in 'Common', 'Repair-Security', 'Invoke-HelpdeskToolkit') { Copy-Item (Join-Path $PSScriptRoot "../scripts/$file.ps1") $scripts }
        Add-Content (Join-Path $scripts 'Common.ps1') @'

function Test-HelpdeskElevated { $fake.Elevated }
function Test-HelpdeskRemoteSession { $fake.Remote }
function Get-HelpdeskRegistryValue([string]$Path, [string]$Name) { $fake.Registry["$(($Path -split '\\')[-1])/$Name"] }
'@
        $hadRoot = Test-Path Variable:global:RepoRoot
        if ($hadRoot) { $oldRoot = $global:RepoRoot; $oldAudit = $global:AuditLogPath }
        $oldOS = $env:OS; $env:OS = $null

        function Assert-Working($Name) { if ($fake.Broken -contains $Name) { throw "$Name is broken" } }
        function Get-CimInstance($ClassName, $Namespace) {
            Assert-Working $ClassName
            if ($ClassName -eq 'Win32_OperatingSystem') { [pscustomobject]@{ ProductType = $fake.ProductType } } else { $fake[$ClassName] }
        }
        function Get-MpComputerStatus {
            [CmdletBinding()]param()
            if ($fake.DefenderStopped) { throw 'service is stopped' }
            [pscustomobject]@{ AMRunningMode = $fake.Mode; AntivirusEnabled = $true; IsTamperProtected = $true; RealTimeProtectionEnabled = -not $fake.Preference.DisableRealtimeMonitoring }
        }
        function Get-MpPreference { [CmdletBinding()]param() Assert-Working 'Preference'; [pscustomobject]$fake.Preference }
        function Set-MpPreference {
            [CmdletBinding()]param($DisableRealtimeMonitoring, $DisableBehaviorMonitoring, $DisableIOAVProtection, $DisableScriptScanning)
            $fake.Calls += "defender $(@($PSBoundParameters.Keys | Where-Object { $_ -like 'Disable*' } | Sort-Object | ForEach-Object { "$_=$($PSBoundParameters[$_])" }) -join ' ')"
            if ($fake.Broken -contains 'Set') { throw 'Operation failed.' }
            if (-not $fake.Ignored) { foreach ($key in @($PSBoundParameters.Keys | Where-Object { $_ -like 'Disable*' })) { $fake.Preference[$key] = $PSBoundParameters[$key] } }
        }
        function Start-Service { [CmdletBinding()]param($Name) $fake.Calls += "start $Name"; $fake.DefenderStopped = $false }
        function Get-Service { [CmdletBinding()]param($Name) [pscustomobject]@{ Name = $Name; Status = 'Stopped' } }
        function Start-Sleep {}
        function Get-NetConnectionProfile { [CmdletBinding()]param() [pscustomobject]@{ NetworkCategory = 'Private' } }
        function Get-NetFirewallProfile {
            [CmdletBinding()]param($PolicyStore)
            Assert-Working 'Firewall'
            if ($PolicyStore -ne 'ActiveStore') { throw 'wrong store' }
            foreach ($name in 'Domain', 'Private', 'Public') { [pscustomobject]@{ Name = $name; Enabled = "$($fake.Firewall[$name])"; DefaultInboundAction = $fake.Inbound } }
        }
        function Set-NetFirewallProfile {
            [CmdletBinding()]param($Name, $Enabled)
            $fake.Calls += "firewall $($Name -join '+') $Enabled"
            if (-not $fake.Ignored) { foreach ($item in $Name) { $fake.Firewall[$item] = $true } }
        }
        function Get-NetFirewallRule { [CmdletBinding()]param($PolicyStore, $Group) $fake.Rules }
        function netsh.exe {
            $fake.Calls += "netsh $($args[1])"
            if ($fake.Broken -contains "netsh $($args[1])") { $global:LASTEXITCODE = 1; 'Access is denied.'; return }
            if ($args[1] -eq 'export') { 'policy' | Set-Content -LiteralPath $args[2] }
            if ($args[1] -eq 'reset') { foreach ($name in 'Domain', 'Private', 'Public') { $fake.Firewall[$name] = $true } }
            'Ok.'
        }
        function New-Product($Name, $State) { [pscustomobject]@{ displayName = $Name; productState = [uint32]$State } }
        function New-Rule($Enabled, $Network) { [pscustomobject]@{ Enabled = $Enabled; Direction = 'Inbound'; Action = 'Allow'; Profile = $Network } }
        function Set-AllOff { foreach ($name in 'Domain', 'Private', 'Public') { $fake.Firewall[$name] = $false }; $fake.Preference.DisableRealtimeMonitoring = $true }
        # Returns the report. A repair that throws leaves its message in $fake.Error.
        function Invoke-Tool($Parameters = @{}) {
            Get-ChildItem (Join-Path $TestDrive 'kit') -Recurse -Include '*_T1.txt', '*.wfw', 'audit.log' | Remove-Item
            $fake.Error = ''
            try { $null = & (Join-Path $scripts 'Repair-Security.ps1') -TicketId T1 @Parameters 6>&1 3>$null 2>$null } catch { $fake.Error = $_.Exception.Message }
            Get-Content (Get-ChildItem (Join-Path $TestDrive 'kit') -Recurse -Filter 'SecurityRepair_*_T1.txt').FullName -Raw
        }
        function Get-Audit { if (Test-Path $global:AuditLogPath) { Get-Content $global:AuditLogPath -Raw } else { '' } }
        function Get-Backup { @(Get-ChildItem (Join-Path $TestDrive 'kit') -Recurse -Filter 'FirewallBackup_*_T1.wfw') }
    }
    BeforeEach {
        # 397568 = 0x61100, on. 393472 = 0x60100, off.
        $fake = @{
            Elevated = $true; Remote = $false; ProductType = 1; Broken = @(); Registry = @{}; Calls = @(); Ignored = $false; Error = ''
            AntiVirusProduct = @(New-Product 'Windows Defender' 393472); FirewallProduct = @(); DefenderStopped = $false; Mode = 'Normal'
            Preference = @{ DisableRealtimeMonitoring = $false; DisableBehaviorMonitoring = $false; DisableIOAVProtection = $false; DisableScriptScanning = $false }
            Firewall = @{ Domain = $true; Private = $true; Public = $true }; Inbound = 'NotConfigured'; Rules = @()
        }
    }
    AfterAll {
        $env:OS = $oldOS
        if ($hadRoot) { $global:RepoRoot = $oldRoot; $global:AuditLogPath = $oldAudit }
        else { Remove-Variable RepoRoot, AuditLogPath -Scope Global -ErrorAction SilentlyContinue }
        Remove-Variable SecurityRepairCalls -Scope Global -ErrorAction SilentlyContinue
    }

    Context 'Check only' {
        It 'finds nothing wrong when both are on' {
            $report = Invoke-Tool
            $report | Should -Match '- No problems found\.'
            $report | Should -Not -Match 'Could not check'
        }
        It 'reports what is off, and changes nothing' {
            Set-AllOff
            $report = Invoke-Tool
            $report | Should -Match "Defender isn't protecting this PC"
            foreach ($name in 'Domain', 'Private', 'Public') { $report | Should -Match "Firewall is off for $name networks\." }
            $fake.Calls | Should -HaveCount 0
        }
        It 'accepts other products, and names a policy' {
            Set-AllOff
            $fake.AntiVirusProduct = @(New-Product 'Contoso AV' 397568); $fake.FirewallProduct = @(New-Product 'Contoso Firewall' 397568)
            Invoke-Tool | Should -Match '- No problems found\.'
            $fake.FirewallProduct = @(); $fake.Registry = @{ 'StandardProfile/EnableFirewall' = 0 }
            Invoke-Tool | Should -Match 'off for Private networks, because a policy turns it off'
        }
        It 'says what it could not check' {
            $fake.Broken = @('AntiVirusProduct', 'Firewall')
            $report = Invoke-Tool
            $report | Should -Match 'No problems found in the checks that finished'
            $report | Should -Match 'AntiVirusProduct is broken'
            $report | Should -Match 'Firewall is broken The Windows Defender Firewall service \(mpssvc\) is not running'
        }
    }

    Context 'Turn on' {
        It 'turns on only what is off, and records it' {
            $fake.Firewall.Public = $false; $fake.Preference.DisableRealtimeMonitoring = $true; $fake.Preference.DisableScriptScanning = $true
            $report = Invoke-Tool @{ Repair = 'TurnOn' }
            $fake.Calls | Should -Be @('firewall Public True', 'defender DisableRealtimeMonitoring=False DisableScriptScanning=False')
            $report | Should -Match 'Firewall is now on for Public networks\. Existing rules were kept'
            $report | Should -Match 'Defender is now on'
            $report | Should -Match 'Real-time protection: on'
            Get-Audit | Should -Match '(?s)\[INFO\].*Turned on Windows Firewall for: Public.*\[INFO\].*Turned on Microsoft Defender'
            $fake.Error | Should -Be ''
        }
        It 'does nothing when both are already on' {
            Invoke-Tool @{ Repair = 'TurnOn' } | Should -Match '(?s)Firewall was already on.+Defender was already on'
            $fake.Calls | Should -HaveCount 0
        }
        It 'starts Defender when its service is stopped' {
            $fake.DefenderStopped = $true
            Invoke-Tool @{ Repair = 'TurnOn' } | Should -Match 'Defender is now on'
            $fake.Calls | Should -Be @('start WinDefend')
        }
        It 'leaves both alone while other products are active' {
            Set-AllOff
            $fake.AntiVirusProduct = @(New-Product 'Contoso AV' 397568); $fake.FirewallProduct = @(New-Product 'Contoso Firewall' 397568)
            Invoke-Tool @{ Repair = 'TurnOn' } | Should -Match '(?s)because Contoso Firewall is the active firewall.+because Contoso AV is the active antivirus'
            $fake.Calls | Should -HaveCount 0
        }
        It 'does not guess when other products cannot be listed' {
            Set-AllOff
            $fake.Broken = @('AntiVirusProduct', 'FirewallProduct')
            $null = Invoke-Tool @{ Repair = 'TurnOn' }
            $fake.Error | Should -Match 'so nothing was changed'
            $fake.Calls | Should -HaveCount 0
        }
        It 'never claims success when the change does not last' {
            Set-AllOff; $fake.Ignored = $true
            $report = Invoke-Tool @{ Repair = 'TurnOn' }
            $report | Should -Not -Match 'is now on'
            $fake.Error | Should -Match 'Firewall is still off for Domain, Private, Public.+Defender is still off'
            Get-Audit | Should -Match '\[ERROR\]'
            Get-Audit | Should -Not -Match 'Turned on'
        }
        It 'names a policy as the cause, and still turns on the rest' {
            Set-AllOff; $fake.Registry = @{ 'DomainProfile/EnableFirewall' = 0 }
            $report = Invoke-Tool @{ Repair = 'TurnOn' }
            $fake.Calls[0] | Should -Be 'firewall Private+Public True'
            $report | Should -Match 'now on for Private, Public networks'
            $report | Should -Match 'Defender is now on'
            $fake.Error | Should -Match 'still off for Domain networks\. Group Policy turns it off'
            Set-AllOff; $fake.Ignored = $true; $fake.Registry = @{ 'Real-Time Protection/DisableRealtimeMonitoring' = 1 }
            $null = Invoke-Tool @{ Repair = 'TurnOn' }
            $fake.Error | Should -Match 'Defender is still off, because Group Policy or a registry policy'
        }
        It 'turns on Defender even if the firewall fails, and passes on what Windows said' {
            Set-AllOff; $fake.Broken = @('Firewall')
            Invoke-Tool @{ Repair = 'TurnOn' } | Should -Match 'Defender is now on'
            $fake.Error | Should -Match 'Firewall is broken'
            Set-AllOff; $fake.Broken = @('Set')
            $null = Invoke-Tool @{ Repair = 'TurnOn' }
            $fake.Error | Should -Match 'Windows said: Operation failed\. Restart'
        }
        It 'leaves passive mode to whoever manages the PC' {
            $fake.Mode = 'Passive Mode'
            $null = Invoke-Tool @{ Repair = 'TurnOn' }
            $fake.Error | Should -Match 'passive mode'
            $fake.Calls | Should -HaveCount 0
        }
        It 'protects a Remote Desktop session (<case>)' -ForEach @(
            @{ case = 'no rule'; rules = @(); allowed = $false }, @{ case = 'rule off'; rules = @(, @('False', 'Any')); allowed = $false }
            @{ case = 'rule for another network'; rules = @(, @('True', 'Domain')); allowed = $false }
            @{ case = 'rule on'; rules = @(, @('True', 'Domain, Private')); allowed = $true }, @{ case = 'rule for any network'; rules = @(, @('True', 'Any')); allowed = $true }
        ) {
            Set-AllOff; $fake.Remote = $true
            $fake.Rules = @($rules | ForEach-Object { New-Rule $_[0] $_[1] })
            $null = Invoke-Tool @{ Repair = 'TurnOn' }
            $fake.Firewall.Private | Should -Be $allowed
            if ($allowed) { $fake.Error | Should -Be '' } else { $fake.Error | Should -Match 'end this Remote Desktop session' }
        }
        It 'works on Windows Server, which has no list of other products' {
            Set-AllOff; $fake.ProductType = 3; $fake.Broken = @('AntiVirusProduct', 'FirewallProduct')
            Invoke-Tool @{ Repair = 'TurnOn' } | Should -Match '(?s)Firewall is now on.+Defender is now on'
        }
    }

    Context 'Firewall defaults' {
        It 'saves the settings, then resets, and shows how to undo it' {
            Set-AllOff
            $report = Invoke-Tool @{ Repair = 'FirewallDefaults' }
            $fake.Calls | Should -Be @('netsh export', 'netsh reset')
            $backup = Get-Backup
            $backup | Should -HaveCount 1
            $report | Should -Match ([regex]::Escape("netsh advfirewall import `"$($backup[0].FullName)`""))
            Get-Audit | Should -Match '\[INFO\].*Reset Windows Firewall to its defaults\. Previous settings: .+\.wfw'
        }
        It 'does not reset when the settings cannot be saved' {
            $fake.Broken = @('netsh export')
            $null = Invoke-Tool @{ Repair = 'FirewallDefaults' }
            $fake.Calls | Should -Be @('netsh export')
            $fake.Error | Should -Match 'could not be saved first\. Access is denied'
        }
        It 'reports a failed reset, but keeps the copy' {
            $fake.Broken = @('netsh reset')
            Invoke-Tool @{ Repair = 'FirewallDefaults' } | Should -Not -Match 'was reset to its defaults'
            $fake.Error | Should -Match 'could not reset'
            Get-Backup | Should -HaveCount 1
        }
        It 'refuses when <case>' -ForEach @(
            @{ case = 'on a server'; change = { $fake.ProductType = 3 }; message = 'On Windows Server' }
            @{ case = 'over Remote Desktop'; change = { $fake.Remote = $true }; message = 'end this session' }
            @{ case = 'another firewall is active'; change = { $fake.FirewallProduct = @(New-Product 'Contoso Firewall' 397568) }; message = 'Contoso Firewall is the active' }
        ) {
            . $change
            $null = Invoke-Tool @{ Repair = 'FirewallDefaults' }
            $fake.Error | Should -Match $message
            $fake.Calls | Should -HaveCount 0
        }
    }

    It 'needs elevation, and -WhatIf changes nothing (<_>)' -ForEach 'TurnOn', 'FirewallDefaults' {
        Set-AllOff
        Invoke-Tool @{ Repair = $_; WhatIf = $true } | Should -Match 'othing was changed'
        $fake.Elevated = $false
        $null = Invoke-Tool @{ Repair = $_ }
        $fake.Error | Should -Match 'elevated'
        $fake.Calls | Should -HaveCount 0
    }
    It 'checks first, then runs only the repair chosen in the menu (<answer>, <confirm>, elevated <elevated>)' -ForEach @(
        @{ answer = ''; confirm = 'Y'; elevated = $true; calls = 'INC9/' }, @{ answer = 't'; confirm = ''; elevated = $true; calls = 'INC9/ INC9/TurnOn' }
        @{ answer = 'D'; confirm = ''; elevated = $true; calls = 'INC9/' }, @{ answer = 'D'; confirm = 'y'; elevated = $true; calls = 'INC9/ INC9/FirewallDefaults' }
        @{ answer = 'T'; confirm = 'y'; elevated = $false; calls = 'INC9/' }
    ) {
        $fake.Elevated = $elevated
        $menuKit = Join-Path $TestDrive 'menu/scripts'
        $null = New-Item $menuKit -ItemType Directory -Force
        Copy-Item (Join-Path $scripts 'Invoke-HelpdeskToolkit.ps1'), (Join-Path $scripts 'Common.ps1') $menuKit
        'param($TicketId, $Repair) $global:SecurityRepairCalls += "$TicketId/$Repair"' | Set-Content (Join-Path $menuKit 'Repair-Security.ps1')
        $global:SecurityRepairCalls = @()
        function Read-Host($Prompt) { if ($Prompt -match '^Repair') { $answer } elseif ($Prompt -match 'Continue') { $confirm } else { '' } }
        function Pause {}
        & (Join-Path $menuKit 'Invoke-HelpdeskToolkit.ps1') -Option '55' -TicketId INC9 6>$null 3>$null
        $global:SecurityRepairCalls -join ' ' | Should -Be $calls
    }
}
