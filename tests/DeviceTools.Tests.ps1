Describe 'Device and Windows health tools' {
    BeforeAll {
        $scripts = Join-Path $TestDrive 'kit/scripts'
        $null = New-Item $scripts -ItemType Directory -Force
        foreach ($file in 'Common', 'Test-CrashHistory', 'Test-PerformanceNow', 'Test-AudioVideoDevices', 'Test-DockAndDisplay', 'Test-BatteryAndDrive', 'Repair-SystemFiles', 'Test-DomainTrust', 'Test-UserProfile', 'Get-SerialAndDrivers', 'Invoke-HelpdeskToolkit') {
            Copy-Item (Join-Path $PSScriptRoot "../scripts/$file.ps1") $scripts
        }
        # The real helpers, with Windows itself replaced by the data in $fake.
        Add-Content (Join-Path $scripts 'Common.ps1') @'

function Test-HelpdeskElevated { $fake.Elevated }
function Get-CurrentAccountName { 'PC\user' }
function Get-SessionDesktopUser { $fake.Desktop }
function Get-HelpdeskRegistryValue([string]$Path, [string]$Name) { $fake.Registry["$Path|$Name"] }
function Get-HelpdeskRegistrySubkey([string]$Path) { if ($fake.Subkeys[$Path]) { $fake.Subkeys[$Path] } }
'@
        $hadRoot = Test-Path Variable:global:RepoRoot
        if ($hadRoot) { $oldRoot = $global:RepoRoot; $oldAudit = $global:AuditLogPath }
        $oldOS = $env:OS; $env:OS = $null
        $oldWindows = $env:SystemRoot; $env:SystemRoot = Join-Path $TestDrive 'Windows'
        $oldSession = $env:SESSIONNAME; $env:SESSIONNAME = 'Console'

        function Get-CimInstance($ClassName, $Namespace, $Filter) {
            if ($fake.Broken -contains $ClassName) { throw "$ClassName is broken" }
            $value = $fake.Cim[$ClassName]
            if ($value -is [scriptblock]) { & $value } elseif ($null -ne $value) { $value }
        }
        function Get-WinEvent([hashtable]$FilterHashtable, $MaxEvents) {
            if ($fake.LogError) { throw $fake.LogError }
            $key = if ($FilterHashtable.ContainsKey('ProviderName')) { $FilterHashtable.ProviderName } else { $FilterHashtable.LogName }
            $found = @($fake.Events[$key] | Where-Object { $_ -and $_.Id -in $FilterHashtable.Id })
            if ($found.Count) { $found } else { Write-Error 'No events were found.' -ErrorId 'NoMatchingEventsFound' -ErrorAction Stop }
        }
        function New-Record([int]$Id, [object[]]$Values, $Time = (Get-Date).AddHours(-1)) {
            [pscustomobject]@{ Id = $Id; TimeCreated = $Time; Properties = @($Values | ForEach-Object { [pscustomobject]@{ Value = $_ } }) }
        }
        function New-Device($Name, $Class, $Code = 0, $Id = $Name) { [pscustomobject]@{ Name = $Name; PNPClass = $Class; ConfigManagerErrorCode = [uint32]$Code; PNPDeviceID = $Id } }
        function Invoke-Tool($Name, $Parameters = @{}) {
            $global:ToolOutput = & (Join-Path $scripts "$Name.ps1") -TicketId T1 @Parameters 6>&1 3>$null | Out-String
            Get-ToolReport
        }
        function Get-ToolReport { Get-Content (Get-ChildItem (Join-Path $TestDrive 'kit') -Recurse -Filter '*_T1.txt').FullName -Raw }
    }
    BeforeEach {
        Get-ChildItem (Join-Path $TestDrive 'kit') -Recurse -Filter '*_T1.txt' | Remove-Item
        $fake = @{ Elevated = $true; Desktop = 'PC\user'; Registry = @{}; Subkeys = @{}; Cim = @{}; Events = @{}; Broken = @(); LogError = $null }
    }
    AfterAll {
        $env:OS = $oldOS; $env:SystemRoot = $oldWindows; $env:SESSIONNAME = $oldSession
        if ($hadRoot) { $global:RepoRoot = $oldRoot; $global:AuditLogPath = $oldAudit }
        else { Remove-Variable RepoRoot, AuditLogPath -Scope Global -ErrorAction SilentlyContinue }
        Remove-Variable ToolOutput -Scope Global -ErrorAction SilentlyContinue
    }

    Context 'Option 40: crashes' {
        It 'names stop codes, separates power loss from blue screens and groups app crashes' {
            $fake.Events = @{
                'Microsoft-Windows-WER-SystemErrorReporting' = @(New-Record 1001 @('0x0000009f (0x3, 0x0)', 'C:\x.dmp'))
                'Microsoft-Windows-Kernel-Power' = @((New-Record 41 @(159, 0, 0, 0, 0, 0, 0)), (New-Record 41 @(0, 0, 0, 0, 0, 0, 0)))
                'Application Error' = @(1..3 | ForEach-Object { New-Record 1000 @('EXCEL.EXE', '16', 'x', 'addin.dll', '1', 'x', 'c0000005') })
            }
            $report = Invoke-Tool 'Test-CrashHistory'
            $report | Should -Match 'DRIVER_POWER_STATE_FAILURE'
            $report | Should -Match '1 shutdown\(s\) without a stop code'
            $report | Should -Match 'EXCEL.EXE crashed 3 times in addin.dll'
            $report | Should -Match 'Ticket: T1'
        }
        It 'handles a stop code above the 32-bit signed range' {
            $fake.Events = @{ 'Microsoft-Windows-WER-SystemErrorReporting' = @(New-Record 1001 @('0xc000021a (0x0)')) }
            Invoke-Tool 'Test-CrashHistory' | Should -Match 'unrecognized stop code  0xc000021a'
        }
        It 'reports a quiet log as clean and an unreadable one as unchecked' {
            Invoke-Tool 'Test-CrashHistory' | Should -Match '- No problems found\.'
            Get-ChildItem (Join-Path $TestDrive 'kit') -Recurse -Filter '*_T1.txt' | Remove-Item
            $fake.LogError = 'Access is denied'
            $report = Invoke-Tool 'Test-CrashHistory'
            $report | Should -Not -Match '- No problems found\.'
            $report | Should -Match 'Blue screens: Access is denied'
        }
    }

    Context 'Option 41: performance' {
        BeforeEach {
            $fake.Clock = [datetime]'2026-01-10 10:00'
            function Start-Sleep($Seconds) { $fake.Clock = $fake.Clock.AddSeconds($Seconds) }
            function Get-Date { $fake.Clock }
            $fake.Reads = 0
            $fake.Cim = @{
                Win32_OperatingSystem = [pscustomobject]@{ TotalVisibleMemorySize = 8GB / 1KB; LastBootUpTime = [datetime]'2026-01-09' }
                Win32_ComputerSystem = [pscustomobject]@{ NumberOfLogicalProcessors = 4 }
                Win32_PerfFormattedData_PerfOS_Processor = [pscustomobject]@{ PercentProcessorTime = [uint64]90 }
                Win32_PerfFormattedData_PerfOS_Memory = [pscustomobject]@{ AvailableMBytes = [uint64]4000; PercentCommittedBytesInUse = [uint32]40 }
                Win32_PerfFormattedData_PerfDisk_PhysicalDisk = [pscustomobject]@{ PercentIdleTime = [uint64]95 }
                Win32_Process = {
                    $fake.Reads++
                    # busy.exe uses 20 CPU seconds in a 10 second sample: half of four processors.
                    $used = if ($fake.Reads -gt 1) { 120 } else { 100 }
                    foreach ($row in @(@(0, 'System Idle Process', 9999), @(10, 'busy.exe', $used), @(11, 'old.exe', 5000))) {
                        [pscustomobject]@{ ProcessId = $row[0]; Name = $row[1]; CreationDate = 'x'; KernelModeTime = [uint64]0; UserModeTime = [uint64]($row[2] * 1e7)
                            ReadTransferCount = [uint64]0; WriteTransferCount = [uint64]0; PrivatePageCount = [uint64]200MB }
                    }
                }
            }
        }
        It 'measures use during the sample, not since each app started' {
            $report = Invoke-Tool 'Test-PerformanceNow' @{ Seconds = 10 }
            $report | Should -Match 'busy\.exe is using 50% of the whole CPU'
            $report | Should -Match 'CPU is busy \(90% average\)\. Using most: busy\.exe'
            $report | Should -Not -Match 'old\.exe is using|Idle Process|Memory is nearly full|disk is busy|not restarted'
            $report | Should -Match '200 MB +busy\.exe \(1\)'
        }
        It 'flags low memory, a busy disk and a long uptime' {
            $fake.Cim.Win32_PerfFormattedData_PerfOS_Memory.AvailableMBytes = [uint64]300
            $fake.Cim.Win32_PerfFormattedData_PerfDisk_PhysicalDisk.PercentIdleTime = [uint64]2
            $fake.Cim.Win32_OperatingSystem.LastBootUpTime = [datetime]'2025-12-01'
            $report = Invoke-Tool 'Test-PerformanceNow' @{ Seconds = 5 }
            $report | Should -Match 'Memory is nearly full'
            $report | Should -Match 'disk is busy 98%'
            $report | Should -Match 'not restarted for 40 days'
        }
        It 'still ranks apps when the overall counters are broken' {
            $fake.Broken = 'Win32_PerfFormattedData_PerfOS_Processor'
            $report = Invoke-Tool 'Test-PerformanceNow' @{ Seconds = 10 }
            $report | Should -Match 'Overall CPU, memory and disk use: .* is broken'
            $report | Should -Match 'Most CPU'
        }
    }

    Context 'Option 42: camera and audio' {
        BeforeEach {
            function Get-Service($Name) { [pscustomobject]@{ Status = if ($Name -eq 'FrameServer') { 'Stopped' } else { 'Running' } } }
            $audio = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\MMDevices\Audio'
            $consent = 'SOFTWARE\Microsoft\Windows\CurrentVersion\CapabilityAccessManager\ConsentStore'
            $fake.Cim.Win32_PnPEntity = @((New-Device 'Webcam' 'Camera'), (New-Device 'Headset' 'MEDIA'))
            $fake.Subkeys = @{ "$audio\Capture" = @('{a}'); "$audio\Render" = @('{b}') }
            $fake.Registry = @{
                "$audio\Capture\{a}|DeviceState" = 1; "$audio\Render\{b}|DeviceState" = 1
                "$audio\Capture\{a}\Properties|{a45c254e-df1c-4efd-8020-67d146a850e0},2" = 'Headset Mic'
                "$audio\Capture\{a}\Properties|{b3f8fa53-0004-438e-9003-51a46e139bfc},6" = 'Jabra'
            }
        }
        It 'finds nothing wrong with a working setup' {
            $report = Invoke-Tool 'Test-AudioVideoDevices'
            $report | Should -Match '- No problems found\.'
            $report | Should -Match 'Ready +Headset Mic \(Jabra\)'
        }
        It 'explains a disabled microphone, a privacy block and a faulty camera' {
            $fake.Registry["$audio\Capture\{a}|DeviceState"] = 0x10000002
            $fake.Registry["HKCU:\$consent\microphone\NonPackaged|Value"] = 'Deny'
            $fake.Registry["HKCU:\$consent\webcam\MSTeams_8wekyb3d8bbwe|Value"] = 'Deny'
            $fake.Subkeys["HKCU:\$consent\webcam"] = @('NonPackaged', 'MSTeams_8wekyb3d8bbwe')
            $fake.Cim.Win32_PnPEntity = @(New-Device 'Webcam' 'Camera' 43)
            $report = Invoke-Tool 'Test-AudioVideoDevices'
            $report | Should -Match 'No microphone is ready\. Disabled in Sound settings: Headset Mic'
            $report | Should -Match 'Microphone access is off for desktop apps'
            $report | Should -Match 'Camera access is off for MSTeams'
            $report | Should -Match 'Webcam reported a problem and was stopped \(code 43\)'
        }
        It 'says when the privacy settings belong to someone else' {
            $fake.Desktop = 'PC\other'
            Invoke-Tool 'Test-AudioVideoDevices' | Should -Match 'signed-in desktop user is PC\\other'
        }
    }

    Context 'Option 43: docks and displays' {
        BeforeEach {
            $fake.Cim = @{
                WmiMonitorConnectionParams = @([pscustomobject]@{ InstanceName = 'm0'; VideoOutputTechnology = [uint32]2147483648 }, [pscustomobject]@{ InstanceName = 'm1'; VideoOutputTechnology = [uint32]10 })
                WmiMonitorID = @([pscustomobject]@{ InstanceName = 'm0'; Active = $true; UserFriendlyName = $null }, [pscustomobject]@{ InstanceName = 'm1'; Active = $true; UserFriendlyName = [uint16[]](68, 69, 76, 76, 0, 0) })
                Win32_VideoController = [pscustomobject]@{ Name = 'Intel'; DriverVersion = '1'; DriverDate = [datetime]'2026-01-01'; PNPDeviceID = 'PCI\1' }
                Win32_PnPEntity = @(New-Device 'ThinkPad Dock' 'USB')
            }
            $gone = @()
            function Get-PnpDevice { $gone }
            function Get-PnpDeviceProperty($InstanceId, $KeyName) { $InstanceId | ForEach-Object { [pscustomobject]@{ InstanceId = $_; Data = (Get-Date).AddMinutes(-90).Date.AddHours((Get-Date).AddMinutes(-90).Hour) } } }
        }
        It 'lists displays and their connection' {
            $report = Invoke-Tool 'Test-DockAndDisplay'
            $report | Should -Match 'Laptop screen - built in'
            $report | Should -Match 'DELL - DisplayPort or USB-C'
            $report | Should -Match 'ThinkPad Dock'
            $report | Should -Match '- No problems found\.'
        }
        It 'flags faults, a lost dock and a missing external display' {
            $fake.Cim.WmiMonitorID = @($fake.Cim.WmiMonitorID[0])
            $fake.Cim.Win32_PnPEntity = @((New-Device 'USB hub' 'USB' 10 'USB\1'), (New-Device 'Fingerprint' 'Biometric' 22))
            $fake.Events['Microsoft-Windows-Kernel-PnP/Configuration'] = @(1..3 | ForEach-Object { New-Record 411 @('USB\1') })
            $gone = @(1..3 | ForEach-Object { [pscustomobject]@{ InstanceId = "g$_"; FriendlyName = "Gone $_"; Class = 'USB'; Present = $false } })
            $report = Invoke-Tool 'Test-DockAndDisplay'
            $report | Should -Match 'no external display'
            $report | Should -Match 'USB hub cannot start \(code 10\)'
            $report | Should -Match 'USB hub failed to start 3 times'
            $report | Should -Not -Match '- Fingerprint is disabled'
            $report | Should -Match '3 devices disconnected together'
        }
    }

    Context 'Option 44: battery and drives' {
        BeforeEach {
            $full = 25000
            $wear = 5
            $fake.Cim.Win32_Battery = [pscustomobject]@{ Name = 'x' }
            function powercfg.exe {
                "<BatteryReport xmlns='http://schemas.microsoft.com/battery/2012'><Batteries><Battery><Id>B1</Id><Manufacturer>LGC</Manufacturer><DesignCapacity>50000</DesignCapacity><FullChargeCapacity>$full</FullChargeCapacity><CycleCount>0</CycleCount></Battery></Batteries></BatteryReport>" |
                    Set-Content -LiteralPath $args[-1]
            }
            function Get-PhysicalDisk { [pscustomobject]@{ FriendlyName = 'SSD'; MediaType = 'SSD'; Size = 512GB; HealthStatus = 'Healthy'; OperationalStatus = 'OK' } }
            function Get-StorageReliabilityCounter { process { [pscustomobject]@{ Wear = $wear; Temperature = 30; PowerOnHours = $null; ReadErrorsUncorrected = $null; WriteErrorsUncorrected = 0 } } }
        }
        It 'reports a worn battery and logged drive errors' {
            $fake.Events.disk = @(New-Record 7 @())
            $report = Invoke-Tool 'Test-BatteryAndDrive'
            $report | Should -Match 'Battery LGC B1 holds only 50% of its original capacity\. Replace it'
            $report | Should -Match '1 drive or file system error'
            $report | Should -Match 'Hours powered on: not reported'
        }
        It 'reports a worn drive and copes with a PC that has no battery' {
            $fake.Cim.Win32_Battery = $null
            $wear = 95
            $report = Invoke-Tool 'Test-BatteryAndDrive'
            $report | Should -Match 'SSD has used 95% of its rated life'
            $report | Should -Match 'None\. This looks like a desktop'
        }
        It 'says what was skipped without elevation' {
            $fake.Elevated = $false
            $full = 49000
            $report = Invoke-Tool 'Test-BatteryAndDrive'
            $report | Should -Match 'need an elevated PowerShell'
            $report | Should -Not -Match '- No problems found\.'
        }
    }

    Context 'Option 45: system files' {
        BeforeEach {
            $fake.Calls = @()
            $store = 'Healthy'
            $sfcLines = @('[SR] Verify complete')
            $pending = $false
            $restoreError = $null
            $cbs = Join-Path $TestDrive 'Windows'
            $null = New-Item (Join-Path $cbs 'Logs\CBS') -ItemType Directory -Force
            $logFile = Join-Path $cbs 'Logs\CBS\CBS.log'
            Mock Test-Path { $pending } -ParameterFilter { $LiteralPath -like 'HKLM:*' }
            function Repair-WindowsImage([switch]$Online, [switch]$ScanHealth, [switch]$RestoreHealth) {
                if ($RestoreHealth) {
                    $fake.Calls += 'restore'
                    if ($restoreError) { throw $restoreError }
                    return [pscustomobject]@{ ImageHealthState = 'Healthy'; RestartNeeded = $false }
                }
                $fake.Calls += 'scan'
                [pscustomobject]@{ ImageHealthState = $store; RestartNeeded = $false }
            }
            function Start-Process {
                $fake.Calls += 'sfc'
                @('2001-01-01 00:00:00, Info CSI [SR] Cannot repair member file old.dll') + @($sfcLines | ForEach-Object { "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), Info CSI $_" }) | Set-Content -LiteralPath $logFile
                [pscustomobject]@{ ExitCode = 0 }
            }
        }
        It 'leaves a healthy component store alone and ignores old SFC log lines' {
            $report = Invoke-Tool 'Repair-SystemFiles'
            $fake.Calls -join ',' | Should -Be 'scan,sfc'
            $report | Should -Match 'SFC found no damaged system files'
        }
        It 'repairs the store before running SFC, and audits both' {
            $store = 'Repairable'
            $sfcLines = @('[SR] Repairing corrupted file x.dll', '[SR] Verify complete')
            $report = Invoke-Tool 'Repair-SystemFiles'
            $fake.Calls -join ',' | Should -Be 'scan,restore,sfc'
            $report | Should -Match 'found damaged system files and repaired them'
            $audit = Get-Content $global:AuditLogPath -Raw
            $audit | Should -Match 'Repaired the component store'
            $audit | Should -Match 'Ran SFC'
        }
        It 'reports files SFC could not repair, and an unknown result as unknown' {
            $sfcLines = @('[SR] Cannot repair member file x.dll', '[SR] Verify complete')
            Invoke-Tool 'Repair-SystemFiles' | Should -Match 'could not repair'
            Get-ChildItem (Join-Path $TestDrive 'kit') -Recurse -Filter '*_T1.txt' | Remove-Item
            $sfcLines = @('no result')
            Invoke-Tool 'Repair-SystemFiles' | Should -Match 'could not be confirmed'
        }
        It 'does not run SFC against a store that stays damaged (<state>)' -ForEach @(@{ state = 'NonRepairable'; expected = 'scan' }, @{ state = 'Repairable'; expected = 'scan,restore' }) {
            $store = $state
            $restoreError = 'Error 0x800f081f'
            $report = Invoke-Tool 'Repair-SystemFiles' 2>$null
            $fake.Calls -join ',' | Should -Be $expected
            $report | Should -Match 'SFC was not run'
        }
        It 'changes nothing with -WhatIf, but still saves the report' {
            $store = 'Repairable'
            Invoke-Tool 'Repair-SystemFiles' @{ WhatIf = $true } | Should -Match 'Nothing was changed'
            $fake.Calls -join ',' | Should -Be 'scan'
        }
        It 'stops for a pending restart or a non-elevated session' {
            $pending = $true
            Invoke-Tool 'Repair-SystemFiles' | Should -Match 'waiting for a restart'
            $fake.Elevated = $false
            { & (Join-Path $scripts 'Repair-SystemFiles.ps1') } | Should -Throw '*elevated*'
            $fake.Calls.Count | Should -Be 0
        }
    }

    Context 'Option 46: domain trust' {
        BeforeEach {
            $trust = 'Trusted DC Connection Status Status = 0 0x0 NERR_Success', 'Trust Verification Status = 0 0x0 NERR_Success'
            $offset = '+00.0120000s'
            $certificates = @()
            $fake.Cim.Win32_ComputerSystem = [pscustomobject]@{ PartOfDomain = $true; Domain = 'corp.example' }
            function nltest.exe { $trust }
            function w32tm.exe { "10:00:00, $offset" }
            function Get-ChildItem($Path) { if ($Path -like 'Cert:\LocalMachine*') { $certificates } }
            function New-Certificate($Subject, $From, $To, $Issuer = 'CN=CA', $Key = $true) {
                [pscustomobject]@{ Subject = $Subject; Issuer = $Issuer; Thumbprint = 'AB'; HasPrivateKey = $Key; NotBefore = (Get-Date).AddDays($From); NotAfter = (Get-Date).AddDays($To)
                    EnhancedKeyUsageList = @([pscustomobject]@{ ObjectId = '1.3.6.1.5.5.7.3.2' }) }
            }
            function Get-ToolReport { [IO.File]::ReadAllText(([IO.Directory]::GetFiles((Join-Path $TestDrive 'kit'), '*_T1.txt', 'AllDirectories'))[0]) }
        }
        It 'accepts a working trust and clock' {
            $report = Invoke-Tool 'Test-DomainTrust'
            $report | Should -Match 'Domain trust: working'
            $report | Should -Match '- No problems found\.'
        }
        It 'tells a broken trust from an unreachable domain controller (<code>)' -ForEach @(
            @{ code = 1789; expected = 'is broken \(code 1789\)' }, @{ code = 1311; expected = 'No domain controller could be reached' }, @{ code = 5; expected = 'access denied' }
        ) {
            $trust = "I_NetLogonControl failed: Status = $code 0x1 ERROR"
            Invoke-Tool 'Test-DomainTrust' | Should -Match $expected
        }
        It 'flags a clock that blocks sign-in, in either number format' {
            $offset = '-412,5000000s'
            Invoke-Tool 'Test-DomainTrust' | Should -Match 'clock is 41[23] seconds out'
        }
        It 'flags certificates that matter and ignores replaced or self-renewing ones' {
            $certificates = @(
                (New-Certificate 'CN=vpn' -400 -5), (New-Certificate 'CN=wifi' -400 -5), (New-Certificate 'CN=wifi' -10 300)
                (New-Certificate 'CN=soon' -300 10), (New-Certificate 'CN=daily' -0.5 0.5 'CN=MS-Organization-P2P-Access [2026]'), (New-Certificate 'CN=nokey' -10 300 'CN=CA' $false)
            )
            $report = Invoke-Tool 'Test-DomainTrust'
            $report | Should -Match 'certificate CN=vpn has expired'
            $report | Should -Match 'certificate CN=soon expires soon'
            $report | Should -Match 'CN=nokey has no private key'
            $report | Should -Not -Match 'certificate CN=(wifi|daily)'
        }
    }

    Context 'Option 47: missing profile' {
        BeforeEach {
            $users = Join-Path $TestDrive 'Users'
            if (Test-Path $users) { Remove-Item $users -Recurse -Force }
            $list = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList'
            $shell = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders'
            $sid = 'S-1-5-21-1-2-3-1001'
            $personal = 'Desktop', 'Documents', 'Pictures', 'Downloads'
            foreach ($name in $personal) { $null = New-Item (Join-Path $users "user/$name") -ItemType Directory -Force }
            $saved = @{}
            foreach ($name in 'USERPROFILE', 'OneDrive', 'OneDriveCommercial', 'OneDriveConsumer') {
                $saved[$name] = [Environment]::GetEnvironmentVariable($name)
                [Environment]::SetEnvironmentVariable($name, $null)
            }
            $env:USERPROFILE = Join-Path $users 'user'
            $fake.Subkeys = @{ $list = @('S-1-5-18', $sid) }
            $fake.Registry = @{ "$list|ProfilesDirectory" = $users; "$list\$sid|ProfileImagePath" = $env:USERPROFILE }
            $fake.Cim.Win32_UserProfile = [pscustomobject]@{ SID = $sid; Status = [uint32]0; Loaded = $true }
            function New-ProfileEvent([int]$Id, $Sid) { New-Record $Id @() | Add-Member -NotePropertyName UserId -NotePropertyValue $Sid -PassThru }
        }
        AfterEach { foreach ($name in $saved.Keys) { [Environment]::SetEnvironmentVariable($name, $saved[$name]) } }

        It 'finds nothing wrong with a healthy profile' {
            $report = Invoke-Tool 'Test-UserProfile'
            $report | Should -Match '- No problems found\.'
            $report | Should -Match "$sid  \[in use\]"
            $report | Should -Not -Match 'S-1-5-18'
        }
        It 'explains a temporary profile and says where the original files are' {
            $null = New-Item (Join-Path $users 'TEMP.PC') -ItemType Directory
            $original = $env:USERPROFILE
            $env:USERPROFILE = Join-Path $users 'TEMP.PC'
            $fake.Subkeys[$list] = @($sid, "$sid.bak")
            $fake.Registry["$list\$sid|ProfileImagePath"] = $env:USERPROFILE
            $fake.Registry["$list\$sid.bak|ProfileImagePath"] = $original
            $fake.Cim.Win32_UserProfile.Status = [uint32]1
            $fake.Events = @{ 'Microsoft-Windows-User Profiles Service' = @((New-ProfileEvent 1511 $sid), (New-ProfileEvent 1511 $sid), (New-ProfileEvent 1530 $sid)) }
            $report = Invoke-Tool 'Test-UserProfile'
            $report | Should -Match 'signed in with a temporary profile \('
            $report | Should -Match "set it aside: $sid\.bak\. Their files should still be in $([regex]::Escape($original))\."
            $report | Should -Match 'user: Windows signed in with a temporary profile, 2 time\(s\)'
            $report | Should -Not -Match '1530|other profile folders'
        }
        It 'does not raise a leftover .bak entry for a profile that works again' {
            $fake.Subkeys[$list] = @($sid, "$sid.bak")
            $fake.Registry["$list\$sid.bak|ProfileImagePath"] = $env:USERPROFILE
            $report = Invoke-Tool 'Test-UserProfile'
            $report | Should -Match '- No problems found\.'
            $report | Should -Match 'set aside by Windows \(\.bak\)'
        }
        It 'points to the old folder when Windows made a new profile beside it' {
            $env:USERPROFILE = Join-Path $users 'user.CONTOSO'
            foreach ($name in $personal) { $null = New-Item (Join-Path $env:USERPROFILE $name) -ItemType Directory -Force }
            $null = New-Item (Join-Path $users 'username') -ItemType Directory
            $fake.Registry["$list\$sid|ProfileImagePath"] = $env:USERPROFILE
            $report = Invoke-Tool 'Test-UserProfile'
            $report | Should -Match "other profile folders with the same user name: $([regex]::Escape((Join-Path $users 'user')))\. Look"
            $report | Should -Match 'that no account uses'
        }
        It 'reports a damaged profile and one whose folder is gone' {
            $fake.Cim.Win32_UserProfile.Status = [uint32]8
            $fake.Subkeys[$list] += 'S-1-12-1-5-6-7-8'
            $fake.Registry["$list\S-1-12-1-5-6-7-8|ProfileImagePath"] = Join-Path $users 'gone'
            $report = Invoke-Tool 'Test-UserProfile'
            $report | Should -Match 'marks the profile .+user as damaged'
            $report | Should -Match 'S-1-12-1-5-6-7-8 points to .+gone, which does not exist'
        }
        It 'finds folders on an unreachable server, missing folders and files left in OneDrive' {
            Add-Content (Join-Path $scripts 'Common.ps1') 'function Test-TcpPort { $false }'
            $env:OneDrive = Join-Path $TestDrive 'OneDrive'
            $null = New-Item (Join-Path $env:OneDrive 'Desktop/plan.txt') -Force
            $fake.Registry["$shell|Personal"] = '\\files01\home\user'
            $fake.Registry["$shell|My Pictures"] = Join-Path $users 'nowhere'
            $report = Invoke-Tool 'Test-UserProfile'
            $report | Should -Match 'Documents is kept on files01, which cannot be reached'
            $report | Should -Match 'Pictures points to .+nowhere, which does not exist'
            $report | Should -Match 'Desktop is empty, but .+OneDrive.Desktop has files'
        }
        It 'does not judge folders from another account, or call an unreadable log clean' {
            $fake.Desktop = 'PC\other'
            $fake.LogError = 'Access is denied'
            $report = Invoke-Tool 'Test-UserProfile'
            $report | Should -Match 'signed-in desktop user is PC\\other'
            $report | Should -Match 'Profile errors: Access is denied'
            $report | Should -Not -Match 'Personal folders|- No problems found\.'
        }
    }

    Context 'Option 48: serial number and drivers' {
        BeforeEach {
            $opened = @{ Url = ''; Copied = '' }
            function Start-Process($FilePath) { $opened.Url = $FilePath }
            function Set-Clipboard($Value) { $opened.Copied = $Value }
            $fake.Cim = @{
                Win32_ComputerSystem = [pscustomobject]@{ Manufacturer = 'Dell Inc.'; Model = 'Latitude 7440'; SystemSKUNumber = '0C1A' }
                Win32_BIOS = [pscustomobject]@{ SerialNumber = 'ABC1234 '; SMBIOSBIOSVersion = '1.9.0'; ReleaseDate = [datetime]'2026-03-01' }
                Win32_SystemEnclosure = [pscustomobject]@{ SerialNumber = 'CASE1' }
                Win32_BaseBoard = [pscustomobject]@{ SerialNumber = '/BOARD1/' }
                Win32_OperatingSystem = [pscustomobject]@{ Caption = 'Windows 11 Pro'; BuildNumber = '26100'; OSArchitecture = '64-bit' }
                Win32_PnPSignedDriver = @(
                    [pscustomobject]@{ DeviceClass = 'NET'; DeviceName = 'Intel Wi-Fi'; DriverProviderName = 'Intel'; DriverVersion = '23.1'; DriverDate = [datetime]'2026-01-02' }
                    [pscustomobject]@{ DeviceClass = 'NET'; DeviceName = 'WAN Miniport'; DriverProviderName = 'Microsoft'; DriverVersion = '10'; DriverDate = $null }
                )
            }
        }
        It 'shows the serial number, driver page and installed drivers, and opens nothing by itself' {
            $report = Invoke-Tool 'Get-SerialAndDrivers'
            $report | Should -Match 'Dell Inc\. Latitude 7440: serial number ABC1234\.'
            $report | Should -Match 'dell\.com/support/drivers - search there by service tag: ABC1234\.'
            $report | Should -Match 'Intel Wi-Fi  23\.1  2026-01-02'
            $report | Should -Not -Match 'WAN Miniport|Could not check'
            $opened.Url | Should -Be ''
        }
        It 'gives a hardware ID and catalog link for a device without a driver, but not a disabled one' {
            $missing = New-Device $null $null 28 'PCI\X\1' | Add-Member -NotePropertyName HardwareID -NotePropertyValue @('PCI\VEN_8086&DEV_15F3&SUBSYS_1&REV_03') -PassThru
            $disabled = New-Device 'Old card' 'NET' 22 | Add-Member -NotePropertyName HardwareID -NotePropertyValue $null -PassThru
            $fake.Cim.Win32_PnPEntity = @($missing, $disabled)
            $report = Invoke-Tool 'Get-SerialAndDrivers'
            $report | Should -Match 'Unknown device has no driver installed \(code 28\)'
            $report | Should -Match 'q=PCI%5CVEN_8086%26DEV_15F3\s'
            $report | Should -Not -Match 'Old card'
        }
        It 'skips placeholder serial numbers and never offers the motherboard number' {
            $fake.Cim.Win32_BIOS.SerialNumber = 'To be filled by O.E.M.'
            $fake.Cim.Win32_SystemEnclosure.SerialNumber = 'Default string'
            $report = Invoke-Tool 'Get-SerialAndDrivers'
            $report | Should -Match 'no serial number found'
            $report | Should -Match 'Motherboard serial number: /BOARD1/'
        }
        It 'uses the Lenovo name, and the model for makers that search by it' {
            $fake.Cim.Win32_ComputerSystem = [pscustomobject]@{ Manufacturer = 'LENOVO'; Model = '21HD'; SystemSKUNumber = '' }
            $fake.Cim.Win32_ComputerSystemProduct = [pscustomobject]@{ Version = 'ThinkPad T14' }
            Invoke-Tool 'Get-SerialAndDrivers' | Should -Match 'LENOVO ThinkPad T14 \(21HD\): serial number ABC1234'
            Get-ChildItem (Join-Path $TestDrive 'kit') -Recurse -Filter '*_T1.txt' | Remove-Item
            $fake.Cim.Win32_ComputerSystem = [pscustomobject]@{ Manufacturer = 'Microsoft Corporation'; Model = 'Surface Laptop 5'; SystemSKUNumber = '' }
            $null = Invoke-Tool 'Get-SerialAndDrivers' @{ Open = $true }
            $opened.Copied | Should -Be 'Surface Laptop 5'
        }
        It 'does not send a virtual machine to a PC maker' {
            $fake.Cim.Win32_ComputerSystem = [pscustomobject]@{ Manufacturer = 'Microsoft Corporation'; Model = 'Virtual Machine'; SystemSKUNumber = '' }
            $report = Invoke-Tool 'Get-SerialAndDrivers' @{ Open = $true }
            $report | Should -Match 'This is a virtual machine'
            $report | Should -Not -Match 'support\.microsoft\.com'
            $opened.Url | Should -Be ''
        }
        It 'looks up another PC without reading this one' {
            $fake.Broken = @($fake.Cim.Keys) + 'Win32_PnPEntity'
            $report = Invoke-Tool 'Get-SerialAndDrivers' @{ SerialNumber = '5CD1234XYZ'; Manufacturer = 'hp'; Open = $true }
            $report | Should -Match 'hp: serial number 5CD1234XYZ'
            $report | Should -Not -Match 'Could not check|Latitude'
            $opened.Url | Should -Be 'https://support.hp.com/us-en/drivers'
            $opened.Copied | Should -Be '5CD1234XYZ'
        }
        It 'lists every driver page when the maker is not known' {
            Invoke-Tool 'Get-SerialAndDrivers' @{ SerialNumber = 'X1' } | Should -Match '(?s)maker is not known.+Lenovo: https'
        }
    }

    It 'runs option <option> from the menu with its ticket ID' -ForEach @(
        @{ option = 40; file = 'Test-CrashHistory' }, @{ option = 41; file = 'Test-PerformanceNow' }, @{ option = 42; file = 'Test-AudioVideoDevices' }, @{ option = 43; file = 'Test-DockAndDisplay' }
        @{ option = 44; file = 'Test-BatteryAndDrive' }, @{ option = 45; file = 'Repair-SystemFiles' }, @{ option = 46; file = 'Test-DomainTrust' }, @{ option = 47; file = 'Test-UserProfile' }, @{ option = 48; file = 'Get-SerialAndDrivers' }
    ) {
        $kit = Join-Path $TestDrive "menu$option/scripts"
        $null = New-Item $kit -ItemType Directory -Force
        Copy-Item (Join-Path $scripts 'Invoke-HelpdeskToolkit.ps1'), (Join-Path $scripts 'Common.ps1') $kit
        'param($TicketId, $Hours) $global:ToolOutput = "$TicketId"' | Set-Content (Join-Path $kit "$file.ps1")
        $global:ToolOutput = ''
        function Read-Host($Prompt) { if ($Prompt -match 'Continue') { 'Y' } else { '' } }
        function Pause {}
        & (Join-Path $kit 'Invoke-HelpdeskToolkit.ps1') -Option "$option" -TicketId INC9 6>$null
        $global:ToolOutput | Should -Be 'INC9'
    }
}
