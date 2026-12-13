Describe 'Helpdesk diagnostics and auditing' {
    BeforeAll {
        $source = Join-Path $PSScriptRoot '../scripts'
        $root = Join-Path $TestDrive 'toolkit'
        $scripts = Join-Path $root 'scripts'
        Copy-Item $source $scripts -Recurse
        # The network repair requires elevation, which cannot be granted on the test host.
        Add-Content (Join-Path $scripts 'Common.ps1') "`nfunction Test-HelpdeskElevated { `$true }"
        $logs = Join-Path $root 'out/HelpdeskLogs'
        $audit = Join-Path $logs 'audit.log'
        $savedGlobals = @{}
        foreach ($name in 'RepoRoot','AuditLogPath','LASTEXITCODE') {
            $var = Get-Variable $name -Scope Global -ErrorAction SilentlyContinue
            if ($var) { $savedGlobals[$name] = $var.Value }
        }
        $savedOS = $env:OS
        $env:OS = 'Test' # Never register an event source on the test host.
    }
    AfterAll {
        $env:OS = $savedOS
        foreach ($name in 'RepoRoot','AuditLogPath','LASTEXITCODE') {
            if ($savedGlobals.ContainsKey($name)) { Set-Variable $name $savedGlobals[$name] -Scope Global }
            else { Remove-Variable $name -Scope Global -ErrorAction SilentlyContinue }
        }
    }

    It 'accepts mailbox and SMB diagnostics as PowerShell 5.1 syntax' {
        foreach ($name in 'Test-MailboxCapacityAndRetention','Test-FileShareAndMappedDrives') {
            $path = Join-Path $scripts "$name.ps1"
            $errors = $null
            $null = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$errors)
            $errors | Should -BeNullOrEmpty
            if ($PSVersionTable.PSVersion.Major -gt 5) {
                $settings = @{
                    IncludeRules = @('PSUseCompatibleSyntax')
                    Rules = @{ PSUseCompatibleSyntax = @{ Enable = $true; TargetVersions = @('5.1') } }
                }
                Invoke-ScriptAnalyzer -Path $path -Settings $settings | Should -BeNullOrEmpty
            }
        }
    }

    It 'stops at failing network command <step> and records its exit code' -ForEach @(
        @{ step = 'ipconfig /flushdns'; count = 1 }
        @{ step = 'netsh winsock reset'; count = 2 }
        @{ step = 'netsh int ip reset'; count = 3 }
    ) {
        $calls = [Collections.Generic.List[string]]::new()
        $failingCommand = $step
        function Record-Step($command) {
            $calls.Add($command)
            $global:LASTEXITCODE = if ($command -eq $failingCommand) { 7 } else { 0 }
        }
        function ipconfig { Record-Step "ipconfig $args" }
        function netsh { Record-Step "netsh $args" }
        { & (Join-Path $scripts 'Repair-NetworkStack.ps1') 2>$null } | Should -Throw "*$step failed with exit code 7*"
        $calls.Count | Should -Be $count
        Get-Content $audit -Tail 1 | Should -Match ([regex]::Escape("$step failed with exit code 7"))
        Get-Content $audit -Tail 1 | Should -Match '\[ERROR\]'
    }

    It 'finishes with a warning when <step> reports a failure' -ForEach @(
        @{ step = 'ipconfig /release' }
        @{ step = 'ipconfig /renew' }
    ) {
        # Either command fails when any one adapter does, so the repair carries on and renews.
        $calls = [Collections.Generic.List[string]]::new()
        $failingCommand = $step
        function Record-Step($command) {
            $calls.Add($command)
            $global:LASTEXITCODE = if ($command -eq $failingCommand) { 7 } else { 0 }
        }
        function ipconfig { Record-Step "ipconfig $args" }
        function netsh { Record-Step "netsh $args" }
        & (Join-Path $scripts 'Repair-NetworkStack.ps1') 3>$null
        $calls.Count | Should -Be 5
        Get-Content $audit -Tail 1 | Should -Match ([regex]::Escape("$step exited with code 7"))
        Get-Content $audit -Tail 1 | Should -Match '\[WARNING\]'
    }

    It 'audits success after all network commands return zero' {
        function ipconfig { $global:LASTEXITCODE = 0 }
        function netsh { $global:LASTEXITCODE = 0 }
        & (Join-Path $scripts 'Repair-NetworkStack.ps1')
        Get-Content $audit -Tail 1 | Should -Match 'Successfully repaired'
    }

    It 'warns when the audit file cannot be written' {
        . (Join-Path $scripts 'Common.ps1')
        $global:AuditLogPath = $TestDrive
        $warnings = Write-AuditLog -Severity INFO -Action Test -Message fixture 3>&1
        "$warnings" | Should -Match 'Could not write audit file'
    }

    It 'finds a new proxy report in the viewer and audits normal, cancelled and failed menu actions' {
        $answers = [Collections.Generic.Queue[string]]::new()
        foreach ($answer in '16','fixture','N','17','1','3','N','1','Q') { $answers.Enqueue($answer) }
        function Read-Host { $answers.Dequeue() }
        function Clear-Host {}
        function Pause {}
        function netsh { 'Direct access (no proxy server)' }
        function Test-Path($Path) {
            if ($Path -like 'HKCU:*') { return $false }
            Microsoft.PowerShell.Management\Test-Path -Path $Path
        }
        Mock Invoke-WebRequest { [pscustomobject]@{ StatusCode = 200 } }
        Mock Start-Process {}
        Set-Content (Join-Path $scripts 'Reset-PrinterSubsystem.ps1') 'throw "fixture failure"'
        & (Join-Path $scripts 'Invoke-HelpdeskToolkit.ps1') 2>$null
        $answers.Count | Should -Be 0
        $report = Get-ChildItem $logs -Filter 'ProxyDiag_*fixture.txt'
        $report | Should -Not -BeNullOrEmpty
        Should -Invoke Start-Process -Times 1 -ParameterFilter { $ArgumentList -eq $report.FullName }
        $entries = Get-Content $audit -Raw
        $entries | Should -Match 'Started menu option 16'
        $entries | Should -Match 'Menu option 16 returned normally'
        $entries | Should -Match 'Menu option 3 cancelled'
        $entries | Should -Match 'Menu option 1 failed.*fixture failure'
    }

    It 'skips the recovery-key prompt when option 11 runs without a CSV export' {
        $choices = [Collections.Generic.Queue[string]]::new()
        $choices.Enqueue('11')
        $choices.Enqueue('Q')
        $prompts = [Collections.Generic.List[string]]::new()
        function Read-Host($Prompt) {
            $prompts.Add($Prompt)
            if ($Prompt -eq 'Select an option') { return $choices.Dequeue() }
            return 'N'
        }
        function Clear-Host {}
        function Pause {}
        function Get-Tpm {}
        function Get-BitLockerVolume {}
        & (Join-Path $scripts 'Invoke-HelpdeskToolkit.ps1')
        $prompts | Should -Be @('Select an option','Export BitLocker report to CSV? (Y/N, default Y)','Select an option')
        Get-Content $audit -Tail 1 | Should -Match 'Menu option 11 returned normally'
    }

    It 'places the helpdesk bundle in the <destination> output directory' -ForEach @(
        @{ destination = 'default' }
        @{ destination = 'custom' }
        @{ destination = 'denied' }
        @{ destination = 'empty' }
    ) {
        function systeminfo { 'fixture' }
        function ipconfig { 'fixture' }
        function ping { 'fixture' }
        $queries = [Collections.Generic.List[hashtable]]::new()
        function Get-WinEvent {
            [CmdletBinding()] param($FilterHashtable)
            $queries.Add($FilterHashtable)
            if ($FilterHashtable.LogName -eq 'Application') {
                if ($destination -eq 'denied') { throw 'channel access denied' }
                if ($destination -eq 'empty') { Write-Error 'No matching events' -ErrorId 'NoMatchingEventsFound' }
            }
            [pscustomobject]@{ LogName = $FilterHashtable.LogName; Id = 123 }
        }
        function Get-ItemProperty {}
        $originalAppData = $env:APPDATA
        $env:APPDATA = $TestDrive
        try {
            $options = @{}
            $expected = $logs
            if ($destination -eq 'custom') {
                $expected = Join-Path $TestDrive 'ticket'
                $options.OutputRoot = $expected
            }
            $before = (Get-Date).AddHours(-2)
            $messages = & (Join-Path $scripts 'Collect-HelpdeskLogs.ps1') @options -Hours 2 -TicketId $destination 3>&1
            $queries.LogName | Should -Be @('System','Application')
            foreach ($query in $queries) {
                ($query.StartTime -ge $before -and $query.StartTime -le (Get-Date).AddHours(-2)) | Should -BeTrue
            }
            $zip = Get-ChildItem $expected -Filter "HelpdeskLogs_${destination}_*.zip"
            $unpacked = Join-Path $TestDrive "unpacked-$destination"
            Expand-Archive -LiteralPath $zip.FullName -DestinationPath $unpacked
            (Import-Clixml (Join-Path $unpacked 'system/SystemEvents.xml')).LogName | Should -Be 'System'
            $application = Join-Path $unpacked 'system/ApplicationEvents.xml'
            $errorsFile = Join-Path $unpacked 'CollectionErrors.txt'
            if ($destination -eq 'denied') {
                $zip.Name | Should -BeLike '*-partial.zip'
                Get-Content $errorsFile -Raw | Should -Match 'Application.*channel access denied'
                "$messages" | Should -Match 'Partial helpdesk bundle saved'
                Test-Path $application | Should -BeFalse
            } else {
                $zip.Name | Should -Not -BeLike '*-partial.zip'
                Test-Path $errorsFile | Should -BeFalse
                if ($destination -eq 'empty') { Import-Clixml $application | Should -BeNullOrEmpty }
                else { (Import-Clixml $application).LogName | Should -Be 'Application' }
            }
        } finally {
            $env:APPDATA = $originalAppData
        }
    }

    It 'uses the primary SMTP address when mailbox UPN is null' {
        function Get-EXOMailbox {
            [pscustomobject]@{UserPrincipalName=$null; PrimarySmtpAddress='fixture@example.test'
                DisplayName='Fixture'; ProhibitSendQuota='Unlimited'; IssueWarningQuota='Unlimited'
                RetentionPolicy='fixture'; ArchiveStatus='Active'}
        }
        function Get-EXOMailboxStatistics($Identity) { $lookups.Add($Identity) }
        function Get-RetentionPolicy { throw 'fixture' }
        $lookups = [Collections.Generic.List[string]]::new()
        $result = & (Join-Path $scripts 'Test-MailboxCapacityAndRetention.ps1') -Identity fixture
        $result.DisplayName | Should -Be 'Fixture'
        $lookups[0] | Should -Be 'fixture@example.test'
    }

    It 'probes discovered SMB and explicit printer targets without opening sockets' {
        function Get-NetAdapter {}
        function Get-NetIPConfiguration {}
        function Get-NetRoute {}
        function Get-SmbMapping {
            [pscustomobject]@{RemotePath='\\files.example.test\share'; LocalPath='Z:'; UserName='fixture'; Status='OK'}
        }
        function Resolve-DnsName { [pscustomobject]@{ IPAddress = '192.0.2.1' } }
        function Test-Connection { $true }
        function Get-PrinterPort {}
        function Get-Printer {}
        function Get-PrinterDriver {}
        function Get-Service {}
        function Get-PrintJob {}
        function Get-WinEvent {}
        function wevtutil {}
        function cmd {}
        $probes = [Collections.Generic.List[string]]::new()
        $signal = [Threading.ManualResetEvent]::new($true)
        Mock New-Object {
            $client = [pscustomobject]@{}
            $client | Add-Member ScriptMethod BeginConnect {
                param($name,$port)
                $probes.Add("$name/$port")
                if ($port -eq 445) { return [pscustomobject]@{ AsyncWaitHandle = $signal } }
                throw 'simulated refused connection'
            }
            $client | Add-Member ScriptMethod EndConnect {}
            $client | Add-Member ScriptMethod Close {}
            $client
        } -ParameterFilter { $TypeName -eq 'System.Net.Sockets.TcpClient' }
        try {
            & (Join-Path $scripts 'Test-FileShareAndMappedDrives.ps1')
            & (Join-Path $scripts 'Test-PrintDiagnostics.ps1') -TestTargets printer.example.test
        } finally {
            $signal.Dispose()
        }
        $smbReport = Get-Content (Join-Path $logs 'FileShareDiag_*.txt') -Raw
        $smbReport | Should -Match 'TCP 445 \(SMB\): True'
        $smbReport | Should -Match 'TCP 135 \(RPC\): False'
        $smbReport | Should -Match 'Ping: True'
        ($probes -join ',') | Should -Be 'files.example.test/445,files.example.test/135,printer.example.test/9100,printer.example.test/515,printer.example.test/631,printer.example.test/445'
    }
}
