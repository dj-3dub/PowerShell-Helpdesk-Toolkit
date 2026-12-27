Describe 'Option 49: clear junk files' {
    BeforeAll {
        $scripts = Join-Path $TestDrive 'kit/scripts'
        $null = New-Item $scripts -ItemType Directory -Force
        foreach ($file in 'Common', 'Clear-JunkFiles', 'Invoke-HelpdeskToolkit') { Copy-Item (Join-Path $PSScriptRoot "../scripts/$file.ps1") $scripts }
        # Never look at or stop real processes: these tests may run on a PC with a browser open.
        Add-Content (Join-Path $scripts 'Common.ps1') @'

function Test-HelpdeskElevated { $fake.Elevated }
function Get-CurrentAccountName { $fake.Account }
function Get-SessionDesktopUser { 'PC\user' }
function Get-CurrentSessionId { 1 }
function Stop-SessionProcess([string[]]$Name) { $fake.Stopped += $Name; $fake.Open = @($fake.Open | Where-Object { $_ -notin $Name }) }
'@
        function Get-Process($Name) { if ($fake.Open -contains $Name) { [pscustomobject]@{ ProcessName = $Name; SessionId = $fake.BrowserSession } } }
        function Get-CimInstance($ClassName, $Filter) { [pscustomobject]@{ FreeSpace = 5GB } }
        $hadRoot = Test-Path Variable:global:RepoRoot
        if ($hadRoot) { $oldRoot = $global:RepoRoot; $oldAudit = $global:AuditLogPath }
        $oldOS = $env:OS; $oldLocal = $env:LOCALAPPDATA; $oldWindows = $env:SystemRoot
        $env:OS = $null

        function New-OldFile([string]$Path, [int]$Size = 10) {
            $null = New-Item (Split-Path $Path) -ItemType Directory -Force
            [IO.File]::WriteAllBytes($Path, [byte[]]::new($Size))
            [IO.File]::SetLastWriteTime($Path, (Get-Date).AddDays(-5))
            [IO.File]::SetCreationTime($Path, (Get-Date).AddDays(-5))
            $Path
        }
        function Invoke-Cleanup($Parameters = @{}) {
            $null = & (Join-Path $scripts 'Clear-JunkFiles.ps1') -TicketId T1 @Parameters 6>&1 3>$null
            Get-Content (Get-ChildItem (Join-Path $TestDrive 'kit') -Recurse -Filter 'JunkFiles_*_T1.txt').FullName -Raw
        }
    }
    BeforeEach {
        Get-ChildItem (Join-Path $TestDrive 'kit') -Recurse -Filter '*_T1.txt' | Remove-Item
        $root = Join-Path $TestDrive ([guid]::NewGuid())
        $env:LOCALAPPDATA = Join-Path $root 'Local'; $env:SystemRoot = Join-Path $root 'Windows'
        $fake = @{ Elevated = $false; Account = 'PC\user'; Open = @(); Stopped = @(); BrowserSession = 1 }
        $temp = Join-Path $env:LOCALAPPDATA 'Temp'
        $junk = New-OldFile (Join-Path $temp 'setup/a.tmp') 2MB
        $windowsJunk = New-OldFile (Join-Path $env:SystemRoot 'Temp/w.tmp')
        $chrome = Join-Path $env:LOCALAPPDATA 'Google/Chrome/User Data/Default'
        $cache = New-OldFile (Join-Path $chrome 'Cache/Cache_Data/f_1')
    }
    AfterAll {
        $env:OS = $oldOS; $env:LOCALAPPDATA = $oldLocal; $env:SystemRoot = $oldWindows
        if ($hadRoot) { $global:RepoRoot = $oldRoot; $global:AuditLogPath = $oldAudit }
        else { Remove-Variable RepoRoot, AuditLogPath -Scope Global -ErrorAction SilentlyContinue }
        Remove-Variable JunkCall -Scope Global -ErrorAction SilentlyContinue
    }

    It 'clears old temp files, but keeps recent files and documents' {
        $locked = New-OldFile (Join-Path $temp 'readonly.log')
        (Get-Item $locked).IsReadOnly = $true
        $recent = Join-Path $temp 'new.tmp'; Set-Content $recent 'x'
        $document = New-OldFile (Join-Path $temp 'Temp1_x.zip/Budget.xlsx')
        $report = Invoke-Cleanup
        $junk | Should -Not -Exist
        $locked | Should -Not -Exist
        $temp | Should -Exist
        $recent | Should -Exist
        $document | Should -Exist
        $report | Should -Match 'Left 1 document'
        $report | Should -Match 'Left 1 temporary file'
        $report | Should -Match 'User Temp folder: 2[.,]0 MB'
        Get-Content $global:AuditLogPath -Raw | Should -Match 'Cleared User Temp folder'
    }
    It 'deletes nothing in a preview, even with a browser open' {
        $fake.Open = @('chrome'); $fake.Elevated = $true
        $report = Invoke-Cleanup @{ WhatIf = $true; CloseBrowsers = $true }
        $report | Should -Match 'About 2[.,]0 MB could be cleared. Nothing was deleted'
        $report | Should -Match 'Chrome cache: .+ 1 file'
        $junk, $cache, $windowsJunk | ForEach-Object { $_ | Should -Exist }
        $fake.Stopped.Count | Should -Be 0
    }
    It 'clears only cache folders in browser profiles' {
        $keep = @((New-OldFile (Join-Path $chrome 'Login Data')), (New-OldFile (Join-Path $chrome 'Bookmarks')), (New-OldFile (Join-Path $env:LOCALAPPDATA 'Microsoft/Windows/INetCache/Content.Outlook/A1/Contract.docx')))
        $firefox = New-OldFile (Join-Path $env:LOCALAPPDATA 'Mozilla/Firefox/Profiles/ab.default/cache2/entries/1')
        $web = New-OldFile (Join-Path $env:LOCALAPPDATA 'Microsoft/Windows/INetCache/IE/X/1.js')
        $null = Invoke-Cleanup
        $cache, $firefox, $web | ForEach-Object { $_ | Should -Not -Exist }
        $keep | ForEach-Object { $_ | Should -Exist }
    }
    It 'skips an open browser unless asked to close it' {
        $fake.Open = @('chrome')
        Invoke-Cleanup | Should -Match 'Chrome is open, so its cache was not cleared'
        $cache | Should -Exist
        $fake.Stopped.Count | Should -Be 0
        Get-ChildItem (Join-Path $TestDrive 'kit') -Recurse -Filter '*_T1.txt' | Remove-Item
        $null = Invoke-Cleanup @{ CloseBrowsers = $true }
        $fake.Stopped | Should -Be 'chrome'
        $cache | Should -Not -Exist
    }
    It 'never closes a browser when only another session has it open' {
        $fake.Open = @('chrome'); $fake.BrowserSession = 7
        $null = Invoke-Cleanup @{ CloseBrowsers = $true }
        $fake.Stopped.Count | Should -Be 0
    }
    It 'leaves user folders alone under another account, and still clears Windows Temp' {
        $fake.Account = 'PC\admin'; $fake.Elevated = $true
        Invoke-Cleanup | Should -Match 'not running as the person signed in'
        $junk, $cache | ForEach-Object { $_ | Should -Exist }
        $windowsJunk | Should -Not -Exist
    }
    It 'skips Windows Temp without elevation' {
        Invoke-Cleanup | Should -Match 'Windows Temp folder: this needs an elevated'
        $windowsJunk | Should -Exist
    }
    It 'does not follow links out of Temp' {
        $outside = New-OldFile (Join-Path $root 'Documents/old.tmp')
        $type = if ($oldOS -eq 'Windows_NT') { 'Junction' } else { 'SymbolicLink' }
        $null = New-Item (Join-Path $temp 'link') -ItemType $type -Target (Split-Path $outside)
        $null = Invoke-Cleanup
        $outside | Should -Exist
        $junk | Should -Not -Exist
    }
    It 'does not delete the toolkit when it was unzipped into Temp' {
        $kit = Join-Path $temp 'toolkit/scripts'
        $null = New-Item $kit -ItemType Directory -Force
        Copy-Item (Join-Path $scripts '*.ps1') $kit
        $own = New-OldFile (Join-Path $temp 'toolkit/gui/tools.json')
        $null = & (Join-Path $kit 'Clear-JunkFiles.ps1') 6>&1 3>$null
        $own | Should -Exist
        $junk | Should -Not -Exist
    }
    It 'maps the menu answers "<answer>" and "<close>" to <expected>' -ForEach @(
        @{ answer = 'Y'; close = ''; expected = 'INC9 False False' }, @{ answer = 'Y'; close = 'Y'; expected = 'INC9 False True' }
        @{ answer = 'P'; close = 'Y'; expected = 'INC9 True False' }, @{ answer = ''; close = 'Y'; expected = 'none' }
    ) {
        $kit = Join-Path $root 'menu/scripts'
        $null = New-Item $kit -ItemType Directory -Force
        Copy-Item (Join-Path $scripts 'Invoke-HelpdeskToolkit.ps1'), (Join-Path $scripts 'Common.ps1') $kit
        '[CmdletBinding(SupportsShouldProcess)] param($TicketId, [switch]$CloseBrowsers) $global:JunkCall = "$TicketId $([bool]$WhatIfPreference) $CloseBrowsers"' | Set-Content (Join-Path $kit 'Clear-JunkFiles.ps1')
        $global:JunkCall = 'none'
        function Read-Host($Prompt) { if ($Prompt -match 'Continue') { $answer } elseif ($Prompt -match 'browsers') { $close } }
        function Pause {}
        & (Join-Path $kit 'Invoke-HelpdeskToolkit.ps1') -Option '49' -TicketId INC9 6>$null 3>$null
        $global:JunkCall | Should -Be $expected
    }
}
