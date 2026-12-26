Describe 'Desktop window' {
    BeforeAll {
        $repo = Split-Path $PSScriptRoot -Parent
        . (Join-Path $repo 'gui/WindowFunctions.ps1')
        $catalog = Get-WindowData 'tools.json'
        $themes = Get-WindowData 'themes.json'
        $menu = Get-Content (Join-Path $repo 'scripts/Invoke-HelpdeskToolkit.ps1') -Raw
        [xml]$xaml = Get-Content (Join-Path $repo 'gui/MainWindow.xaml') -Raw
        function Get-CatalogTool([int[]]$Option) { @($catalog.tools | Where-Object { $_.option -in $Option }) }
    }

    It 'offers every menu option except the log viewers, which the Reports tab replaces' {
        $all = [regex]::Matches($menu, "(?m)^    '(\d+)' = 'Invoke-(\w+)'") | Where-Object { $_.Groups[2].Value -notlike 'View*' }
        $expected = $all | ForEach-Object { [int]$_.Groups[1].Value } | Sort-Object
        ($catalog.tools.option | Sort-Object) -join ',' | Should -Be ($expected -join ',')
    }
    It 'uses known tabs, categories and permission labels' {
        foreach ($tool in $catalog.tools) {
            $tool.tab | Should -BeIn 'Diagnose', 'Repair', 'Accounts'
            $tool.category | Should -BeIn $catalog.categories.name
            $tool.needs | Should -BeIn '', 'admin', 'user'
        }
    }
    It 'says what changes for every repair, and keeps repairs out of the presets' {
        $catalog.tools | Where-Object { $_.tab -eq 'Repair' -and -not $_.changes } | Should -BeNullOrEmpty
        foreach ($tool in Get-CatalogTool $catalog.presets.options) { $tool.tab | Should -Be 'Diagnose' }
    }
    It 'defines every color in both themes' {
        $used = [regex]::Matches($xaml.OuterXml, 'DynamicResource (\w+)') | ForEach-Object { $_.Groups[1].Value }
        foreach ($name in @($used) + $catalog.categories.accent | Sort-Object -Unique) {
            $themes.Dark.PSObject.Properties.Name | Should -Contain $name
            $themes.Light.PSObject.Properties.Name | Should -Contain $name
        }
    }
    It 'names every control the window script uses' {
        $script = Get-Content (Join-Path $repo 'Start-HelpdeskWindow.ps1') -Raw
        foreach ($name in [regex]::Matches($script, '\$ui\.(\w+)') | ForEach-Object { $_.Groups[1].Value } | Sort-Object -Unique) {
            $xaml.OuterXml | Should -Match "x:Name=`"$name`""
        }
    }
    It 'elevates only the tools that need it' {
        $plan = @(Get-RunPlan (Get-CatalogTool 5, 14, 2) $false)
        $plan.Count | Should -Be 2
        ($plan | Where-Object Elevate).Tools.option | Should -Be 5
        @(Get-RunPlan (Get-CatalogTool 5, 14) $true).Count | Should -Be 1
    }
    It 'asks before changes and stays quiet for diagnostics' {
        Get-RunWarning (Get-CatalogTool 14, 39) $false | Should -BeNullOrEmpty
        Get-RunWarning (Get-CatalogTool 1) $false | Should -Match 'waiting print job'
        Get-RunWarning (Get-CatalogTool 33) $true | Should -Match 'administrator'
    }
    It 'builds the launch command and rejects unsafe ticket IDs' {
        Get-LaunchArgument 'C:\My Tools\menu.ps1' (Get-CatalogTool 14, 39) 'INC-1' |
            Should -Be '-NoProfile -ExecutionPolicy RemoteSigned -File "C:\My Tools\menu.ps1" -Option "14,39" -TicketId "INC-1"'
        { Get-LaunchArgument 'x' (Get-CatalogTool 14) 'INC1" -Option "20' } | Should -Throw '*ticket ID*'
    }
    It 'finds tools by words in any order' {
        Test-ToolMatch (Get-CatalogTool 3)[0] 'profile OUTLOOK' | Should -BeTrue
        Test-ToolMatch (Get-CatalogTool 3)[0] 'outlook printer' | Should -BeFalse
    }

    Context 'Running options without the menu' {
        BeforeAll {
            $scripts = Join-Path $TestDrive 'kit/scripts'
            New-Item $scripts -ItemType Directory -Force | Out-Null
            Copy-Item (Join-Path $repo 'scripts/Invoke-HelpdeskToolkit.ps1') $scripts
            Copy-Item (Join-Path $repo 'scripts/Common.ps1') $scripts
            foreach ($name in 'Test-CDriveSpace', 'Test-UserSignInHealth') {
                'param($TicketId, $Identity) $global:WindowCalls += "{0}:{1}" -f $MyInvocation.MyCommand.Name, $TicketId' | Set-Content (Join-Path $scripts "$name.ps1")
            }
            $hadRoot = Test-Path Variable:global:RepoRoot
            if ($hadRoot) { $oldRoot = $global:RepoRoot; $oldAudit = $global:AuditLogPath }
            $oldOS = $env:OS; $env:OS = $null
            function Pause {}
        }
        AfterAll {
            $env:OS = $oldOS
            if ($hadRoot) { $global:RepoRoot = $oldRoot; $global:AuditLogPath = $oldAudit }
            else { Remove-Variable RepoRoot, AuditLogPath -Scope Global -ErrorAction SilentlyContinue }
            Remove-Variable WindowCalls -Scope Global -ErrorAction SilentlyContinue
        }
        It 'runs them in order with one ticket ID, audits each, then stops' {
            $global:WindowCalls = @()
            function Read-Host($Prompt) { if ($Prompt -match 'Ticket') { throw 'Asked for the ticket again' }; 'jdoe' }
            & (Join-Path $scripts 'Invoke-HelpdeskToolkit.ps1') -Option '39,18' -TicketId INC7 6>$null 4>$null
            $global:WindowCalls -join ' ' | Should -Be 'Test-CDriveSpace.ps1:INC7 Test-UserSignInHealth.ps1:INC7'
            $audit = Get-Content $global:AuditLogPath -Raw
            $audit | Should -Match 'Menu option 39 returned normally'
            $audit | Should -Match 'Menu option 18 returned normally'
        }
        It 'rejects an unknown option before running anything' {
            $global:WindowCalls = @()
            { & (Join-Path $scripts 'Invoke-HelpdeskToolkit.ps1') -Option '39,77' 6>$null } | Should -Throw '*77*'
            $global:WindowCalls.Count | Should -Be 0
        }
    }
}
