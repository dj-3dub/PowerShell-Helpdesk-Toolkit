<#
.SYNOPSIS
    Opens the helpdesk toolkit as a desktop window.

.DESCRIPTION
    Pick tools by ticket type, by search or one at a time, then select Run. The tools run
    in a separate PowerShell console through scripts\Invoke-HelpdeskToolkit.ps1, so prompts,
    safety checks and audit logging are the same as in the text menu.

    Tools marked Admin open in their own elevated console. Start this window from the
    affected user's normal session, not as administrator.

.EXAMPLE
    .\Start-HelpdeskWindow.ps1
#>
[CmdletBinding()]
param()

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

if ($env:OS -ne 'Windows_NT') { throw 'The desktop window needs Windows.' }
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    throw 'The desktop window needs a single-threaded PowerShell. Start it with: powershell.exe -STA -File .\Start-HelpdeskWindow.ps1'
}

Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
. (Join-Path $PSScriptRoot 'scripts\Common.ps1')
. (Join-Path $PSScriptRoot 'gui\WindowFunctions.ps1')

$menuScript = Join-Path $PSScriptRoot 'scripts\Invoke-HelpdeskToolkit.ps1'
$catalog = Get-WindowData 'tools.json'
$themes = Get-WindowData 'themes.json'
$elevated = [bool](Test-HelpdeskElevated)

[xml]$xaml = Get-Content -LiteralPath (Join-Path $PSScriptRoot 'gui\MainWindow.xaml') -Raw -Encoding UTF8
$window = [Windows.Markup.XamlReader]::Load([Xml.XmlNodeReader]::new($xaml))
$ui = @{}
foreach ($node in $xaml.SelectNodes('//*[@*[local-name()="Name"]]')) {
    $name = $node.GetAttribute('Name', 'http://schemas.microsoft.com/winfx/2006/xaml')
    if ($name) { $ui[$name] = $window.FindName($name) }
}

$state = @{ Theme = 'Dark'; Tab = 'Diagnose' }
$tiles = [ordered]@{}   # option number -> CheckBox, whose Tag is the tool
$groups = [Collections.Generic.List[object]]::new()

function Set-Theme([string]$Name) {
    foreach ($color in $themes.$Name.PSObject.Properties) {
        $brush = [Windows.Media.SolidColorBrush]::new([Windows.Media.ColorConverter]::ConvertFromString($color.Value))
        $brush.Freeze()
        $window.Resources[$color.Name] = $brush
    }
    $state.Theme = $Name
    $ui.ThemeButton.Content = if ($Name -eq 'Dark') { 'Light theme' } else { 'Dark theme' }
}

function New-Text([string]$Text, [string]$Color, [double]$Size = 13) {
    $block = [Windows.Controls.TextBlock]::new()
    $block.Text = $Text
    $block.FontSize = $Size
    $block.TextWrapping = 'Wrap'
    $block.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, $Color)
    $block
}

function New-ToolTile($Tool) {
    $content = [Windows.Controls.StackPanel]::new()
    $title = New-Text $Tool.name 'Text' 13.5
    $title.FontWeight = 'SemiBold'
    $null = $content.Children.Add($title)
    $null = $content.Children.Add((New-Text $Tool.description 'Muted' 12))
    $label = switch ($Tool.needs) { 'admin' { 'Admin' } 'user' { 'User session' } default { '' } }
    if ($label) {
        $note = New-Text $label 'Warn' 11.5
        $note.Margin = [Windows.Thickness]::new(0, 3, 0, 0)
        $null = $content.Children.Add($note)
    }

    $tile = [Windows.Controls.CheckBox]::new()
    $tile.Style = $window.FindResource('ToolTile')
    $tile.Content = $content
    $tile.Tag = $Tool
    [Windows.Automation.AutomationProperties]::SetName($tile, $Tool.name)
    [Windows.Automation.AutomationProperties]::SetHelpText($tile, "$($Tool.description) $label")
    $tile.Add_Checked({ Update-Selection })
    $tile.Add_Unchecked({ Update-Selection })
    $tile
}

function Get-SelectedTool {
    @($tiles.Values | Where-Object { $_.IsChecked } | ForEach-Object { $_.Tag })
}

function Update-Selection {
    $selected = @(Get-SelectedTool)
    $ui.RunButton.IsEnabled = $selected.Count -gt 0
    $ui.ClearButton.IsEnabled = $selected.Count -gt 0
    $ui.RunButton.Content = if ($selected.Count -gt 1) { "Run $($selected.Count) tools" } else { 'Run' }
    $ui.SelectionText.Text = if ($selected.Count) { ($selected | ForEach-Object { $_.name }) -join ', ' } else { 'Pick one or more tools' }
    $ui.SelectionText.ToolTip = $ui.SelectionText.Text
}

function Clear-Selection {
    foreach ($tile in $tiles.Values) { $tile.IsChecked = $false }
}

function Update-Reports {
    $reports = @(Get-RecentReport (Get-HelpdeskLogDirectory) $ui.SearchBox.Text.Trim())
    $ui.ReportList.ItemsSource = $reports
    $ui.NoReports.Text = if ($ui.SearchBox.Text.Trim()) { 'No reports match your search.' } else { 'No reports yet. Run a tool and its report will appear here.' }
    $ui.NoReports.Visibility = if ($reports.Count) { 'Collapsed' } else { 'Visible' }
    $ui.ReportList.Visibility = if ($reports.Count) { 'Visible' } else { 'Collapsed' }
}

function Update-View {
    $search = $ui.SearchBox.Text.Trim()
    $reportsOpen = $state.Tab -eq 'Reports'
    $ui.ReportsPage.Visibility = if ($reportsOpen) { 'Visible' } else { 'Collapsed' }
    $ui.ToolScroller.Visibility = if ($reportsOpen) { 'Collapsed' } else { 'Visible' }
    $ui.PresetRow.Visibility = if ($state.Tab -eq 'Diagnose' -and -not $search) { 'Visible' } else { 'Collapsed' }
    if ($reportsOpen) { Update-Reports; return }

    # A search covers every tab, so nobody has to know where a tool lives.
    $columns = @($ui.Column0, $ui.Column1, $ui.Column2)
    $heights = @(0, 0, 0)
    foreach ($column in $columns) { $column.Children.Clear() }
    foreach ($group in $groups) {
        $shown = 0
        foreach ($tile in $group.Tiles) {
            $match = if ($search) { Test-ToolMatch $tile.Tag $search } else { $group.Tab -eq $state.Tab }
            $tile.Visibility = if ($match) { 'Visible' } else { 'Collapsed' }
            if ($match) { $shown++ }
        }
        if (-not $shown) { continue }
        $group.Heading.Text = if ($search) { "$($group.Name) - $($group.Tab)" } else { $group.Name }
        $target = 0
        foreach ($i in 1, 2) { if ($heights[$i] -lt $heights[$target]) { $target = $i } }
        $null = $columns[$target].Children.Add($group.Panel)
        $heights[$target] += $shown + 1
    }
    $empty = ($heights | Measure-Object -Sum).Sum -eq 0
    $ui.NoMatches.Text = "No tools match '$search'."
    $ui.NoMatches.Visibility = if ($empty) { 'Visible' } else { 'Collapsed' }
}

function Show-Message([string]$Text, [string]$Buttons = 'OK', [string]$Icon = 'Information', [string]$Default = 'None') {
    [Windows.MessageBox]::Show($window, $Text, 'Helpdesk Toolkit', $Buttons, $Icon, $Default)
}

function Start-SelectedTool {
    $selected = @(Get-SelectedTool)
    if (-not $selected.Count) { return }
    $ticket = $ui.TicketBox.Text.Trim()

    try {
        # Build every command before asking or starting anything, so a bad ticket ID stops all of them.
        $runs = @(Get-RunPlan $selected $elevated | ForEach-Object {
            [pscustomobject]@{ Elevate = $_.Elevate; Arguments = Get-LaunchArgument $menuScript $_.Tools $ticket }
        })
        $warning = Get-RunWarning $selected $elevated
        if ($warning -and (Show-Message "$warning`n`nContinue?" 'YesNo' 'Warning' 'No') -ne 'Yes') { return }

        $engine = if ($PSVersionTable.PSVersion.Major -ge 6) { Join-Path $PSHOME 'pwsh.exe' } else { Join-Path $PSHOME 'powershell.exe' }
        foreach ($run in $runs) {
            $start = @{ FilePath = $engine; ArgumentList = $run.Arguments }
            if ($run.Elevate) { $start.Verb = 'RunAs' }
            Start-Process @start
        }
        Clear-Selection
        $ui.SelectionText.Text = 'Started. Answer any questions in the PowerShell window.'
    } catch {
        $null = Show-Message "Could not start the tools. $($_.Exception.Message)" 'OK' 'Error'
    }
}

function Open-Item([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path)) {
        $null = Show-Message 'Nothing has been saved there yet.'
        return
    }
    try { Invoke-Item -LiteralPath $Path }
    catch { $null = Show-Message "Could not open it. $($_.Exception.Message)" 'OK' 'Error' }
}

function Open-SelectedReport {
    if ($ui.ReportList.SelectedItem) { Open-Item $ui.ReportList.SelectedItem.Path }
}

# --- Build the tool list ---
foreach ($tab in 'Diagnose', 'Repair', 'Accounts') {
    foreach ($category in $catalog.categories) {
        $tools = @($catalog.tools | Where-Object { $_.tab -eq $tab -and $_.category -eq $category.name })
        if (-not $tools.Count) { continue }
        $panel = [Windows.Controls.StackPanel]::new()
        $panel.Margin = [Windows.Thickness]::new(0, 6, 0, 10)
        $heading = New-Text $category.name $category.accent 15
        $heading.FontWeight = 'SemiBold'
        $heading.Margin = [Windows.Thickness]::new(2, 0, 0, 8)
        $null = $panel.Children.Add($heading)
        $groupTiles = foreach ($tool in $tools) {
            $tile = New-ToolTile $tool
            $tiles["$($tool.option)"] = $tile
            $null = $panel.Children.Add($tile)
            $tile
        }
        $groups.Add([pscustomobject]@{ Tab = $tab; Name = $category.name; Panel = $panel; Heading = $heading; Tiles = @($groupTiles) })
    }
}

foreach ($preset in $catalog.presets) {
    $button = [Windows.Controls.Button]::new()
    $button.Style = $window.FindResource('PlainButton')
    $button.Content = $preset.name
    $button.Tag = $preset.options
    $button.Margin = [Windows.Thickness]::new(0, 0, 8, 6)
    $button.Add_Click({
        Clear-Selection
        foreach ($option in $this.Tag) { $tiles["$option"].IsChecked = $true }
    })
    $null = $ui.PresetPanel.Children.Add($button)
}

# --- Events ---
foreach ($tab in 'Diagnose', 'Repair', 'Accounts', 'Reports') {
    $ui["${tab}Tab"].Tag = $tab
    $ui["${tab}Tab"].Add_Checked({
        $state.Tab = $this.Tag
        $ui.SearchBox.Text = ''
        Update-View
    })
}
$ui.SearchBox.Add_TextChanged({ Update-View })
$ui.ThemeButton.Add_Click({ if ($state.Theme -eq 'Dark') { Set-Theme 'Light' } else { Set-Theme 'Dark' } })
$ui.RunButton.Add_Click({ Start-SelectedTool })
$ui.ClearButton.Add_Click({ Clear-Selection })
$ui.RefreshButton.Add_Click({ Update-Reports })
$ui.OpenFolderButton.Add_Click({ Open-Item (Get-HelpdeskLogDirectory) })
$ui.OpenAuditButton.Add_Click({ Open-Item $global:AuditLogPath })
$ui.OpenReportButton.Add_Click({ Open-SelectedReport })
$ui.ReportList.Add_SelectionChanged({ $ui.OpenReportButton.IsEnabled = $null -ne $ui.ReportList.SelectedItem })
$ui.ReportList.Add_MouseDoubleClick({ Open-SelectedReport })

$ui.MinimizeButton.Add_Click({ $window.WindowState = 'Minimized' })
$ui.MaximizeButton.Add_Click({ $window.WindowState = if ($window.WindowState -eq 'Maximized') { 'Normal' } else { 'Maximized' } })
$ui.CloseButton.Add_Click({ $window.Close() })
$window.Add_StateChanged({
    # A maximized window with custom chrome extends past the screen edge by its resize border.
    $edge = if ($window.WindowState -eq 'Maximized') { 7 } else { 0 }
    $ui.Root.Margin = [Windows.Thickness]::new($edge)
})
$window.Add_PreviewKeyDown({
    param($source, $key)
    if ($key.Key -eq 'F' -and [Windows.Input.Keyboard]::Modifiers -eq 'Control') {
        $null = $ui.SearchBox.Focus()
        $ui.SearchBox.SelectAll()
        $key.Handled = $true
    } elseif ($key.Key -eq 'Escape' -and $ui.SearchBox.Text) {
        $ui.SearchBox.Text = ''
        $key.Handled = $true
    }
})

$account = Get-CurrentAccountName
$ui.SessionText.Text = if ($elevated) { "Running as $account (administrator)" } else { "Running as $account. Tools marked Admin will ask for permission." }
Set-Theme 'Dark'
Update-Selection
Update-View
$null = $window.ShowDialog()
