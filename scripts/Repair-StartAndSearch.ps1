<#
.SYNOPSIS
    Checks the Start menu, taskbar and Windows Search, and can restart them.
.DESCRIPTION
    Without -Repair this is read-only. Run it in the affected user's own session: the Start menu
    and its app packages belong to the user.

    -Repair Explorer restarts Explorer, the taskbar and the Start menu in this session. Open File
    Explorer windows close, and file copies in progress stop.
    -Repair Search restarts the Windows Search service. Needs an elevated PowerShell.
    -Repair Rebuild opens Indexing Options, where Advanced > Rebuild is Microsoft's own way to
    rebuild the index. It keeps the user's chosen locations, which the usual registry edit resets.
.EXAMPLE
    .\Repair-StartAndSearch.ps1 -TicketId INC123
.EXAMPLE
    .\Repair-StartAndSearch.ps1 -TicketId INC123 -Repair Explorer
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [ValidatePattern('\A[A-Za-z0-9_-]{1,64}\z')][string]$TicketId,
    [ValidateRange(1, 8760)][int]$Hours = 168,
    [ValidateSet('Explorer', 'Search', 'Rebuild')][string]$Repair
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Common.ps1')

$findings = [Collections.Generic.List[string]]::new()
$skipped = [Collections.Generic.List[string]]::new()
$details = [Collections.Generic.List[string]]::new()
$action = 'RepairStartAndSearch'

function Get-SessionProcess([string[]]$Name) {
    $session = Get-CurrentSessionId
    @(Get-Process -Name $Name -ErrorAction SilentlyContinue | Where-Object { $_.SessionId -eq $session })
}

function Restart-Explorer {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param()
    Assert-SessionUserContext -Operation 'Restarting Explorer'
    if (-not $PSCmdlet.ShouldProcess('Explorer, the taskbar and the Start menu', 'Restart')) { $findings.Add('Nothing was changed.'); return }
    $old = @(Get-SessionProcess 'explorer' | ForEach-Object { $_.Id })
    Stop-SessionProcess -Name StartMenuExperienceHost, ShellExperienceHost, SearchHost, SearchApp
    Stop-SessionProcess -Name explorer
    # Windows normally starts Explorer again by itself. Starting a second one would only open a window.
    $new = @()
    foreach ($attempt in 1..20) {
        Start-Sleep -Seconds 1
        $new = @(Get-SessionProcess 'explorer' | Where-Object { $_.Id -notin $old })
        if ($new.Count) { break }
        if ($attempt -eq 10) { Start-Process -FilePath 'explorer.exe' }
    }
    if (-not $new.Count) { throw 'Explorer did not start again. Press Ctrl+Shift+Esc, choose Run new task, and enter explorer.exe.' }
    $findings.Add('Explorer, the taskbar and the Start menu were restarted. Ask the user to try them again.')
    Write-AuditLog -Severity INFO -Action $action -Message 'Restarted Explorer and the Start menu in the current session.'
}

function Restart-WindowsSearch {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param()
    if (-not (Test-HelpdeskElevated)) { throw 'Restarting Windows Search needs an elevated PowerShell. Open PowerShell as administrator and try again.' }
    $service = Get-CimInstance -ClassName Win32_Service -Filter "Name='WSearch'" -ErrorAction Stop
    if (-not $service) { throw 'The Windows Search service is not installed.' }
    if ($service.StartMode -eq 'Disabled') { throw 'The Windows Search service is disabled, possibly on purpose. Check with whoever manages this PC before enabling it.' }
    if (-not $PSCmdlet.ShouldProcess('Windows Search service', 'Restart')) { $findings.Add('Nothing was changed.'); return }
    Restart-Service -Name WSearch -Force -ErrorAction Stop
    $findings.Add('The Windows Search service was restarted. Results can be incomplete while it catches up.')
    Write-AuditLog -Severity INFO -Action $action -Message 'Restarted the Windows Search service.'
}

function Open-IndexingOption {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param()
    if (-not $PSCmdlet.ShouldProcess('Indexing Options', 'Open')) { $findings.Add('Nothing was changed.'); return }
    Start-Process -FilePath 'control.exe' -ArgumentList 'srchadmin.dll'
    $findings.Add('Indexing Options was opened. To rebuild the index, choose Advanced, then Rebuild. Nothing changes until you do.')
    $findings.Add('A rebuild can take up to 24 hours. Until it finishes, Windows and Outlook searches can miss items. Keep the PC on and plugged in.')
    Write-AuditLog -Severity INFO -Action $action -Message 'Opened Indexing Options for an index rebuild. The toolkit cannot see whether it was started.'
}

try {
    if ($Repair) {
        switch ($Repair) { 'Explorer' { Restart-Explorer } 'Search' { Restart-WindowsSearch } 'Rebuild' { Open-IndexingOption } }
        return
    }

    $running = Get-CurrentAccountName
    $desktop = Get-SessionDesktopUser
    $isDesktopUser = [bool]$running -and $running -eq $desktop
    $build = 0
    $server = $false
    try {
        $os = Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop
        $build = [int]$os.BuildNumber
        $server = $os.ProductType -ne 1
        $details.Add("Windows: $($os.Caption), build $build")
    } catch { $skipped.Add("Windows version: $($_.Exception.Message)") }

    # --- Services ---
    $details.Add('')
    $details.Add('Services')
    foreach ($item in @(@{ Name = 'WSearch'; Label = 'Windows Search' }, @{ Name = 'BrokerInfrastructure'; Label = 'Background Tasks Infrastructure' })) {
        try {
            $service = Get-CimInstance -ClassName Win32_Service -Filter "Name='$($item.Name)'" -ErrorAction Stop
            $details.Add("  $($item.Label): $(if ($service) { "$($service.State), start type $($service.StartMode)" } else { 'not installed' })")
            if ($service -and $service.State -eq 'Running') { continue }
            if ($item.Name -ne 'WSearch') { $findings.Add("The $($item.Label) service is not running. The Start menu needs it. Restart the PC, then check for damaged system files with option 45.") }
            elseif ($server) { $details.Add('    Windows Server leaves search indexing off by default') }
            elseif (-not $service) { $findings.Add('The Windows Search service is not installed, so searches are slow or incomplete.') }
            elseif ($service.StartMode -eq 'Disabled') { $findings.Add('The Windows Search service is disabled. "PC cleaner" and antivirus apps sometimes do this, or it may be on purpose.') }
            else { $findings.Add('The Windows Search service is not running. It starts a few minutes after Windows does. If the PC has been on for longer, restart the service.') }
        } catch { $skipped.Add("$($item.Label) service: $($_.Exception.Message)") }
    }

    # --- Running parts of the desktop ---
    $details.Add('')
    $details.Add('Running in this session')
    try {
        foreach ($item in @(@{ Name = 'explorer'; Label = 'Explorer and taskbar' }, @{ Name = 'StartMenuExperienceHost'; Label = 'Start menu' }, @{ Name = @('SearchHost', 'SearchApp'); Label = 'Search box' })) {
            $found = @(Get-SessionProcess $item.Name).Count -gt 0
            $details.Add("  $($item.Label): $(if ($found) { 'yes' } else { 'no' })")
            if (-not $found -and $item.Name -eq 'explorer') { $findings.Add('Explorer is not running in this session, so there is no taskbar. Press Ctrl+Shift+Esc, choose Run new task, and enter explorer.exe.') }
        }
    } catch { $skipped.Add("Running desktop processes: $($_.Exception.Message)") }

    # --- App packages, for this user only ---
    if (-not $isDesktopUser) {
        $skipped.Add("Start menu packages: they belong to the signed-in user$(if ($desktop) { " ($desktop)" }). Run this in that user's own PowerShell session.")
    } else {
        try {
            $packages = @(
                if ($build -ge 18362) { @{ Name = 'Microsoft.Windows.StartMenuExperienceHost'; Label = 'Start menu'; Expected = $true } }
                @{ Name = 'Microsoft.Windows.ShellExperienceHost'; Label = 'Windows shell'; Expected = $build -gt 0 -and $build -lt 18362 }
                if ($build -ge 22000) { @{ Name = 'MicrosoftWindows.Client.CBS'; Label = 'Windows 11 search and taskbar features'; Expected = -not $server } }
                elseif ($build -ge 18362) { @{ Name = 'Microsoft.Windows.Search'; Label = 'Search box'; Expected = -not $server } }
            )
            $rows = @(foreach ($item in $packages) {
                $package = @(Get-AppxPackage -Name $item.Name -ErrorAction Stop) | Select-Object -First 1
                $status = if ($package) { "$($package.Status)" } else { 'not registered for this user' }
                "  $($item.Label): $status$(if ($package) { ", version $($package.Version)" })"
                if ($package -and $status -ne 'Ok') { $findings.Add("The app package for $($item.Label) is damaged ($status). Run option 45 to repair Windows system files, then restart.") }
                elseif (-not $package -and $item.Expected) { $findings.Add("The app package for $($item.Label) is not registered for this user. Restart the PC first. If that doesn't help, follow Microsoft's Start menu guide, linked in the README.") }
            })
            $details.Add('')
            $details.Add('App packages for this user')
            foreach ($row in $rows) { $details.Add($row) }
        } catch { $skipped.Add("Start menu packages: $($_.Exception.Message)") }
    }

    # --- Apps that replace the Start menu or taskbar often break after a Windows update ---
    try {
        $roots = @('HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall')
        if ($isDesktopUser) { $roots += 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall' }
        $tweaks = @(foreach ($root in $roots) {
            foreach ($key in @(Get-HelpdeskRegistrySubkey $root)) {
                $name = Get-HelpdeskRegistryValue "$root\$key" 'DisplayName'
                if ("$name $key" -match 'ExplorerPatcher|StartAllBack|StartIsBack|Start11|Open-Shell|Classic Shell|Windhawk|TranslucentTB') { if ($name) { $name } else { $key } }
            }
        }) | Select-Object -Unique
        if ($tweaks) { $findings.Add("Apps that change the Start menu or taskbar are installed: $(@($tweaks) -join ', '). They often break after a Windows update. Update or remove them first.") }
    } catch { $skipped.Add("Apps that change the taskbar: $($_.Exception.Message)") }

    # --- Restart needed ---
    try {
        foreach ($key in 'WindowsUpdate\Auto Update\RebootRequired', 'Component Based Servicing\RebootPending') {
            if (Test-Path -LiteralPath "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\$key" -ErrorAction Stop) {
                $findings.Add('Windows is waiting for a restart to finish an update. Restart before trying anything else.')
                break
            }
        }
    } catch { $skipped.Add("Restart needed: $($_.Exception.Message)") }

    # --- Recent crashes ---
    $start = (Get-Date).AddHours(-$Hours)
    try {
        $shell = 'explorer.exe', 'StartMenuExperienceHost.exe', 'ShellExperienceHost.exe', 'SearchHost.exe', 'SearchApp.exe', 'SearchIndexer.exe'
        $groups = @(Get-HelpdeskEvent @{ LogName = 'Application'; ProviderName = 'Application Error'; Id = 1000; StartTime = $start } |
            Where-Object { (Get-HelpdeskEventValue $_ 0) -in $shell } |
            Group-Object { '{0}|{1}' -f (Get-HelpdeskEventValue $_ 0), (Get-HelpdeskEventValue $_ 3) } | Sort-Object Count -Descending)
        $details.Add('')
        $details.Add("Start menu, taskbar and search crashes since $($start.ToString('yyyy-MM-dd HH:mm'))")
        if (-not $groups.Count) { $details.Add('  None') }
        foreach ($group in $groups | Select-Object -First 10) {
            $app, $module = $group.Name.Split('|')
            $last = ($group.Group | Sort-Object TimeCreated | Select-Object -Last 1).TimeCreated
            $details.Add(('  {0} x {1} in {2}, last {3:yyyy-MM-dd HH:mm}' -f $group.Count, $app, $module, $last))
            if ($group.Count -ge 3) { $findings.Add("$app crashed $($group.Count) times in $module. If that isn't a Windows file, update or remove the app it belongs to.") }
        }
    } catch { $skipped.Add("Recent crashes: $($_.Exception.Message)") }
} catch {
    if ($Repair) { Write-AuditLog -Severity ERROR -Action $action -Message "Start menu and search repair ($Repair) stopped." -Details $_.Exception.Message }
    $findings.Add("Stopped before finishing: $($_.Exception.Message)")
    throw
} finally {
    Write-HelpdeskReport -Name 'StartSearch' -Title $(if ($Repair) { 'Start menu, taskbar and search repair' } else { 'Start menu, taskbar and search check' }) -TicketId $TicketId -Finding $findings -Skipped $skipped -Detail $details
}
