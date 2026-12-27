<#
.SYNOPSIS
    Shows the state of Microsoft Office on this PC, and can run a Quick or Online Repair.
.DESCRIPTION
    Without -RepairType this is read-only: it reports the Office version, update channel,
    activation and add-ins. Activation and personal add-ins belong to the signed-in user, so they
    are skipped when PowerShell runs as a different account.

    -RepairType Quick replaces damaged Office files from a local copy. -RepairType Online removes
    and downloads Office again. Both need an elevated PowerShell and Click-to-Run Office, and will
    not start while an Office app is open. Microsoft's own repair window shows the progress.
    OfficeClickToRun.exe hands the work to a service, so its exit code doesn't show whether the
    repair worked. This script waits for the repair to end and says what to check.
.EXAMPLE
    .\Repair-Office.ps1 -TicketId INC123
.EXAMPLE
    .\Repair-Office.ps1 -TicketId INC123 -RepairType Quick
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [ValidatePattern('\A[A-Za-z0-9_-]{1,64}\z')][string]$TicketId,
    [ValidateSet('Quick', 'Online')][string]$RepairType
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Common.ps1')

$findings = [Collections.Generic.List[string]]::new()
$skipped = [Collections.Generic.List[string]]::new()
$details = [Collections.Generic.List[string]]::new()
$action = 'RepairOffice'
$config = 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration'
$channels = @{
    '492350f6-3a01-4f97-b9c0-c7c6ddf67d60' = 'Current Channel'
    '64256afe-f5d9-4f86-8936-8840a6a4f5be' = 'Current Channel (Preview)'
    '55336b82-a18d-4dd6-b5f6-9e5095c314a6' = 'Monthly Enterprise Channel'
    '7ffbc6bf-bc32-4f92-8982-f9dd17fd3114' = 'Semi-Annual Enterprise Channel'
    'b8f9b850-328d-4355-9145-c59439a0c4cf' = 'Semi-Annual Enterprise Channel (Preview)'
    '5440fd1f-7ecb-4221-8110-145efaa6372f' = 'Beta Channel'
    'f2e724c1-748f-4b47-8fb8-8e0d210e9208' = 'Office 2019 volume license'
    '5030841d-c919-4594-8d2d-84ae4f96e58e' = 'Office LTSC 2021'
    '7983bac0-e531-40cf-be00-fd24fe66619c' = 'Office LTSC 2024'
}

function Get-OfficeSetting([string]$Name) { "$(Get-HelpdeskRegistryValue $config $Name)".Trim() }
function Get-OpenOfficeApp {
    # Every session counts: a repair changes the files that all users share.
    @(Get-Process -Name WINWORD, EXCEL, POWERPNT, OUTLOOK, ONENOTE, MSACCESS, MSPUB, VISIO, WINPROJ, lync -ErrorAction SilentlyContinue |
        ForEach-Object { $_.ProcessName } | Sort-Object -Unique)
}
function Get-RepairProcess {
    # OfficeClickToRun.exe also runs all the time as a service, which is not a repair.
    $service = Get-CimInstance -ClassName Win32_Service -Filter "Name='ClickToRunSvc'" -ErrorAction Stop
    $servicePid = if ($service) { $service.ProcessId } else { 0 }
    @(Get-Process -Name OfficeClickToRun, OfficeC2RClient, IntegratedOffice -ErrorAction SilentlyContinue | Where-Object { $_.Id -ne $servicePid })
}
function Add-Output([string]$Heading, [string[]]$Lines) {
    $details.Add('')
    $details.Add($Heading)
    foreach ($line in $Lines | Where-Object { "$_".Trim() } | Select-Object -First 40) { $details.Add("  $("$line".TrimEnd())") }
}

function Add-ActivationDetail([string]$Folder, [string]$Products, [bool]$IsDesktopUser) {
    # Volume licenses belong to the PC and use ospp.vbs. Everything newer belongs to the user.
    $ids = @($Products -split ',' | Where-Object { $_ })
    if ($ids | Where-Object { $_ -match 'Volume' }) {
        try {
            $script = "$Folder\ospp.vbs"
            if (-not (Test-Path -LiteralPath $script)) { throw "ospp.vbs was not found in $Folder." }
            $output = @(Invoke-HelpdeskCommand 'cscript.exe' @('//nologo', $script, '/dstatus'))
            Add-Output 'Volume license status (ospp.vbs)' $output
            if (-not ($output -match '---LICENSED---')) { $findings.Add('No activated volume license was reported. Check that the PC can reach the KMS server or activate with its key.') }
        } catch { $skipped.Add("Volume license status: $($_.Exception.Message)") }
    }
    if (-not ($ids | Where-Object { $_ -notmatch 'Volume' })) { return }
    if (-not $IsDesktopUser) {
        $skipped.Add("Activation: it belongs to the signed-in user. Run this in that user's own session to see it.")
        return
    }
    try {
        $script = "$Folder\vnextdiag.ps1"
        if (-not (Test-Path -LiteralPath $script)) { throw "vnextdiag.ps1 was not found in $Folder." }
        $output = @(Invoke-HelpdeskCommand 'powershell.exe' @('-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'RemoteSigned', '-File', $script, '-action', 'list'))
        Add-Output 'Activation for this user (vnextdiag.ps1)' $output
        if (-not ($output -match '\bLicensed\b')) { $findings.Add('No active Office license was reported for this user. Check their license, and sign in under File > Account. A repair rarely fixes activation.') }
    } catch { $skipped.Add("Activation: $($_.Exception.Message)") }
}

function Add-AddinDetail([bool]$IsDesktopUser) {
    $roots = @(
        @{ Path = 'HKLM:\SOFTWARE\Microsoft\Office'; Owner = 'all users' }
        @{ Path = 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office'; Owner = 'all users' }
        @{ Path = 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\REGISTRY\MACHINE\Software\Microsoft\Office'; Owner = 'part of Office' }
    )
    if ($IsDesktopUser) { $roots += @{ Path = 'HKCU:\Software\Microsoft\Office'; Owner = 'this user' } }
    else { $skipped.Add("Add-ins installed for one user: run this in the signed-in user's own session to see them.") }
    $rows = [Collections.Generic.List[string]]::new()
    try {
        foreach ($app in 'Outlook', 'Word', 'Excel', 'PowerPoint') {
            foreach ($root in $roots) {
                $path = "$($root.Path)\$app\Addins"
                foreach ($id in @(Get-HelpdeskRegistrySubkey $path)) {
                    $name = Get-HelpdeskRegistryValue "$path\$id" 'FriendlyName'
                    $load = Get-HelpdeskRegistryValue "$path\$id" 'LoadBehavior'
                    # 2 is what Office sets when it turns off an add-in that failed to load.
                    $state = switch ("$load") { '3' { 'loads at startup' } '2' { 'off, or turned off after a problem' } '' { 'not set' } default { "load setting $_" } }
                    $rows.Add("$app`: $(if ($name) { $name } else { $id }) - $state ($($root.Owner))")
                }
            }
        }
        Add-Output 'COM add-ins (first 40)' $(if ($rows.Count) { $rows | Select-Object -Unique } else { 'None' })
    } catch { $skipped.Add("Add-ins: $($_.Exception.Message)") }
}

function Invoke-OfficeRepair {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param([string]$Program, [string]$Platform, [string]$Culture)

    $label = "Office $RepairType Repair"
    if (-not (Test-HelpdeskElevated)) { throw 'Repairing Office needs an elevated PowerShell. Open PowerShell as administrator and try again.' }
    # Click-to-Run accepts the wrong platform or language, then repairs nothing.
    if ($Platform -notin 'x86', 'x64', 'arm64') { throw "The installed Office platform is not known ('$Platform'), so the repair was not started." }
    if ($Culture -notmatch '\A[A-Za-z]{2,3}(-[A-Za-z0-9]{2,8})+\z') { throw "The installed Office language is not known ('$Culture'), so the repair was not started." }
    if (-not (Test-Path -LiteralPath $Program)) { throw "The Office repair program was not found: $Program" }
    $service = Get-CimInstance -ClassName Win32_Service -Filter "Name='ClickToRunSvc'" -ErrorAction Stop
    if (-not $service) { throw 'The Microsoft Office Click-to-Run service is missing, so Office cannot repair itself. Reinstall Office.' }
    if ($service.StartMode -eq 'Disabled') { throw 'The Microsoft Office Click-to-Run service is disabled. Enable it, then try again.' }
    $open = @(Get-OpenOfficeApp)
    if ($open.Count) { throw "Office apps are open: $($open -join ', '). Save the work, close them in every signed-in session, then try again." }
    if (@(Get-RepairProcess).Count) { throw 'Office is already being updated or repaired. Wait for it to finish, then try again.' }
    if ($RepairType -eq 'Online') {
        $drive = if ($env:SystemDrive) { $env:SystemDrive } else { 'C:' }
        $disk = Get-CimInstance -ClassName Win32_LogicalDisk -Filter "DeviceID='$drive'" -ErrorAction Stop
        if ($disk.FreeSpace -lt 10GB) { throw ('Only {0:N1} GB is free on {1}. Free up at least 10 GB first, because an Online Repair removes Office before downloading it again.' -f ($disk.FreeSpace / 1GB), $drive) }
    }
    if (-not $PSCmdlet.ShouldProcess('Microsoft Office', "$RepairType Repair")) { $findings.Add('Nothing was changed.'); return }

    Write-AuditLog -Severity INFO -Action $action -Message "Started $label."
    Write-Host "$label is starting. Follow Microsoft's repair window, and close it when it says the repair is done." -ForegroundColor Cyan
    Write-Host "Don't open Office or close this console until then." -ForegroundColor Cyan
    # An app opened since the check above is not closed by force, because that would lose its work.
    $arguments = @('scenario=Repair', "platform=$Platform", "culture=$Culture", 'forceappshutdown=False', "RepairType=$(if ($RepairType -eq 'Quick') { 'QuickRepair' } else { 'FullRepair' })", 'DisplayLevel=True')
    $null = Start-Process -FilePath $Program -ArgumentList $arguments -PassThru

    # The first program can exit before the service starts the work, so wait for a quiet minute.
    $limit = 60 * $(if ($RepairType -eq 'Quick') { 45 } else { 180 })
    $elapsed = 0; $lastBusy = 0
    while ($elapsed - $lastBusy -lt 60 -and $elapsed -lt $limit) {
        Start-Sleep -Seconds 5
        $elapsed += 5
        if (@(Get-RepairProcess).Count) { $lastBusy = $elapsed }
        if ($elapsed % 300 -eq 0) { Write-Host "Still running after $($elapsed / 60) minutes." }
    }
    $version = Get-OfficeSetting 'VersionToReport'
    $severity = 'WARNING'
    $outcome = if ($elapsed -ge $limit) { "$label was still running after $($limit / 60) minutes. Check Microsoft's repair window." }
        elseif (-not $version) { 'Office is no longer registered on this PC. The repair probably stopped part-way. Reinstall Office.' }
        elseif ($lastBusy -lt 30) { "$label ended within seconds, so it was probably cancelled or didn't run." }
        else { $severity = 'INFO'; "$label ended after about $([Math]::Max(1, [Math]::Round($lastBusy / 60))) minute(s)." }
    $findings.Add($outcome)
    if ($severity -eq 'INFO') {
        $findings.Add("Microsoft's repair window shows whether it worked; this tool can't confirm that. Open the affected app and check that the problem is gone.")
        $details.Add("Version after the repair: $version")
    }
    Write-AuditLog -Severity $severity -Action $action -Message $outcome
}

try {
    $version = Get-OfficeSetting 'VersionToReport'
    if (-not $version) {
        $findings.Add('No Click-to-Run Office was found, so there is nothing this tool can repair. For an older MSI or Microsoft Store version, use Settings > Apps.')
        return
    }
    $products = Get-OfficeSetting 'ProductReleaseIds'
    $platform = Get-OfficeSetting 'Platform'
    $culture = Get-OfficeSetting 'ClientCulture'
    $url = Get-OfficeSetting 'UpdateChannel'
    if (-not $url) { $url = Get-OfficeSetting 'CDNBaseUrl' }
    $channel = $channels[($url.TrimEnd('/') -split '/')[-1]]
    $details.Add("Products: $products")
    $details.Add("Version: $version, $platform, $culture")
    $details.Add("Update channel: $(if ($channel) { $channel } elseif ($url) { $url } else { 'not set' })")
    if ((Get-OfficeSetting 'UpdatesEnabled') -eq 'False') { $details.Add('Automatic updates: off'); $findings.Add('Automatic Office updates are turned off. That is normal only if another tool updates Office.') }
    else { $details.Add('Automatic updates: on') }

    if ($RepairType) {
        $folder = Get-OfficeSetting 'ClientFolder'
        if (-not $folder) { $folder = "$(if ($env:CommonProgramFiles) { $env:CommonProgramFiles } else { 'C:\Program Files\Common Files' })\Microsoft Shared\ClickToRun" }
        Invoke-OfficeRepair "$folder\OfficeClickToRun.exe" $platform $culture
        return
    }

    $open = @(Get-OpenOfficeApp)
    $details.Add("Office apps open now: $(if ($open.Count) { $open -join ', ' } else { 'none' })")
    try {
        $service = Get-CimInstance -ClassName Win32_Service -Filter "Name='ClickToRunSvc'" -ErrorAction Stop
        $details.Add("Click-to-Run service: $(if ($service) { "$($service.State), start type $($service.StartMode)" } else { 'missing' })")
        if (-not $service) { $findings.Add('The Microsoft Office Click-to-Run service is missing. Reinstall Office.') }
        elseif ($service.StartMode -eq 'Disabled') { $findings.Add('The Microsoft Office Click-to-Run service is disabled. Office apps, updates and repairs need it.') }
    } catch { $skipped.Add("Click-to-Run service: $($_.Exception.Message)") }

    $running = Get-CurrentAccountName
    $isDesktopUser = [bool]$running -and $running -eq (Get-SessionDesktopUser)
    $install = Get-OfficeSetting 'InstallationPath'
    if (-not $install) { $install = 'C:\Program Files\Microsoft Office' }
    Add-ActivationDetail "$install\Office16" $products $isDesktopUser
    Add-AddinDetail $isDesktopUser
} catch {
    if ($RepairType) { Write-AuditLog -Severity ERROR -Action $action -Message "Office $RepairType Repair stopped." -Details $_.Exception.Message }
    $findings.Add("Stopped before finishing: $($_.Exception.Message)")
    throw
} finally {
    Write-HelpdeskReport -Name 'Office' -Title $(if ($RepairType) { "Office $RepairType Repair" } else { 'Microsoft Office check' }) -TicketId $TicketId -Finding $findings -Skipped $skipped -Detail $details
}
