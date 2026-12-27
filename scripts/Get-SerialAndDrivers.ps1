<#
.SYNOPSIS
    Shows the serial number and model, and where to download drivers for them. Read-only.
.DESCRIPTION
    Without -SerialNumber it reads this PC, and also lists devices with driver problems and the
    drivers installed now. With -SerialNumber it finds the driver page for another PC.
    Nothing is sent to the maker: -Open opens their page and copies the serial number for pasting.
.EXAMPLE
    .\Get-SerialAndDrivers.ps1 -TicketId INC123 -Open
.EXAMPLE
    .\Get-SerialAndDrivers.ps1 -SerialNumber ABC1234 -Manufacturer Dell
#>
[CmdletBinding()]
param(
    [ValidatePattern('\A[A-Za-z0-9_-]{1,64}\z')][string]$TicketId,
    [ValidatePattern('\A[A-Za-z0-9][A-Za-z0-9 ._/-]{0,63}\z')][string]$SerialNumber,
    [string]$Manufacturer,
    [switch]$Open
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Common.ps1')

$findings = [Collections.Generic.List[string]]::new()
$skipped = [Collections.Generic.List[string]]::new()
$details = [Collections.Generic.List[string]]::new()

$makers = @(
    @{ Match = 'Dell|Alienware'; Name = 'Dell'; Url = 'https://www.dell.com/support/drivers'; Label = 'service tag' }
    @{ Match = 'Lenovo'; Name = 'Lenovo'; Url = 'https://pcsupport.lenovo.com/'; Label = 'serial number' }
    @{ Match = '^HP\b|Hewlett'; Name = 'HP'; Url = 'https://support.hp.com/us-en/drivers'; Label = 'serial number' }
    @{ Match = 'Microsoft|Surface'; Name = 'Microsoft Surface'; Url = 'https://support.microsoft.com/en-us/surface/drivers-firmware/download-drivers-and-firmware-for-surface'; Label = 'model' }
    @{ Match = 'ASUS'; Name = 'ASUS'; Url = 'https://www.asus.com/support/download-center/'; Label = 'model' }
    @{ Match = 'Acer|Gateway'; Name = 'Acer'; Url = 'https://www.acer.com/us-en/support/drivers-and-manuals'; Label = 'serial number' }
    @{ Match = 'Micro-Star|\bMSI\b'; Name = 'MSI'; Url = 'https://www.msi.com/support/download'; Label = 'model' }
    @{ Match = 'Dynabook|Toshiba'; Name = 'Dynabook'; Url = 'https://support.dynabook.com/drivers'; Label = 'serial number' }
)
function Test-RealSerial([string]$Value) {
    # Some makers leave placeholder text in firmware.
    $Value.Trim() -and $Value.Trim() -notmatch '^(0+|1234567890?|none|n/?a|unknown|default string|not (specified|applicable|available)|to be filled.*|(system|chassis|base ?board) serial number|x+)$'
}
function Get-CatalogUrl([string]$HardwareId) {
    # The vendor and device part is enough to find a driver. The rest is often too specific.
    if ($HardwareId -match '^(PCI\\VEN_[0-9A-F]{4}&DEV_[0-9A-F]{4}|USB\\VID_[0-9A-F]{4}&PID_[0-9A-F]{4})') { $HardwareId = $Matches[1] }
    'https://www.catalog.update.microsoft.com/Search.aspx?q=' + [uri]::EscapeDataString($HardwareId)
}

$lookup = [bool]$SerialNumber
$serial = $SerialNumber.Trim()
$model = ''
$virtual = $false

if (-not $lookup) {
    try {
        $computer = Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop
        $Manufacturer = "$($computer.Manufacturer)".Trim()
        $model = "$($computer.Model)".Trim()
        $virtual = "$Manufacturer $model" -match 'VMware|Virtual Machine|VirtualBox|QEMU|KVM|Xen|Parallels'
        $details.Add("Maker: $Manufacturer")
        $details.Add("Model: $model")
        if ($computer.SystemSKUNumber) { $details.Add("Product or SKU number: $($computer.SystemSKUNumber)") }
        # Lenovo keeps the name people know, such as ThinkPad T14, in a different place.
        if ($Manufacturer -match 'Lenovo') {
            $product = Get-CimInstance -ClassName Win32_ComputerSystemProduct -ErrorAction Stop
            if ("$($product.Version)".Trim()) { $model = "$("$($product.Version)".Trim()) ($model)"; $details.Add("Model name: $("$($product.Version)".Trim())") }
        }
    } catch {
        $skipped.Add("Maker and model: $($_.Exception.Message)")
    }

    foreach ($source in @(
        @{ Class = 'Win32_BIOS'; Label = 'Serial number' }, @{ Class = 'Win32_SystemEnclosure'; Label = 'Case serial number' }
        @{ Class = 'Win32_BaseBoard'; Label = 'Motherboard serial number' }
    )) {
        try {
            $item = Get-CimInstance -ClassName $source.Class -ErrorAction Stop | Select-Object -First 1
            $value = "$($item.SerialNumber)".Trim()
            $real = [bool](Test-RealSerial $value)
            $details.Add("$($source.Label): $(if ($real) { $value } else { "not set by the maker$(if ($value) { " ($value)" })" })")
            # A motherboard has its own number, which the PC maker's site won't recognize.
            if ($real -and -not $serial -and $source.Class -ne 'Win32_BaseBoard') { $serial = $value }
            if ($source.Class -eq 'Win32_BIOS') { $details.Add("BIOS version: $($item.SMBIOSBIOSVersion)$(if ($item.ReleaseDate) { ", $($item.ReleaseDate.ToString('yyyy-MM-dd'))" })") }
        } catch {
            $skipped.Add("$($source.Label): $($_.Exception.Message)")
        }
    }
    try {
        $windows = Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop
        $details.Add("Windows: $($windows.Caption), build $($windows.BuildNumber), $($windows.OSArchitecture)")
    } catch {
        $skipped.Add("Windows version: $($_.Exception.Message)")
    }
}

# --- Where to get drivers ---
$maker = $makers | Where-Object { $Manufacturer -match $_.Match } | Select-Object -First 1
$paste = $serial
if ($virtual) {
    $maker = $null
    $findings.Add("This is a virtual machine ($Manufacturer $model). Its drivers come from the virtualization software, such as VMware Tools, not from a PC maker.")
} else {
    $subject = "$(if ($lookup) { $Manufacturer } else { "$Manufacturer $model" })".Trim()
    $findings.Add("$(if ($subject) { "${subject}: " })$(if ($serial) { "serial number $serial" } else { 'no serial number found. Check the label on the PC' }).")
    if ($maker) {
        if ($maker.Label -eq 'model' -and $model) { $paste = $model }
        $findings.Add("Drivers: $($maker.Url) - search there by $($maker.Label)$(if ($paste) { ": $paste" }).")
    } elseif ($lookup) {
        $findings.Add('The maker is not known, so pick its page from the list below.')
        $details.Add('Driver pages')
        foreach ($entry in $makers) { $details.Add("  $($entry.Name): $($entry.Url)") }
    } else {
        $findings.Add("No driver page is listed for this maker. Search its support site for the model$(if ($model) { ": $model" }).")
    }
}

# --- Devices that need a driver, and what is installed now ---
if (-not $lookup) {
    try {
        $devices = @(Get-CimInstance -ClassName Win32_PnPEntity -ErrorAction Stop)
        # Problems that a driver download can fix. 22 (disabled) and 45 (unplugged) are not among them.
        foreach ($device in $devices | Where-Object { $_.ConfigManagerErrorCode -in 1, 3, 10, 18, 28, 31, 37, 39, 43, 48, 52 }) {
            $name = if ($device.Name) { $device.Name } else { 'Unknown device' }
            $id = @($device.HardwareID | Where-Object { $_ }) + @($device.PNPDeviceID) | Select-Object -First 1
            $findings.Add("$name $(Get-DeviceProblemText $device.ConfigManagerErrorCode). Hardware ID: $id. Look it up: $(Get-CatalogUrl $id)")
        }
        if ($devices | Where-Object { $_.Name -eq 'Microsoft Basic Display Adapter' }) {
            $findings.Add('Windows is using its basic display driver. Install the graphics driver from the PC maker.')
        }
    } catch {
        $skipped.Add("Devices without a driver: $($_.Exception.Message)")
    }
    try {
        $drivers = @(Get-CimInstance -ClassName Win32_PnPSignedDriver -ErrorAction Stop |
            Where-Object { $_.DeviceClass -in 'DISPLAY', 'NET', 'MEDIA', 'BLUETOOTH', 'CAMERA', 'FIRMWARE' -and $_.DriverProviderName -ne 'Microsoft' } | Sort-Object DeviceClass, DeviceName)
        $details.Add('')
        $details.Add('Installed drivers to compare with the download page')
        if (-not $drivers.Count) { $details.Add("  None, apart from Microsoft's own") }
        foreach ($driver in $drivers) {
            $date = if ($driver.DriverDate) { $driver.DriverDate.ToString('yyyy-MM-dd') } else { 'no date' }
            $details.Add(('  {0,-10} {1}  {2}  {3}' -f $driver.DeviceClass, $driver.DeviceName, $driver.DriverVersion, $date))
        }
    } catch {
        $skipped.Add("Installed drivers: $($_.Exception.Message)")
    }
}

Write-HelpdeskReport -Name 'SerialAndDrivers' -Title 'Serial number and driver lookup' -TicketId $TicketId -Finding $findings -Skipped $skipped -Detail $details

if ($Open -and $maker) {
    if ($paste) {
        try { Set-Clipboard -Value $paste; Write-Host "Copied $paste. Paste it into the page that opens." -ForegroundColor Green }
        catch { Write-Warning "Could not copy the $($maker.Label): $($_.Exception.Message)" }
    }
    try { Start-Process $maker.Url } catch { Write-Warning "Could not open a browser. Go to $($maker.Url)" }
} elseif ($Open) {
    Write-Host 'There is no single driver page to open. See the report above.' -ForegroundColor Yellow
}
