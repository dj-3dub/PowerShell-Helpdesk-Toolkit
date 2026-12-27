<#
.SYNOPSIS
    Clears temporary files and browser caches to free space.
.DESCRIPTION
    Clears the signed-in user's Temp folder, the Windows web cache, and the Chrome, Edge, Brave
    and Firefox caches. An elevated PowerShell also clears C:\Windows\Temp. Bookmarks, passwords,
    cookies, history and extensions are kept.

    In the Temp folders, files newer than -MinimumAgeHours are left for running installers, and
    documents are left because someone may have edited one opened from a ZIP or an email.
    Files in use are skipped. Use -WhatIf to see the sizes without deleting anything.
.PARAMETER CloseBrowsers
    Closes open browsers in this Windows session first. Without it, an open browser is skipped.
.EXAMPLE
    .\Clear-JunkFiles.ps1 -TicketId INC123 -WhatIf
.EXAMPLE
    .\Clear-JunkFiles.ps1 -TicketId INC123 -CloseBrowsers
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [ValidatePattern('\A[A-Za-z0-9_-]{1,64}\z')][string]$TicketId,
    [ValidateRange(0, 8760)][int]$MinimumAgeHours = 24,
    [switch]$CloseBrowsers
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Common.ps1')

$action = 'ClearJunkFiles'
$documents = '.doc', '.docx', '.docm', '.rtf', '.odt', '.xls', '.xlsx', '.xlsm', '.xlsb', '.ods', '.csv', '.ppt', '.pptx', '.pptm', '.odp', '.pdf', '.one', '.vsdx', '.msg', '.eml', '.pst'

function Clear-JunkFolder([string]$Path, [datetime]$Before, [bool]$KeepDocuments, [bool]$Remove) {
    # Deletes files one at a time, and never follows a link out of the folder.
    # With $Remove off it only measures.
    $result = [pscustomobject]@{ Files = 0; Bytes = [long]0; Recent = 0; Documents = 0; Failed = 0; Skipped = 0 }
    $toolkit = $global:RepoRoot.TrimEnd('\', '/')
    $folders = [Collections.Generic.List[IO.DirectoryInfo]]::new()
    $pending = [Collections.Generic.Stack[IO.DirectoryInfo]]::new()
    $pending.Push([IO.DirectoryInfo]::new($Path))
    while ($pending.Count) {
        $folder = $pending.Pop()
        try {
            if ($folder.Attributes -band [IO.FileAttributes]::ReparsePoint) { $result.Skipped++; continue }
            $items = @($folder.EnumerateFileSystemInfos())
        } catch { $result.Skipped++; continue }
        foreach ($item in $items) {
            if ($item.Attributes -band [IO.FileAttributes]::ReparsePoint) { $result.Skipped++; continue }
            if ($item -is [IO.DirectoryInfo]) {
                # The toolkit itself may have been unzipped into Temp.
                if ($item.FullName -eq $toolkit) { $result.Skipped++; continue }
                $pending.Push($item); $folders.Add($item)
                continue
            }
            # An extracted file keeps its old modified date, so the created date counts too.
            if ($item.LastWriteTime -ge $Before -or $item.CreationTime -ge $Before) { $result.Recent++; continue }
            if ($KeepDocuments -and $item.Extension -in $documents -and -not $item.Name.StartsWith('~')) { $result.Documents++; continue }
            try {
                $size = $item.Length
                if ($Remove) {
                    if ($item.IsReadOnly) { $item.IsReadOnly = $false }
                    $item.Delete()
                }
                $result.Files++; $result.Bytes += $size
            } catch { $result.Failed++ }
        }
    }
    if ($Remove) {
        # Parents were listed before their children, so go backwards. Only empty folders can go.
        for ($i = $folders.Count - 1; $i -ge 0; $i--) {
            if ($folders[$i].CreationTime -ge $Before) { continue }
            try { $folders[$i].Delete() } catch { Write-Verbose "Kept folder $($folders[$i].FullName): $($_.Exception.Message)" }
        }
    }
    $result
}
function Get-BrowserCacheFolder([string]$Root, [bool]$Firefox) {
    if (-not (Test-Path -LiteralPath $Root -PathType Container)) { return }
    $names = if ($Firefox) { 'cache2', 'startupCache' } else { 'Cache', 'Code Cache', 'GPUCache' }
    foreach ($entry in Get-ChildItem -LiteralPath $Root -Directory -ErrorAction Stop) {
        if (-not $Firefox -and $entry.Name -ne 'Default' -and $entry.Name -notlike 'Profile *') { continue }
        if ($entry.Attributes -band [IO.FileAttributes]::ReparsePoint) { continue }
        foreach ($name in $names) {
            $folder = Join-Path $entry.FullName $name
            if (Test-Path -LiteralPath $folder -PathType Container) { $folder }
        }
    }
}
function Test-BrowserOpen([string]$Name) {
    $sessionId = Get-CurrentSessionId
    [bool]@(Get-Process -Name $Name -ErrorAction SilentlyContinue | Where-Object { $_.SessionId -eq $sessionId }).Count
}
function Format-JunkSize([long]$Bytes) {
    if ($Bytes -ge 1GB) { '{0:N2} GB' -f ($Bytes / 1GB) } else { '{0:N1} MB' -f ($Bytes / 1MB) }
}
function Get-FreeSpaceText {
    try {
        $disk = Get-CimInstance -ClassName Win32_LogicalDisk -Filter "DeviceID='C:'" -ErrorAction Stop
        if ($disk -and $null -ne $disk.FreeSpace) { return Format-JunkSize $disk.FreeSpace }
    } catch { Write-Verbose "Could not read free space: $($_.Exception.Message)" }
    'unknown'
}

$findings = [Collections.Generic.List[string]]::new()
$skipped = [Collections.Generic.List[string]]::new()
$details = [Collections.Generic.List[string]]::new()
$places = [Collections.Generic.List[object]]::new()
$preview = [bool]$WhatIfPreference
$ageLimit = (Get-Date).AddHours(-$MinimumAgeHours)
$total = [long]0; $documentCount = 0; $recentCount = 0; $failedCount = 0

try {
    $running = Get-CurrentAccountName
    $desktop = Get-SessionDesktopUser
    if (-not $running -or $running -ne $desktop -or -not $env:LOCALAPPDATA) {
        # Under another account these folders belong to the analyst, not to the user with the problem.
        $skipped.Add("The user's Temp folder and browser caches: PowerShell is not running as the person signed in to this desktop. Run this again from their own session.")
    } else {
        $local = $env:LOCALAPPDATA
        $places.Add(@{ Name = 'User Temp folder'; Folders = @(Join-Path $local 'Temp'); Temp = $true })
        # Not all of INetCache: Content.Outlook and Content.Word can hold the only copy of someone's edits.
        $places.Add(@{ Name = 'Windows web cache'; Folders = @((Join-Path $local 'Microsoft\Windows\INetCache\IE'), (Join-Path $local 'Microsoft\Windows\INetCache\Low\IE')); Temp = $false })
        foreach ($browser in @(
            @{ Name = 'Chrome'; Process = 'chrome'; Root = 'Google\Chrome\User Data' }
            @{ Name = 'Edge'; Process = 'msedge'; Root = 'Microsoft\Edge\User Data' }
            @{ Name = 'Brave'; Process = 'brave'; Root = 'BraveSoftware\Brave-Browser\User Data' }
            @{ Name = 'Firefox'; Process = 'firefox'; Root = 'Mozilla\Firefox\Profiles' }
        )) {
            try { $folders = @(Get-BrowserCacheFolder (Join-Path $local $browser.Root) ($browser.Name -eq 'Firefox')) }
            catch { $skipped.Add("$($browser.Name) cache: $($_.Exception.Message)"); continue }
            if (-not $folders.Count) { continue }
            if (-not $preview -and (Test-BrowserOpen $browser.Process)) {
                if ($CloseBrowsers -and $PSCmdlet.ShouldProcess($browser.Name, 'Close browser in this session')) {
                    Stop-SessionProcess -Name $browser.Process
                    # Its files stay locked until the last process has gone.
                    for ($wait = 0; $wait -lt 10 -and (Test-BrowserOpen $browser.Process); $wait++) { Start-Sleep -Milliseconds 500 }
                }
                if (Test-BrowserOpen $browser.Process) {
                    $findings.Add("$($browser.Name) is open, so its cache was not cleared. Close it and run this again.")
                    continue
                }
            }
            $places.Add(@{ Name = "$($browser.Name) cache"; Folders = $folders; Temp = $false })
        }
    }
    if (Test-HelpdeskElevated) {
        $windows = if ($env:SystemRoot) { $env:SystemRoot } else { 'C:\Windows' }
        $places.Add(@{ Name = 'Windows Temp folder'; Folders = @(Join-Path $windows 'Temp'); Temp = $true })
    } else {
        $skipped.Add('The Windows Temp folder: this needs an elevated PowerShell.')
    }

    $freeBefore = Get-FreeSpaceText
    $details.Add($(if ($preview) { 'Could be cleared' } else { 'Cleared' }))
    foreach ($place in $places) {
        $existing = @($place.Folders | Where-Object { Test-Path -LiteralPath $_ -PathType Container })
        if (-not $existing.Count) { continue }
        $remove = $PSCmdlet.ShouldProcess($place.Name, 'Delete junk files')
        if (-not $remove -and -not $preview) { $details.Add("  $($place.Name): not cleared, declined"); continue }
        Write-Host "$(if ($remove) { 'Clearing' } else { 'Measuring' }): $($place.Name)" -ForegroundColor Cyan
        $before = if ($place.Temp) { $ageLimit } else { [datetime]::MaxValue }
        $bytes = [long]0; $files = 0; $failed = 0; $unread = 0
        foreach ($folder in $existing) {
            $result = Clear-JunkFolder $folder $before $place.Temp $remove
            $bytes += $result.Bytes; $files += $result.Files; $failed += $result.Failed; $unread += $result.Skipped
            $documentCount += $result.Documents; $recentCount += $result.Recent
        }
        $total += $bytes; $failedCount += $failed
        $line = "  $($place.Name): $(Format-JunkSize $bytes) in $files file(s)"
        if ($failed) { $line += ", $failed in use or protected" }
        if ($unread) { $line += ", $unread linked, unreadable or toolkit item(s) skipped" }
        $details.Add($line)
        if ($remove) { Write-AuditLog -Severity INFO -Action $action -Message "Cleared $($place.Name): $(Format-JunkSize $bytes) in $files file(s)." }
    }

    if ($preview) {
        $findings.Insert(0, "About $(Format-JunkSize $total) could be cleared. Nothing was deleted.")
    } else {
        $findings.Insert(0, "Cleared $(Format-JunkSize $total). Free space on C: was $freeBefore and is now $(Get-FreeSpaceText).")
    }
    if ($documentCount) { $findings.Add("Left $documentCount document(s) in the Temp folders, in case someone edited one opened from a ZIP or an email. Check with the user before deleting them.") }
    if ($recentCount) { $findings.Add("Left $recentCount temporary file(s) less than $MinimumAgeHours hours old, in case they are still needed.") }
    if ($failedCount) { $findings.Add("Left $failedCount file(s) that are in use or protected. This is normal; a restart releases most of them.") }
} catch {
    Write-AuditLog -Severity ERROR -Action $action -Message 'Clearing junk files stopped.' -Details $_.Exception.Message
    $findings.Add("Stopped before finishing: $($_.Exception.Message)")
    throw
} finally {
    Write-HelpdeskReport -Name 'JunkFiles' -Title 'Junk file cleanup' -TicketId $TicketId -Finding $findings -Skipped $skipped -Detail $details
}
