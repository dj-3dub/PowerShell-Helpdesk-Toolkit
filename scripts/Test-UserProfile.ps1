<#
.SYNOPSIS
    Finds out why a user's desktop, files or settings have gone missing. Read-only.
.DESCRIPTION
    Checks for temporary, damaged and duplicate Windows profiles, recent profile errors, and
    personal folders that point somewhere unavailable. Folder locations belong to the signed-in
    user, so run it in the affected user's session.
.EXAMPLE
    .\Test-UserProfile.ps1 -TicketId INC123 -Hours 336
#>
[CmdletBinding()]
param(
    [ValidatePattern('\A[A-Za-z0-9_-]{1,64}\z')][string]$TicketId,
    [ValidateRange(1, 8760)][int]$Hours = 168
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Common.ps1')

$findings = [Collections.Generic.List[string]]::new()
$skipped = [Collections.Generic.List[string]]::new()
$details = [Collections.Generic.List[string]]::new()

function Get-FolderName([string]$Path) { $Path.TrimEnd('\', '/') -replace '^.*[\\/]' }
function Test-TemporaryName([string]$Path) { (Get-FolderName $Path) -match '^TEMP(\.|$)' }
function Get-ItemTotal([string]$Path) {
    # Counts up to 1,000 items. Names only, so OneDrive files are not downloaded.
    @(Get-ChildItem -LiteralPath $Path -Force -ErrorAction Stop | Where-Object { $_.Name -ne 'desktop.ini' } | Select-Object -First 1000).Count
}

$running = Get-CurrentAccountName
$desktop = Get-SessionDesktopUser
$ownSession = $desktop -and $running -eq $desktop
$details.Add("Running as: $running")
if (-not $ownSession) {
    $skipped.Add("The affected user's own folders: this ran as $running, and the signed-in desktop user is $(if ($desktop) { $desktop } else { 'unknown' }). Run it again in their own session.")
}

# --- Is this session using a temporary profile? ---
$temporaryNow = $ownSession -and $env:USERPROFILE -and (Test-TemporaryName $env:USERPROFILE)
if ($temporaryNow) {
    $findings.Add("$running is signed in with a temporary profile ($env:USERPROFILE). Windows deletes it at sign-out, so first copy anything saved in this session to another place.")
}

# --- Profiles registered with Windows ---
$listPath = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList'
$names = @{}
$registered = @()
$listRead = $false
try {
    $status = @{}
    try {
        foreach ($userProfile in @(Get-CimInstance -ClassName Win32_UserProfile -ErrorAction Stop)) { $status[$userProfile.SID] = $userProfile }
    } catch {
        $skipped.Add("Which profiles are in use or marked as damaged: $($_.Exception.Message)")
    }

    # Real people only: domain and local accounts (S-1-5-21) and Entra accounts (S-1-12-1).
    $registered = @(foreach ($key in Get-HelpdeskRegistrySubkey $listPath) {
        if ($key -notmatch '^(S-1-(?:5-21|12-1)-[\d-]+)(\.bak)?$') { continue }
        [pscustomobject]@{ Sid = $Matches[1]; Backup = $Matches.ContainsKey(2); Path = "$(Get-HelpdeskRegistryValue "$listPath\$key" 'ProfileImagePath')" }
    })
    $listRead = $true

    $details.Add('')
    $details.Add('Profiles registered on this PC')
    if (-not $registered.Count) { $details.Add('  None') }
    foreach ($entry in $registered | Sort-Object Path, Backup) {
        if ($entry.Path -and -not (Test-TemporaryName $entry.Path)) { $names[$entry.Sid] = Get-FolderName $entry.Path }
        $exists = $entry.Path -and (Test-Path -LiteralPath $entry.Path)
        $notes = @()
        if ($entry.Backup) { $notes += 'set aside by Windows (.bak)' }
        if (-not $exists) { $notes += 'folder missing' }
        if (-not $entry.Backup -and $status.ContainsKey($entry.Sid)) {
            $current = $status[$entry.Sid]
            $flags = [int]$current.Status
            if ($current.Loaded) { $notes += 'in use' }
            if ($flags -band 1) { $notes += 'temporary' }
            if ($flags -band 2) { $notes += 'roaming' }
            if ($flags -band 4) { $notes += 'mandatory' }
            if ($flags -band 8) {
                $notes += 'marked as damaged'
                $findings.Add("Windows marks the profile $($entry.Path) as damaged. Back up its files before changing anything.")
            }
        }
        $details.Add("  $(if ($entry.Path) { $entry.Path } else { '(no folder recorded)' })  $($entry.Sid)$(if ($notes) { "  [$($notes -join ', ')]" })")

        $replacement = @($registered | Where-Object { $_.Sid -eq $entry.Sid -and -not $_.Backup -and $_.Path -and -not (Test-TemporaryName $_.Path) -and (Test-Path -LiteralPath $_.Path) })
        if ($entry.Backup -and $replacement.Count) {
            # The account has a working profile again, so the entry matters only if it holds other files.
            if ($exists -and $entry.Path -ne $replacement[0].Path) {
                $findings.Add("Windows set aside the profile $($entry.Path), and that account now uses $($replacement[0].Path). Look in $($entry.Path) for missing files.")
            }
        } elseif ($entry.Backup) {
            $where = if ($exists) { "Their files should still be in $($entry.Path)." } elseif ($entry.Path) { "Its folder, $($entry.Path), is missing." } else { 'It has no folder recorded.' }
            $findings.Add("Windows could not load a user's profile and set it aside: $($entry.Sid).bak. $where Restart the PC and have them sign in once. If that doesn't help, back up the folder, then repair the ProfileList registry entry.")
        } elseif (-not $exists) {
            $findings.Add("The profile registered for $($entry.Sid) points to $(if ($entry.Path) { "$($entry.Path), which does not exist" } else { 'no folder' }). That account may get a temporary or empty profile.")
        }
    }
} catch {
    $skipped.Add("The list of profiles: $($_.Exception.Message)")
}

# --- Profile folders on disk, including ones Windows no longer uses ---
try {
    $root = Get-HelpdeskRegistryValue $listPath 'ProfilesDirectory'
    if (-not $root) { $root = "$env:SystemDrive\Users" }
    $folders = @(Get-ChildItem -LiteralPath $root -Directory -ErrorAction Stop | Where-Object { $_.Name -notin 'Public', 'Default', 'Default User', 'All Users' })
    if ($listRead) {
        $used = @($registered | ForEach-Object { Get-FolderName $_.Path })
        $unused = @($folders | Where-Object { $_.Name -notin $used })
        if ($unused.Count) {
            $details.Add('')
            $details.Add("Folders in $root that no account uses")
            foreach ($folder in $unused) { $details.Add("  $($folder.Name)  created $($folder.CreationTime.ToString('yyyy-MM-dd'))") }
        }
    }
    # Windows adds a suffix (jdoe.CONTOSO, jdoe.000) when jdoe is already taken, which leaves the old files behind.
    if ($ownSession) {
        $user = Get-FolderName $running
        $pattern = '^{0}(\.|$)' -f [regex]::Escape($user)
        $setAside = @($registered | Where-Object Backup | ForEach-Object { Get-FolderName $_.Path })
        $others = @($folders | Where-Object { $_.Name -match $pattern -and $_.Name -ne (Get-FolderName "$env:USERPROFILE") -and $_.Name -notin $setAside })
        if ($others.Count) {
            $findings.Add("$running uses $env:USERPROFILE, but there are other profile folders with the same user name: $(($others | ForEach-Object { $_.FullName }) -join ', '). Look there for missing files.")
        }
    }
} catch {
    $skipped.Add("Profile folders on disk: $($_.Exception.Message)")
}

# --- Where the user's own folders point ---
if ($ownSession -and $env:USERPROFILE) {
    $details.Add('')
    $details.Add('Personal folders')
    $shell = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders'
    $cloud = @($env:OneDriveCommercial, $env:OneDriveConsumer, $env:OneDrive | Where-Object { $_ } | Select-Object -Unique)
    foreach ($folder in @(
        @{ Name = 'Desktop'; Value = 'Desktop' }, @{ Name = 'Documents'; Value = 'Personal' }
        @{ Name = 'Pictures'; Value = 'My Pictures' }, @{ Name = 'Downloads'; Value = '{374DE290-123F-4565-9164-39C4925E467B}' }
    )) {
        try {
            $path = Get-HelpdeskRegistryValue $shell $folder.Value
            if (-not $path) { $path = Join-Path $env:USERPROFILE $folder.Name }
            # Ask the server first: opening a share that is offline can hang for a long time.
            if ($path -match '^\\\\([^\\]+)\\' -and -not (Test-TcpPort $Matches[1] 445)) {
                $details.Add("  $($folder.Name): $path  [server not reachable]")
                $findings.Add("$($folder.Name) is kept on $($Matches[1]), which cannot be reached. Connect to the office network or VPN, then use option 29 if it is still missing.")
                continue
            }
            if (-not (Test-Path -LiteralPath $path)) {
                $details.Add("  $($folder.Name): $path  [missing]")
                $findings.Add("$($folder.Name) points to $path, which does not exist or cannot be opened.")
                continue
            }
            $count = Get-ItemTotal $path
            $details.Add("  $($folder.Name): $path  [$count$(if ($count -eq 1000) { ' or more' }) items]")
            # Turning OneDrive backup on or off moves these folders and can leave the files behind.
            foreach ($place in @($env:USERPROFILE) + $cloud) {
                $other = Join-Path $place $folder.Name
                if ($other -eq $path -or -not (Test-Path -LiteralPath $other)) { continue }
                $left = Get-ItemTotal $other
                if (-not $left) { continue }
                $details.Add("    also in $other  [$left$(if ($left -eq 1000) { ' or more' }) items]")
                if (-not $count) { $findings.Add("$($folder.Name) is empty, but $other has files. OneDrive backup or folder redirection may have changed.") }
            }
        } catch {
            $skipped.Add("$($folder.Name): $($_.Exception.Message)")
        }
    }
}

# --- Recent profile errors ---
try {
    $meaning = @{
        1500 = 'could not load the profile, so sign-in failed'; 1502 = 'could not load the local profile'
        1508 = 'could not load the profile registry file'; 1511 = 'signed in with a temporary profile'
        1515 = 'set the profile aside as a backup'; 1521 = 'could not reach the roaming profile'
        1542 = 'could not load the app settings registry file'
    }
    $events = @(Get-HelpdeskEvent @{ LogName = 'Application'; ProviderName = 'Microsoft-Windows-User Profiles Service'; Id = @($meaning.Keys); StartTime = (Get-Date).AddHours(-$Hours) })
    $details.Add('')
    $details.Add("Profile errors in the last $Hours hours")
    if (-not $events.Count) { $details.Add('  None') }
    $rows = @(foreach ($record in $events) {
        $sid = "$($record.UserId)"
        [pscustomobject]@{ Id = [int]$record.Id; Time = $record.TimeCreated; Who = if ($names.ContainsKey($sid)) { $names[$sid] } elseif ($sid) { $sid } else { 'unknown account' } }
    })
    foreach ($row in $rows | Sort-Object Time -Descending | Select-Object -First 30) {
        $details.Add("  $($row.Time.ToString('yyyy-MM-dd HH:mm'))  $($row.Who): $($meaning[$row.Id]) (event $($row.Id))")
    }
    foreach ($group in $rows | Group-Object Who, Id) {
        $latest = $group.Group | Sort-Object Time -Descending | Select-Object -First 1
        $findings.Add("$($latest.Who): Windows $($meaning[$latest.Id]), $($group.Count) time(s), last on $($latest.Time.ToString('yyyy-MM-dd HH:mm')).")
    }
} catch {
    $skipped.Add("Profile errors: $($_.Exception.Message)")
}

Write-HelpdeskReport -Name 'UserProfile' -Title 'Missing desktop, files or settings' -TicketId $TicketId -Finding $findings -Skipped $skipped -Detail $details
