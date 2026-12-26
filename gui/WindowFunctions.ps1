# WindowFunctions.ps1 - Logic behind Start-HelpdeskWindow.ps1 that does not need WPF, so it can be tested anywhere.

function Get-WindowData([string]$Name) {
    Get-Content -LiteralPath (Join-Path $PSScriptRoot $Name) -Raw -Encoding UTF8 | ConvertFrom-Json
}

function Test-ToolMatch($Tool, [string]$Search) {
    # Every word must appear somewhere, in any order.
    $text = "$($Tool.name) $($Tool.description) $($Tool.category)"
    foreach ($word in $Search.Split(' ')) {
        if ($word -and $text.IndexOf($word, [StringComparison]::OrdinalIgnoreCase) -lt 0) { return $false }
    }
    return $true
}

function Get-RunPlan([object[]]$Tools, [bool]$Elevated) {
    # Tools that need admin rights get their own elevated console. Everything else stays in
    # the current session, because user-profile repairs refuse to run as another account.
    $admin = @($Tools | Where-Object { $_.needs -eq 'admin' })
    $normal = @($Tools | Where-Object { $_.needs -ne 'admin' })
    if ($Elevated) { $normal = @($Tools); $admin = @() }
    if ($normal.Count) { [pscustomobject]@{ Elevate = $false; Tools = $normal } }
    if ($admin.Count) { [pscustomobject]@{ Elevate = $true; Tools = $admin } }
}

function Get-RunWarning([object[]]$Tools, [bool]$Elevated) {
    # Returns the text to confirm before running, or nothing when no confirmation is needed.
    $lines = @($Tools | Where-Object { $_.changes } | ForEach-Object { "- $($_.name): $($_.changes)" })
    if ($lines.Count) { $lines = @('These tools change this PC or an account:', '') + $lines + @('', 'Make sure the user has saved their work.') }
    if ($Elevated -and @($Tools | Where-Object { $_.needs -eq 'user' }).Count) {
        if ($lines.Count) { $lines += '' }
        $lines += "This window is running as administrator. Tools marked User session work best from the affected user's normal session."
    }
    $lines -join "`n"
}

function Get-LaunchArgument([string]$MenuScript, [object[]]$Tools, [string]$TicketId) {
    if ($TicketId -and $TicketId -notmatch '\A[A-Za-z0-9_-]{1,64}\z') {
        throw 'A ticket ID can only use letters, numbers, hyphens and underscores.'
    }
    $options = @($Tools | ForEach-Object { [int]$_.option }) -join ','
    $line = '-NoProfile -ExecutionPolicy RemoteSigned -File "{0}" -Option "{1}"' -f $MenuScript, $options
    if ($TicketId) { $line += ' -TicketId "{0}"' -f $TicketId }
    $line
}

function Get-RecentReport([string]$Directory, [string]$Search, [int]$First = 200) {
    if (-not (Test-Path -LiteralPath $Directory)) { return }
    Get-ChildItem -LiteralPath $Directory -File |
        Where-Object { $_.Extension -in '.txt', '.log', '.zip', '.html', '.csv', '.cab' } |
        Where-Object { -not $Search -or $_.Name.IndexOf($Search, [StringComparison]::OrdinalIgnoreCase) -ge 0 } |
        Sort-Object LastWriteTime -Descending |
        Select-Object -First $First |
        ForEach-Object {
            $size = if ($_.Length -ge 1MB) { '{0:N1} MB' -f ($_.Length / 1MB) } else { '{0:N0} KB' -f [Math]::Ceiling($_.Length / 1KB) }
            [pscustomobject]@{ Name = $_.Name; Path = $_.FullName; Modified = $_.LastWriteTime.ToString('g'); Size = $size }
        }
}
