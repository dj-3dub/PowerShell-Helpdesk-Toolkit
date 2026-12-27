#requires -Version 7
<#
.SYNOPSIS
    Rebuilds the README images: banner.svg, window.svg and demo.svg.
.DESCRIPTION
    Tool names, presets and colors come from gui\tools.json and gui\themes.json, and the
    option count comes from the menu, so run this after changing any of them.
    The report text below is real tool output from made-up data.
.EXAMPLE
    ./docs/images/Build-Images.ps1
#>
[CmdletBinding()]
param([string]$OutputPath = $PSScriptRoot)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repo = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent
$catalog = Get-Content (Join-Path $repo 'gui/tools.json') -Raw | ConvertFrom-Json
$c = (Get-Content (Join-Path $repo 'gui/themes.json') -Raw | ConvertFrom-Json).Dark
$menu = Get-Content (Join-Path $repo 'scripts/Invoke-HelpdeskToolkit.ps1') -Raw
$optionCount = [regex]::Matches($menu, "(?m)^    '\d+' = 'Invoke-").Count
$sans = "'Segoe UI',system-ui,-apple-system,'Helvetica Neue',Arial,sans-serif"
$mono = "'Cascadia Mono','Cascadia Code',Consolas,'DejaVu Sans Mono',Menlo,monospace"
$inv = [cultureinfo]::InvariantCulture

function Esc([string]$Text) { [Security.SecurityElement]::Escape($Text) }
function Num([double]$Value) { $Value.ToString('0.##', $inv) }
function Get-TextWidth([string]$Text, [double]$Size) { $Text.Length * $Size * 0.53 }
function Split-Text([string]$Text, [int]$Columns) {
    $line = ''
    foreach ($word in $Text.Split(' ')) {
        if ($line -and ($line.Length + 1 + $word.Length) -gt $Columns) { $line; $line = $word }
        else { $line = if ($line) { "$line $word" } else { $word } }
    }
    $line
}
function Txt([double]$X, [double]$Y, [string]$Text, [string]$Fill, [double]$Size = 13, [string]$Extra = '') {
    "<text x=""$(Num $X)"" y=""$(Num $Y)"" fill=""$Fill"" font-size=""$(Num $Size)"" $Extra>$(Esc $Text)</text>"
}
function Box([double]$X, [double]$Y, [double]$W, [double]$H, [string]$Fill, [string]$Stroke = 'none', [double]$R = 6) {
    "<rect x=""$(Num $X)"" y=""$(Num $Y)"" width=""$(Num $W)"" height=""$(Num $H)"" rx=""$(Num $R)"" fill=""$Fill"" stroke=""$Stroke""/>"
}
# Shows an element from one time to another. Without animation, elements rest in the final frame.
function New-Timeline([double]$Length) { @{ Length = $Length; Css = [Text.StringBuilder]::new(); Next = 0 } }
function Show-During($Timeline, [double]$From, [double]$To, [string]$Content) {
    $id = "s$($Timeline.Next)"; $Timeline.Next++
    $a = Num (100 * $From / $Timeline.Length); $b = Num (100 * $To / $Timeline.Length)
    $last = $To -ge $Timeline.Length
    $frames = if ($From -le 0) { "0%{opacity:1}$b%{opacity:0}100%{opacity:0}" }
        elseif ($last) { "0%{opacity:0}$a%{opacity:1}100%{opacity:1}" }
        else { "0%{opacity:0}$a%{opacity:1}$b%{opacity:0}100%{opacity:0}" }
    $null = $Timeline.Css.Append(".$id{opacity:$(if ($last) { 1 } else { 0 });animation:$id $(Num $Timeline.Length)s steps(1,end) infinite}@keyframes $id{$frames}")
    "<g class=""$id"">$Content</g>"
}
function Write-Svg([string]$Name, [int]$W, [int]$H, [string]$Title, [string]$Description, [string]$Css, [string]$Body) {
    @"
<svg xmlns="http://www.w3.org/2000/svg" width="$W" height="$H" viewBox="0 0 $W $H" role="img" aria-labelledby="t d">
<title id="t">$(Esc $Title)</title>
<desc id="d">$(Esc $Description)</desc>
<style>text{font-family:$sans;white-space:pre}.m,.m text{font-family:$mono}.b{font-weight:600}$Css@media (prefers-reduced-motion:reduce){*{animation:none!important}}</style>
$Body
</svg>
"@ -replace "`r", '' | Set-Content -LiteralPath (Join-Path $OutputPath $Name) -Encoding utf8NoBOM
}

# --- Banner ---
$cards = @(
    @('Network & VPN', 'DNS · proxy · Wi-Fi · Citrix', 'Network', '8'), @('Identity', 'Unlock · lockouts · Entra', 'Identity', '5')
    @('Microsoft 365', 'Teams · Outlook · OneDrive', 'M365', '5'), @('Windows health', 'Crashes · speed · updates', 'Endpoint', '15')
    @('Devices', 'Headsets · docks · battery', 'Devices', '4'), @('Printing', 'Spooler · queues · drivers', 'Printing', '2')
    @('Evidence & logs', 'Ticket summary · ZIP bundles', 'Evidence', '11'), @('Window or menu', 'Same tools and audit log', 'Accent', '')
)
if (($cards | Where-Object { $_[3] } | ForEach-Object { [int]$_[3] } | Measure-Object -Sum).Sum -ne $optionCount) { throw "The banner counts do not add up to $optionCount options. Update `$cards." }
$body = @"
<defs><linearGradient id="bg" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="$($c.HeaderBg)"/><stop offset="1" stop-color="$($c.WindowBg)"/></linearGradient>
<radialGradient id="glow" cx=".12" cy="0" r=".7"><stop offset="0" stop-color="#2f7fd1" stop-opacity=".35"/><stop offset="1" stop-color="#2f7fd1" stop-opacity="0"/></radialGradient></defs>
<rect width="900" height="250" rx="14" fill="url(#bg)"/><rect width="900" height="250" rx="14" fill="url(#glow)"/>
<rect x="30" y="30" width="46" height="46" rx="9" fill="#012456" stroke="$($c.Accent)" stroke-opacity=".6"/>
<text x="41" y="61" class="m" fill="#fff" font-size="20" font-weight="700">&gt;_</text>
$(Txt 92 51 'PowerShell Helpdesk Toolkit' '#fff' 25 'font-weight="700"')
$(Txt 92 74 'Diagnose, repair and document Windows support tickets' $c.Muted 14.5)
$(Txt 870 51 "$optionCount options" $c.Accent 14 'text-anchor="end" class="b"')
"@
for ($i = 0; $i -lt $cards.Count; $i++) {
    $name, $detail, $color, $count = $cards[$i]
    $x = 30 + 213 * ($i % 4); $y = 108 + 66 * [Math]::Floor($i / 4)
    $body += "`n<rect x=""$x"" y=""$y"" width=""201"" height=""56"" rx=""10"" fill=""#fff"" fill-opacity="".05"" stroke=""#fff"" stroke-opacity="".10""/><rect x=""$x"" y=""$($y + 12)"" width=""4"" height=""32"" rx=""2"" fill=""$($c.$color)""/>"
    $body += (Txt ($x + 15) ($y + 24) $name $c.Text 14.5 'class="b"') + (Txt ($x + 15) ($y + 42) $detail $c.Muted 11.5)
    if ($count) { $body += Txt ($x + 190) ($y + 25) $count $c.$color 19 'text-anchor="end" font-weight="700"' }
}
Write-Svg 'banner.svg' 900 250 'PowerShell Helpdesk Toolkit' "$optionCount options for Windows support tickets: 8 network and VPN, 5 identity, 5 Microsoft 365, 15 Windows health, 4 devices, 2 printing, and 11 evidence and log options, in a window or a text menu." '' $body

# --- Window ---
$w = 980; $h = 720
$t = New-Timeline 15
$pick = 42; $presetName = 'Camera or headset'; $ticket = 'INC10442'
$clickPreset = 2.0; $typeFrom = 3.2; $clickRun = 5.4; $console = 6.0
$tool = $catalog.tools | Where-Object option -EQ $pick
$body = "<defs><clipPath id=""tools""><rect x=""0"" y=""56"" width=""$w"" height=""$($h - 116)""/></clipPath><clipPath id=""all""><rect width=""$w"" height=""$h"" rx=""8""/></clipPath></defs><g clip-path=""url(#all)"">"
$body += (Box 0 0 $w $h $c.WindowBg 'none' 0) + (Box 0 0 $w 56 $c.HeaderBg 'none' 0)
$body += (Box 16 12 32 32 '#012456' '#3A96DD' 7) + (Txt 23 33 '>_' '#fff' 14 'class="m" font-weight="700"')
$x = 56
foreach ($tab in 'Diagnose', 'Repair', 'Accounts', 'Reports') {
    $tabWidth = $tab.Length * 7.6 + 28; $on = $tab -eq 'Diagnose'
    $body += Txt ($x + $tabWidth / 2) 33 $tab $(if ($on) { $c.Text } else { $c.Muted }) 14 "text-anchor=""middle""$(if ($on) { ' class="b"' })"
    if ($on) { $body += Box $x 53 $tabWidth 3 $c.Accent 'none' 0 }
    $x += $tabWidth
}
$body += (Box 510 12 230 32 $c.CardBg $c.Line) + (Txt 521 32.5 'Search (Ctrl+F)' $c.Muted) + (Box 748 12 96 32 $c.CardBg $c.Line) + (Txt 796 32.5 'Light theme' $c.Text 13 'text-anchor="middle"')
$body += "<g stroke=""$($c.Muted)"" fill=""none""><path d=""M869 28h10M957 23l10 10M967 23l-10 10""/><rect x=""913"" y=""23"" width=""10"" height=""10""/></g>"
# Presets
$body += Txt 20 90 'Start from the ticket:' $c.Muted
$x = 160; $y = 70; $presetAt = $null
foreach ($preset in $catalog.presets) {
    $width = (Get-TextWidth $preset.name 13) + 30
    if ($x + $width -gt 960) { $x = 160; $y += 38 }
    $body += (Box $x $y $width 32 $c.CardBg $c.Line) + (Txt ($x + $width / 2) ($y + 20.5) $preset.name $c.Text 13 'text-anchor="middle"')
    if ($preset.name -eq $presetName) {
        $presetAt = @(($x + $width / 2), ($y + 20))
        $body += Show-During $t ($clickPreset - 0.4) ($clickPreset + 0.7) (Box $x $y $width 32 'none' $c.Accent)
    }
    $x += $width + 8
}
# Tools, in the same shortest-column order as the window
$top = $y + 48; $columns = @(20, 336, 652); $ys = @($top, $top, $top); $weight = @(0, 0, 0)
$body += '<g clip-path="url(#tools)">'
foreach ($category in $catalog.categories) {
    $tools = @($catalog.tools | Where-Object { $_.tab -eq 'Diagnose' -and $_.category -eq $category.name })
    if (-not $tools.Count) { continue }
    $col = 0
    foreach ($i in 1, 2) { if ($weight[$i] -lt $weight[$col]) { $col = $i } }
    $weight[$col] += $tools.Count + 1
    $x = $columns[$col]; $y = $ys[$col]
    $body += Txt ($x + 2) ($y + 20) $category.name $c.($category.accent) 15 'class="b"'
    $y += 32
    foreach ($item in $tools) {
        $lines = @(Split-Text $item.description 38)
        $needs = @{ admin = 'Admin'; user = 'User session' }[$item.needs]
        $height = 36 + 16 * $lines.Count + $(if ($needs) { 18 } else { 0 })
        $body += (Box $x $y 302 $height $c.CardBg $c.Line) + (Box ($x + 11) ($y + 11) 16 16 'none' $c.Muted 3)
        if ($item.option -eq $pick) {
            $body += Show-During $t $clickPreset ($clickRun + 0.3) ((Box $x $y 302 $height $c.CardOn $c.Accent) + (Box ($x + 11) ($y + 11) 16 16 $c.Accent $c.Accent 3) +
                "<path d=""M$($x + 14) $($y + 18.5)l3 3l5 -6"" stroke=""$($c.OnAccent)"" stroke-width=""2"" fill=""none""/>")
        }
        $body += Txt ($x + 37) ($y + 23) $item.name $c.Text 13.5 "class=""b""$(if ($item.name.Length -gt 33) { ' textLength="252" lengthAdjust="spacingAndGlyphs"' })"
        $lineY = $y + 40
        foreach ($line in $lines) { $body += Txt ($x + 37) $lineY $line $c.Muted 12; $lineY += 16 }
        if ($needs) { $body += Txt ($x + 37) ($lineY + 2) $needs $c.Warn 11.5 }
        $y += $height + 6
    }
    $ys[$col] = $y + 12
}
$body += '</g>'
# Footer
$footer = $h - 60
$body += (Box 0 $footer $w 60 $c.HeaderBg 'none' 0) + (Box 20 ($footer + 13) 190 34 $c.CardBg $c.Line)
$body += Show-During $t 0 $typeFrom (Txt 31 ($footer + 34.5) 'Ticket ID (optional)' $c.Muted)
for ($i = 1; $i -le $ticket.Length; $i++) {
    $from = $typeFrom + ($i - 1) * 0.13
    $body += Show-During $t $from $(if ($i -lt $ticket.Length) { $from + 0.13 } else { $t.Length }) (Txt 31 ($footer + 34.5) $ticket.Substring(0, $i) $c.Text)
}
$body += (Show-During $t 0 $clickPreset (Txt 226 ($footer + 26) 'Pick one or more tools' $c.Text 13 'class="b"')) +
    (Show-During $t $clickPreset ($clickRun + 0.3) (Txt 226 ($footer + 26) $tool.name $c.Text 13 'class="b"')) +
    (Show-During $t ($clickRun + 0.3) $t.Length (Txt 226 ($footer + 26) 'Started. Answer any questions in the PowerShell window.' $c.Text 13 'class="b"')) +
    (Txt 226 ($footer + 44) 'Running as CONTOSO\jdoe. Tools marked Admin will ask for permission.' $c.Muted)
$buttons = (Box 802 ($footer + 13) 64 34 $c.CardBg $c.Line) + (Txt 834 ($footer + 34.5) 'Clear' $c.Text 13 'text-anchor="middle"') + (Box 874 ($footer + 13) 86 34 $c.Accent) + (Txt 917 ($footer + 35) 'Run' $c.OnAccent 14 'text-anchor="middle" class="b"')
$body += "<g opacity="".45"">$buttons</g>" + (Show-During $t $clickPreset ($clickRun + 0.3) ((Box 800 ($footer + 11) 162 38 $c.HeaderBg) + $buttons))
# Console
$cx = 118; $cy = 176; $columnsWide = 98
$rows = @(
    @(0.3, ''), @(0.3, '=== Option 42 (1 of 1) ===', '#3a96dd'), @(0.3, "Ticket ID: $ticket")
    @(1.3, 'Camera, microphone and headset check on WS-FIN-0142 at 2026-12-27 09:41:00'), @(1.3, "Ticket: $ticket"), @(1.3, ''), @(1.3, 'Findings')
    @(1.3, '- Microphone access is off for desktop apps. Turn it on in Settings > Privacy & security > Microphone.', '#ffffff', 'find'), @(1.3, '')
    @(1.3, 'Running as: CONTOSO\jdoe'), @(1.3, '    ⋮', '#767676'), @(1.3, 'Each microphone'), @(1.3, '  Ready      Headset Microphone (Jabra Evolve2 65)'), @(1.3, '    ⋮', '#767676')
    @(1.3, 'Report saved to out\HelpdeskLogs\AudioVideo_WS-FIN-0142_20261227-094100_3d953822_INC10442.txt'), @(1.3, ''), @(1.3, 'Finished. Reports are in out\HelpdeskLogs', '#16c60c')
)
$inner = "<rect x=""$($cx - 6)"" y=""$($cy - 2)"" width=""756"" height=""388"" rx=""12"" fill=""#000"" opacity="".45""/>" + (Box $cx $cy 744 376 '#0c0c0c' '#3b3b3b' 8)
$inner += "<path d=""M$cx $($cy + 32)v-24a8 8 0 0 1 8 -8h728a8 8 0 0 1 8 8v24z"" fill=""#202020""/>" + (Txt ($cx + 14) ($cy + 21) 'Windows PowerShell' '#ccc' 12.5)
$body += Show-During $t $console $t.Length $inner
$y = $cy + 40
foreach ($row in $rows) {
    $color = if ($row.Count -gt 2) { $row[2] } else { '#cccccc' }
    $lines = @(if ($row[1].Length -gt $columnsWide) { Split-Text $row[1] $columnsWide } else { $row[1] })
    if ($row.Count -gt 3) { $body += Show-During $t ($console + 2.4) $t.Length (Box ($cx + 8) ($y + 2) 728 (17 * $lines.Count + 4) '#F0A35E" fill-opacity=".22' '#F0A35E' 4) }
    foreach ($line in $lines) {
        if ($line) { $body += Show-During $t ($console + $row[0]) $t.Length (Txt ($cx + 14) ($y + 15) $line $color 12 'class="m"') }
        $y += 17
    }
}
# Pointer
$stops = @(@(0, 600, 420), @(0.8, 600, 420), @(($clickPreset - 0.4), $presetAt[0], $presetAt[1]), @(($clickPreset + 0.5), $presetAt[0], $presetAt[1]),
    @(($typeFrom - 0.2), 150, ($footer + 32)), @(($clickRun - 0.9), 150, ($footer + 32)), @(($clickRun - 0.2), 917, ($footer + 34)), @($t.Length, 917, ($footer + 34)))
$frames = -join ($stops | ForEach-Object { "$(Num (100 * $_[0] / $t.Length))%{transform:translate($(Num $_[1])px,$(Num $_[2])px)}" })
$null = $t.Css.Append(".ptr{transform:translate(917px,$($footer + 34)px);animation:ptr $($t.Length)s ease-in-out infinite}@keyframes ptr{$frames}")
foreach ($click in $clickPreset, $clickRun) { $body += Show-During $t $click ($click + 0.25) "<g class=""ptr""><circle r=""15"" fill=""#fff"" opacity="".35""/></g>" }
$body += '<g class="ptr"><path d="M0 0v17l4.2 -3.8l2.8 6.4l3 -1.3l-2.8 -6.2h5.8z" fill="#fff" stroke="#000"/></g></g>'
Write-Svg 'window.svg' $w $h 'Helpdesk Toolkit window' "An analyst selects the Camera or headset ticket type, enters ticket $ticket and selects Run. A PowerShell console opens and reports that microphone access is off for desktop apps, with the setting to change. Illustration with sample data." $t.Css.ToString() $body

# --- Terminal ---
$menuLine = @{}
foreach ($match in [regex]::Matches($menu, 'Write-Host "([ \d]\d\)  .+)"')) { $menuLine[$match.Groups[1].Value.Substring(0, 2).Trim()] = $match.Groups[1].Value }
$cyan = '#3a96dd'; $grey = '#767676'; $typed = '#f2f2f2'
$rows = [Collections.Generic.List[object]]::new()
function Add-Row([double]$At, [string]$Text, [string]$Color = '#cccccc', [string]$Answer = '', [bool]$Mark = $false) { $rows.Add(@{ At = $At; Text = $Text; Color = $Color; Answer = $Answer; Mark = $Mark }) }
Add-Row 0 'PS C:\Tools\PowerShell-Helpdesk-Toolkit> ' '#cccccc' '.\scripts\Invoke-HelpdeskToolkit.ps1'
foreach ($line in ('=' * 42), '   Helpdesk Automation Toolkit (PowerShell)', ('=' * 42)) { Add-Row 1.2 $line $cyan }
foreach ($n in 1..3) { Add-Row 1.2 $menuLine["$n"] }
Add-Row 1.2 "     ⋮   options 4-39: network, VPN, identity, Microsoft 365, updates, printing..." $grey
foreach ($n in 40..$optionCount) { Add-Row 1.2 $menuLine["$n"] }
Add-Row 1.2 ' Q)  Quit'; Add-Row 1.2 ''
Add-Row 2.4 'Select an option: ' '#cccccc' '41'
Add-Row 3.4 'Ticket ID (optional): ' '#cccccc' 'INC10518'
Add-Row 4.2 'Sampling for 30 seconds. Leave the slow app open and carry on using the PC.'
$report = @'
What is slowing this PC (30 second sample) on WS-FIN-0142 at 2026-12-27 09:41:30
Ticket: INC10518

Findings
*- CPU is busy (96% average). Using most: BackupAgent.exe, chrome.exe, ms-teams.exe.
*- The disk is busy 91% of the time. Most reads and writes: BackupAgent.exe, MsMpEng.exe, SearchIndexer.exe.
*- BackupAgent.exe is using 71% of the whole CPU.
*- The PC has not restarted for 19 days. Restart it before deeper work.

CPU: 96% average, 99% peak across 8 logical processors
Memory: 5,240 MB free of 16,384 MB; 61% of the commit limit used
Disk: active 91% of the time
Last restart: 2026-12-08 08:12 (19 days ago)

Most CPU, by app (number of processes)
      71.0 %     BackupAgent.exe (1)
       9.0 %     chrome.exe (1)
       6.1 %     ms-teams.exe (1)
     ⋮   more apps, then memory, reads and writes
Report saved to out\HelpdeskLogs\PerformanceNow_WS-FIN-0142_20261227-094130_d6bec5fe_INC10518.txt
Press Enter to continue...:
'@ -replace "`r", ''
foreach ($line in $report.Split("`n")) {
    $mark = $line.StartsWith('*')
    $line = $line.TrimStart('*')
    # Splitting drops leading spaces, so split only the lines that need it.
    foreach ($part in @(if ($line.Length -gt 104) { Split-Text $line 104 } else { $line })) {
        Add-Row 6.6 $part $(if ($mark) { '#ffffff' } elseif ($line.Contains('⋮')) { $grey } else { '#cccccc' }) '' $mark
    }
}
$t = New-Timeline 17
$capacity = 25; $step = 19
$body = "<defs><clipPath id=""screen""><rect y=""40"" width=""900"" height=""490""/></clipPath></defs>" + (Box 0 0 900 536 '#0c0c0c' 'none' 10)
$body += '<path d="M0 36v-26a10 10 0 0 1 10 -10h880a10 10 0 0 1 10 10v26z" fill="#202020"/>' + (Box 14 7 176 29 '#0c0c0c') + (Txt 30 26 'Windows PowerShell' '#ccc' 12.5)
$body += '<g stroke="#ccc" fill="none"><path d="M790 19h10M870 14l10 10M880 14l-10 10"/><rect x="830" y="14" width="10" height="10"/></g><g clip-path="url(#screen)"><g class="buf m">'
$scroll = [ordered]@{ '0' = 0 }
for ($i = 0; $i -lt $rows.Count; $i++) {
    $row = $rows[$i]; $y = 58 + $i * $step
    if ($i -ge $capacity) { $scroll[(Num (100 * $row.At / $t.Length))] = -($i - $capacity + 1) * $step }
    if ($row.Mark) { $body += Show-During $t 7.8 $t.Length "<rect x=""14"" y=""$($y - 14)"" width=""872"" height=""19"" fill=""#F0A35E"" fill-opacity="".20""/>" }
    $answer = ''
    if ($row.Answer) {
        $answerColor = if ($i) { $typed } else { '#f9f1a5' }
        $answer = "<tspan fill=""$answerColor"">$(Esc $row.Answer)</tspan>"
    }
    $content = "<text x=""22"" y=""$y"" font-size=""13.5""><tspan fill=""$($row.Color)"">$(Esc $row.Text)</tspan>$answer</text>"
    $body += if ($row.At) { Show-During $t $row.At $t.Length $content } else { $content }
}
$final = @($scroll.Values)[-1]
$frames = -join ($scroll.GetEnumerator() | ForEach-Object { "$($_.Key)%{transform:translateY($($_.Value)px)}" })
$null = $t.Css.Append(".buf{transform:translateY(${final}px);animation:buf $($t.Length)s steps(1,end) infinite}@keyframes buf{${frames}100%{transform:translateY(${final}px)}}")
Write-Svg 'demo.svg' 900 536 'Helpdesk Toolkit text menu' 'An analyst runs option 41 from the text menu with ticket INC10518. The report finds that BackupAgent.exe is using most of the CPU and disk, and that the PC has not restarted for 19 days. Sample data.' $t.Css.ToString() ($body + '</g></g>')
