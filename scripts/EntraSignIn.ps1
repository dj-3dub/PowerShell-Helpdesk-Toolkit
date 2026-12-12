# Helpers for the local dsregcmd /status report.
function Get-EntraRunContext {
    $account = $null
    $upn = $null
    $elevated = $null
    try {
        $identity = [System.Security.Principal.WindowsIdentity]::GetCurrent()
        $account = $identity.Name
        $principal = [System.Security.Principal.WindowsPrincipal]::new($identity)
        $elevated = $principal.IsInRole([System.Security.Principal.WindowsBuiltInRole]::Administrator)
    } catch {
        Write-Verbose "Windows account or elevation unavailable: $($_.Exception.Message)"
    }
    try {
        $value = whoami.exe /upn 2>$null
        if ($LASTEXITCODE -eq 0 -and $value) { $upn = ([string]$value).Trim() }
    } catch {
        Write-Verbose "User principal name unavailable: $($_.Exception.Message)"
    }
    [pscustomobject]@{ Account = $account; Upn = $upn; Elevated = $elevated }
}

function Get-EntraSignInSummary {
    param([string[]]$StatusLines, $Context, [string]$AffectedUser)

    $fields = @{}
    foreach ($line in $StatusLines) {
        if ($line -match '^\s*(AzureAdJoined|DomainJoined|EnterpriseJoined|WorkplaceJoined|AzureAdPrt|NgcSet)\s*:\s*(YES|NO)\s*$') {
            $fields[$Matches[1]] = $Matches[2].ToUpperInvariant()
        }
    }

    $join = 'Unknown'
    if ($fields['AzureAdJoined'] -eq 'YES') {
        $join = 'Microsoft Entra joined'
        if ($fields['DomainJoined'] -eq 'YES') { $join = 'Microsoft Entra hybrid joined' }
    } elseif ($fields['AzureAdJoined'] -eq 'NO') {
        $join = 'Not Microsoft Entra joined'
        if ($fields['DomainJoined'] -eq 'YES') { $join += ' (AD domain joined)' }
        if ($fields['EnterpriseJoined'] -eq 'YES') { $join += ' (on-premises DRS joined)' }
    }
    "Device join: $join"

    $runner = if ($Context.Account) { $Context.Account } else { 'Unknown' }
    $target = if ($AffectedUser) { $AffectedUser.Trim() } else { 'Unspecified' }
    $elevation = if ($null -eq $Context.Elevated) { 'unknown' } elseif ($Context.Elevated) { 'yes' } else { 'no' }
    "Running account: $runner (elevated: $elevation)"
    "Affected account: $target"
    if ($null -eq $Context.Elevated -or $Context.Elevated -or -not $AffectedUser -or
        $target -notin @($Context.Account, $Context.Upn)) {
        'Affected-user PRT, Windows Hello and workplace registration: Unknown (user context unverified).'
        'Next step: run option 33 in the affected user''s non-elevated session and enter their DOMAIN\user or UPN.'
        return
    }

    $states = @{ YES = 'Present'; NO = 'Absent' }
    foreach ($field in 'AzureAdPrt','NgcSet','WorkplaceJoined') {
        $label = @{ AzureAdPrt = 'Primary Refresh Token (PRT)'; NgcSet = 'Windows Hello key'; WorkplaceJoined = 'Workplace registration' }[$field]
        $state = if ($fields.ContainsKey($field)) { $states[$fields[$field]] } else { 'Unknown' }
        "${label}: $state"
    }
    if (-not $fields.ContainsKey('AzureAdPrt')) {
        'Next step: inspect the dsregcmd SSO State section for a missing or unreadable AzureAdPrt field.'
    } elseif ($fields['AzureAdPrt'] -eq 'NO') {
        'Next step: confirm the expected device join state and inspect SSO State for the last PRT attempt, timestamp and error.'
    } else {
        'Next step: record the app and prompt time. If prompts persist, correlate the attempt with the Entra sign-in log.'
    }
}
