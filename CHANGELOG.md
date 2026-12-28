# Changelog

Notable changes to the PowerShell Helpdesk Toolkit. The project has no version numbers yet, so entries are grouped by the date they reached `main`. The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/).

Changes marked **Behaviour change** may affect scripts or habits that relied on the old behaviour.

## Unreleased

### Added
- **Option 40: crashes and blue screens.** Stop codes, unexpected shutdowns, requested restarts, hardware errors, and app crashes grouped by faulting module.
- **Option 41: what's slowing this PC now.** Samples CPU, memory and disk use and names the apps responsible.
- **Option 42: camera, microphone and headset.** Device faults, disabled microphones, privacy settings and audio services.
- **Option 43: docks, monitors and USB devices.** Device faults, connected displays and recent disconnects.
- **Option 44: battery and drive health.** Battery wear, drive health, wear and error counters, and disk errors in the System log.
- **Option 45: repair Windows system files.** Runs DISM and SFC after a confirmation, and explains the result.
- **Option 46: domain trust, clock and certificates.** Tests the domain trust and clock, and lists expired or expiring certificates.
- **Option 47: missing desktop, files or settings.** Finds temporary, damaged and duplicate Windows profiles, personal folders that point somewhere unavailable, and recent profile errors.
- **Option 48: serial number and driver lookup.** Shows the serial number, model and installed drivers, links to the maker's driver page, and looks up devices that need a driver.
- **Option 49: clear junk files.** Clears temporary files, the Windows web cache and the Chrome, Edge, Brave and Firefox caches, with a preview. Keeps recent files, documents and browser data such as passwords.
- **Option 50: ticket summary.** Gathers the PC, user, Windows version, last restart, disk, network, recent crashes, toolkit options run, and findings from the ticket's saved reports into one block, and copies it for pasting.
- **Option 51: check and repair Office.** Shows the Office version, update channel, activation and add-ins, then offers a Quick or Online Repair. It won't start while an Office app is open.
- **Option 52: antivirus and firewall status.** Shows Microsoft Defender's state, definitions, recent detections and exclusions, other antivirus, and the active firewall profiles.
- **Option 53: Start menu, taskbar and search.** Checks their services, app packages and crashes, then offers to restart Explorer or Windows Search, or opens Indexing Options for a rebuild.
- **Option 54: sleep, wake and shutdown.** Shows what keeps a PC awake or wakes it, the power settings that apply, charge lost while asleep, slow shutdowns, and whether Fast Startup is hiding a long uptime.
- **Option 55: turn antivirus and firewall back on.** Turns on Microsoft Defender and Windows Firewall where they are off, and checks that it worked. On a PC that no organization manages, it can remove policy settings that turn them off. Can also reset the firewall to its defaults after saving a copy.
- **Desktop window.** `Start-HelpdeskWindow.ps1` adds tabs, search, ticket presets, light and dark themes and a report list on top of the existing menu options.
- `Invoke-HelpdeskToolkit.ps1 -Option '14,16' -TicketId INC123` runs menu options in order without showing the menu.
- `LICENSE` file (MIT), matching the licence stated in the README.

### Changed
- Reorganised the README around the window, the text menu and the new tools, with a new banner and two new animations. `docs/images/Build-Images.ps1` rebuilds the images, and a test checks that the README and banner match the menu.
- Rewrote this changelog. The previous one described a different project.

### Fixed
- **Option 4 (network stack repair)** no longer stops when `netsh int ip reset` exits with an error, which is common on Windows 10 and 11 when one protected registry key denies access. It releases and renews the IP address, then finishes with a short note. Any other TCP/IP reset failure is shown as a warning with netsh's explanation.

## 2026-12-13

### Added
- **Option 39: low free space on C:.** Reports capacity, flags configurable free-space thresholds (default 10 GiB and 10%), and ranks common locations by size. Incomplete scans are labelled, and results are shown before the report is saved, so they stay visible on a full disk. ([#7])
- **Continuous integration.** GitHub Actions runs the Pester tests (Pester 5.7.1) and PSScriptAnalyzer on every push to `main` and every pull request. Analyzer errors fail the build; warnings are listed. ([#9])

### Changed
- **Behaviour change: option 4 (network stack repair)** now asks before starting, warns that remote-control and RDP sessions will drop, and needs an elevated PowerShell. Once it has released the IP address it always renews it. Release and renew errors are recorded as warnings instead of stopping the repair, because either fails when any one adapter does. ([#8])
- **Behaviour change: option 16 (proxy diagnostics)** no longer resets the WinHTTP proxy automatically. It offers the reset only when a WinHTTP proxy is set, shows it, asks again, and backs it up to a `.reg` file first. If the backup fails, the proxy is left unchanged. ([#8])
- Option 22 (Wi-Fi diagnostics) warns that its remediation briefly drops Wi-Fi and remote sessions. ([#8])
- When the event log source isn't registered, the audit log warns once per session with the fix instead of on every action. The README explains the one-time registration and the permissions the `out` folder needs. ([#8])
- BitLocker recovery key exports (option 11) are limited to the current account, SYSTEM and Administrators before the keys are written, and each export is recorded in the audit log without the keys. ([#8])
- **Behaviour change:** user-profile repairs (options 2, 3, 7, 9 and 12) now stop when the account running PowerShell or the signed-in desktop user can't be verified. They previously warned and continued. ([#6])
- `DOMAIN\user` accounts are looked up in that domain, and unlocks and password resets are made there. The confirmation prompt shows the resolved account. ([#6])
- Option 6 collects System and Application events with `Get-WinEvent`. If a channel can't be exported, the ZIP is still saved, named `-partial.zip`, with `CollectionErrors.txt` listing what failed. ([#6])

### Fixed
- Option 20 now reports a completed password reset separately from a failed "change password at next logon" setting, so the audit log shows the reset happened. ([#6])
- BitLocker recovery passwords appear only in an explicitly requested CSV export, never on screen. ([#6])

## 2026-12-12

### Added
- **Option 38: Intune app install and Autopilot setup diagnostics.** Collects local enrollment and app installation evidence around a reported failure, with an optional Autopilot diagnostic CAB for stalled setups. ([#2])
- **Option 5 diagnoses Windows Update first.** It saves update history, HRESULTs, restart indicators, disk space and update source before offering a component reset. ([#2])
- **Option 33 interprets Entra sign-in state.** It summarises Entra join state and explains PRT, Windows Hello and workplace registration results. ([#2])
- Pester test suite covering repairs, diagnostics, menu auditing and the fixes below. ([#1], [#2], [#3], [#4])
- README redesign: banner, animated demo, coverage table, triage and audit diagrams, and expandable reference sections. ([#5])

### Changed
- **Behaviour change: user-profile repairs are limited to the signed-in user's session.** Outlook, browsers and OneDrive are closed only in the current Windows session, so other users on Citrix/RDS hosts keep working. Teams, Outlook, browser, OneDrive and OST repairs refuse to run when PowerShell runs as a different account from the signed-in user. ([#4])
- **Behaviour change: option 5's reset renames `SoftwareDistribution`** to `SoftwareDistribution.old-<timestamp>` instead of deleting it, keeping the update history. ([#4])
- **Behaviour change: OST rebuild (option 12)** closes Outlook first, skips any OST whose backup fails, and reports partial failures as warnings. The `-Mode` parameter and scanpst modes were removed, because Microsoft supports scanpst for PST files, not OST files. The menu's backup copy now defaults to No; the renamed OST is kept either way. ([#4])
- **Behaviour change: CSV exports moved into `out\`.** BitLocker and mailbox exports moved from `exports\` to `out\BitLocker` and `out\Mailboxes`. Earlier versions could write an `exports\` folder one level above the repo; it may contain BitLocker recovery keys and should be deleted. ([#3])
- Every numbered menu action is audited as started, returned, cancelled or failed, and audit file write failures are shown. ([#1])
- Teams cache reset clears only classic and new Teams cache contents, keeping the installation and the meeting add-in. ([#1])

### Fixed
- The BitLocker, preflight, mailbox and VPN scripts wrote output outside the repo. ([#3])
- 32-bit Program Files paths didn't resolve, which broke restarting Edge and finding OneDrive and 32-bit Office. ([#3])
- The lockout source search could miss the target user's events on a busy domain controller. ([#3])
- AD lookups failed for UPNs and `DOMAIN\user`. ([#3])
- Running option 20 with `-WhatIf` still changed "change password at next logon". ([#3])
- An ERROR audit entry stopped the calling script, skipping its cleanup. ([#3])
- Successful Citrix and Microsoft 365 TCP probes were reported as failures when ping timing wasn't available. ([#1])
- SMB cleanup now validates the server name before calling `net.exe`. ([#1])
- Restored the SMB and printer probes, and Windows PowerShell 5.1 compatibility for the mailbox and SMB diagnostics. ([#1])

## 2026-06-22

### Added
- **Option 37: Citrix Gateway and Microsoft 365 endpoint diagnostics.**
- Shared `Common.ps1` with an audit log in `out\HelpdeskLogs\audit.log`, also written to the Windows Application event log.

### Changed
- Repairs gained error handling and audit entries.
- README rewritten with enterprise usage guidance.

## 2025-12-16

### Added
- First release: an interactive menu with 36 options covering printing, Teams, Outlook and OST, OneDrive, browsers, network, VPN, proxy, Wi-Fi, DNS, file shares, BitLocker, Windows Update, AD unlock and password reset, lockout source, logon and GPO performance, and "what changed?" reports. Reports are saved to `out\HelpdeskLogs`.

[#1]: https://github.com/dj-3dub/PowerShell-Helpdesk-Toolkit/pull/1
[#2]: https://github.com/dj-3dub/PowerShell-Helpdesk-Toolkit/pull/2
[#3]: https://github.com/dj-3dub/PowerShell-Helpdesk-Toolkit/pull/3
[#4]: https://github.com/dj-3dub/PowerShell-Helpdesk-Toolkit/pull/4
[#5]: https://github.com/dj-3dub/PowerShell-Helpdesk-Toolkit/pull/5
[#6]: https://github.com/dj-3dub/PowerShell-Helpdesk-Toolkit/pull/6
[#7]: https://github.com/dj-3dub/PowerShell-Helpdesk-Toolkit/pull/7
[#8]: https://github.com/dj-3dub/PowerShell-Helpdesk-Toolkit/pull/8
[#9]: https://github.com/dj-3dub/PowerShell-Helpdesk-Toolkit/pull/9
