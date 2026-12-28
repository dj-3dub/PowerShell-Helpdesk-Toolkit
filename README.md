<p align="center">
  <img src="docs/images/banner.svg" alt="PowerShell Helpdesk Toolkit: 55 options across network and VPN, identity, Microsoft 365, Windows health, devices, printing, and evidence" width="900">
</p>

<p align="center">
  <img alt="PowerShell 5.1 and 7+" src="https://img.shields.io/badge/PowerShell-5.1%20%7C%207%2B-5391FE?logo=powershell&logoColor=white">
  <img alt="Windows 10 and 11" src="https://img.shields.io/badge/Windows-10%20%7C%2011-0078D4?logo=windows&logoColor=white">
  <a href="https://github.com/dj-3dub/PowerShell-Helpdesk-Toolkit/actions/workflows/ci.yml"><img alt="CI status" src="https://github.com/dj-3dub/PowerShell-Helpdesk-Toolkit/actions/workflows/ci.yml/badge.svg?branch=main"></a>
  <img alt="Tested with Pester 5" src="https://img.shields.io/badge/tested%20with-Pester%205-4cc38a">
  <a href="LICENSE"><img alt="MIT license" src="https://img.shields.io/badge/license-MIT-lightgrey"></a>
</p>

A PowerShell toolkit for Tier 2/3 desktop support, with a desktop window and a text menu. Pick the kind of ticket, enter the ticket ID once, and get timestamped reports you can attach to it. Every tool is recorded in an audit log, and repairs keep a way back wherever user data is involved.

<p align="center">
  <img src="docs/images/window.svg" alt="Animated window: an analyst selects the Camera or headset ticket type, enters ticket INC10442 and selects Run. A console opens and reports that microphone access is off for desktop apps, with the setting to change." width="900">
  <br><sub>"Teams can't hear me", from ticket to cause. Illustration with sample data.</sub>
</p>

## Quick start

```powershell
git clone https://github.com/dj-3dub/PowerShell-Helpdesk-Toolkit.git
cd PowerShell-Helpdesk-Toolkit
Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope Process
```

Then start it whichever way suits the job. All three run the same tools, with the same prompts, safety checks and audit log.

| Start with | Command |
|---|---|
| **The window** | `.\Start-HelpdeskWindow.ps1` |
| **The text menu** | `.\scripts\Invoke-HelpdeskToolkit.ps1` |
| **Specific tools** | `.\scripts\Invoke-HelpdeskToolkit.ps1 -Option '37,10' -TicketId INC123` |

### The window

1. **Pick tools.** Choose a ticket type such as **Slow PC** or **Dock or monitor**, or tick tools yourself. Search with Ctrl+F.
2. **Enter a ticket ID** (optional). It's added to the reports of every tool that accepts one.
3. **Select Run.** The tools open in a PowerShell console, where you answer any questions.

Tools that change something are listed for you to confirm first. Tools marked **Admin** ask for permission and open in their own console, so start the window from the affected user's normal session. The **Reports** tab lists saved reports.

### The text menu

For when you're already in a console, or prefer the keyboard.

<p align="center">
  <img src="docs/images/demo.svg" alt="Animated terminal: an analyst runs option 41 for ticket INC10518. The report finds that BackupAgent.exe is using 71% of the CPU, the disk is busy 91% of the time, and the PC has not restarted for 19 days." width="900">
  <br><sub>Option 41 finding what is slowing a PC. Sample data.</sub>
</p>

> [!IMPORTANT]
> **Run each option in the right session.**
> - **System tools** (options 1, 4, 5, 11, 21, 22, 44, 45, 46, 49, 51, 52, 53, 54 and 55) need an **elevated** PowerShell for some or all of their work.
> - **User-profile repairs** (options 2, 3, 7, 9, 12, 49) change the profile of whoever runs PowerShell. Run them in the **affected user's own session**. They stop if the toolkit cannot verify that the PowerShell account matches the signed-in desktop user (option 49 skips the user's folders instead). Options 33, 42, 47, 51 and 53 also need that session, to read the user's own settings.

## What it covers

| | Area | Options | Typical tickets |
|---|---|---|---|
| 🌐 | **Network & VPN** | 4 · 10 · 14 · 16 · 22 · 29 · 35 · 37 | "VPN is up but nothing resolves", slow Wi-Fi, proxy/PAC problems, mapped drives, Citrix gateway reachability |
| 🔐 | **Identity** | 18 · 19 · 20 · 21 · 33 | Account lockouts and their source, AD unlock and password reset, repeated Microsoft 365 sign-in prompts |
| 📨 | **Microsoft 365 apps** | 2 · 3 · 8 · 9 · 12 · 51 | Broken Office apps, activation and add-ins, Teams cache, Outlook profile and OST rebuild, OneDrive sync, mailbox quota |
| 🖥️ | **Windows health** | 5 · 7 · 11 · 13 · 23 · 25 · 27 · 38 · 39 · 40 · 41 · 45 · 46 · 47 · 49 · 52 · 53 · 54 · 55 | Antivirus alerts, antivirus or firewall turned off, laptops that won't sleep or go flat in a bag, a Start menu, taskbar or search that won't work, slow PCs, missing desktops and files, crashes and blue screens, failed updates, low disk space and junk files, Intune and Autopilot, BitLocker, slow sign-ins, domain trust, "what changed?" |
| 🎧 | **Devices** | 42 · 43 · 44 · 48 | Finding a serial number and the right drivers, cameras, microphones and headsets, docks and monitors, battery wear and failing drives |
| 🖨️ | **Printing** | 1 · 31 | Stuck queues, spooler, ports and drivers |
| 📦 | **Evidence** | 6 · 50 + log viewers | A summary to paste into the ticket, one ZIP of logs for escalation; options 15, 17 and 24–36 (even numbers) reopen past reports |

<details>
<summary><b>See the full menu</b></summary>

```text
 1)  Reset printer subsystem
 2)  Reset Microsoft Teams cache
 3)  Reset Outlook profile
 4)  Repair network stack (DNS/Winsock/IP)
 5)  Diagnose Windows Update and optionally reset components
 6)  Collect helpdesk logs (ZIP)
 7)  Reset browser profiles (Chrome/Edge)
 8)  Check mailbox capacity and retention
 9)  Repair OneDrive sync (Soft/Reset + logs)
10)  VPN diagnostics (connectivity + routing)
11)  BitLocker health check (local machine)
12)  Outlook OST rebuild
13)  Endpoint pre-flight checks
14)  Network performance diagnostics (slow/intermittent)
15)  View Network Performance Logs
16)  Proxy diagnostics (WinINET/WinHTTP/PAC/WPAD)
17)  View Proxy Diagnostics Logs
18)  Identity: Sign-in health triage
19)  Identity: Unlock AD account
20)  Identity: Force AD password reset
21)  Identity: Find lockout source (best effort)
22)  Wi-Fi diagnostics bundle (slow/unstable wireless)
23)  Logon + GPO performance diagnostics
24)  View Logon + GPO Diagnostics Logs
25)  Endpoint delta (What changed?) report
26)  View Endpoint Delta Logs
27)  Startup delta (Scheduled Tasks / Startup entries / Services)
28)  View Startup Delta Logs
29)  File share / mapped drive diagnostics (SMB 445 + auth + mappings)
30)  View File Share Diagnostics Logs
31)  Print diagnostics (spooler/queue/ports/drivers/events)
32)  View Print Diagnostics Logs
33)  Microsoft 365 sign-in prompts (Entra and Outlook diagnostics)
34)  View Outlook Auth Prompt Logs
35)  VPN connected but nothing resolves (Internal DNS diagnostics)
36)  View Internal DNS Diagnostics Logs
37)  Citrix Gateway & M365 Endpoint Diagnostics
38)  Intune app install and Autopilot setup diagnostics
39)  Diagnose low free space on C:
40)  Crashes and blue screens
41)  What's slowing this PC now
42)  Camera, microphone and headset check
43)  Docks, monitors and USB devices
44)  Battery and drive health
45)  Repair Windows system files (DISM and SFC)
46)  Domain trust, clock and certificates
47)  Missing desktop, files or settings (Windows profile)
48)  Serial number and driver lookup
49)  Clear junk files (temp files and browser caches)
50)  Ticket summary to paste into a ticket
51)  Check Microsoft Office and optionally repair it
52)  Antivirus and firewall status
53)  Start menu, taskbar and search check and repair
54)  Sleep, wake and shutdown problems
55)  Turn antivirus and firewall back on
 Q)  Quit
```

</details>

## Where to start on a ticket

```mermaid
flowchart LR
    T([New ticket]) --> N{"Can the device reach<br/>Citrix and Microsoft 365?<br/><b>Option 37</b>"}
    N -- No --> NET["🌐 Network & VPN<br/>10 · 14 · 16 · 22 · 35"]
    N -- Yes --> I{"Sign-in prompts<br/>or lockouts?"}
    I -- Yes --> ID["🔐 Identity<br/>18 · 21 · 33, then 19 · 20"]
    I -- No --> S{"What is wrong?"}
    S -- "Slow or crashing" --> PC["🖥️ Windows health<br/>41 · 40 · 39, then 45"]
    S -- "Camera, dock or battery" --> DEV["🎧 Devices<br/>42 · 43 · 44"]
    S -- "An app or printer" --> APP["📨 🖨️ Apps & printing<br/>diagnose, then repair"]
    NET --> EV["📦 Evidence<br/>50 for the ticket, 6 to escalate"]
    ID --> EV
    PC --> EV
    DEV --> EV
    APP --> EV
```

Fix the network first: a broken connection makes every later check fail. Then rule out identity before resetting apps. The window's ticket types follow the same idea.

## Safe by default

- **Diagnostics are read-only.** Some offer extra remediation steps (DNS flush, WinHTTP reset, `net use` cleanup, `klist purge`) only if you say yes to a prompt. These are in options 14, 16, 22, 29 and 35. Option 16 only offers the WinHTTP reset when a WinHTTP proxy is set, shows it first, asks again and backs it up to a `.reg` file: many organisations set that proxy on purpose.
- **Some steps drop the network.** Option 4 and the Wi-Fi remediation in option 22 disconnect remote-control and RDP sessions for a moment. Option 4 asks before it starts, needs an elevated PowerShell, and always renews the IP address once it has released it.
- **Repairs change things:** options 1, 2, 3, 4, 7, 9, 12, 19, 20, 45 and 49, plus the repairs that options 5, 51, 53 and 55 offer after their reports. Make sure the user has saved their work. For executives or legal staff, check with their manager first.
- **Repairs keep a way back.** The Outlook profile is exported to a `.reg` file before removal, and firewall settings to a `.wfw` file before a reset. Policy settings are saved before option 55 removes them. OST files, browser profiles and `SoftwareDistribution` are renamed, not deleted. The exceptions are caches and junk files (options 2, 7 and 49), which are deleted for good.
- **Shared hosts are respected.** Apps are closed only in the current Windows session, so other users on a Citrix/RDS server keep working.
- **Preview first.** Run any repair script with `-WhatIf` to see what it would do.

Options 19 and 20 accept a username, UPN or `DOMAIN\user`. For a qualified name, the lookup and subsequent changes use the specified domain. Verify the distinguished name in the confirmation prompt before proceeding. If option 20 resets the password and the next-logon setting fails, the report and audit identify the completed reset. Verify the setting and retry only that step.

Option 6 exports System and Application events from the requested time window. If an event export fails, the ZIP name ends in `-partial.zip` and `CollectionErrors.txt` inside it identifies the affected channels.

Option 11 omits BitLocker recovery passwords from console output. To include them in a CSV, explicitly select that option during export or run the script with both `-ExportCsv` and `-IncludeRecoveryKeys`. On Windows the CSV is limited to your account, SYSTEM and Administrators before the passwords are written, and the export is recorded in the audit log. Delete the CSV once it is no longer needed.

## Audit trail

```mermaid
sequenceDiagram
    actor A as Analyst
    participant M as Window or menu
    participant S as Option script
    participant L as audit.log + Event Log
    A->>M: Select a tool
    M->>L: INFO  Started menu option N
    M->>S: Run with your answers
    S->>S: Diagnose / repair
    S-->>A: Report in out\HelpdeskLogs
    S->>L: What changed (repairs)
    M->>L: Outcome: returned · cancelled · failed
```

Entries go to `out\HelpdeskLogs\audit.log`, and also to the Windows **Application** log (source `PowerShellHelpdeskToolkit`) once that source is registered. Registering it needs admin rights, so do it once per machine in an elevated PowerShell:

```powershell
New-EventLog -LogName Application -Source PowerShellHelpdeskToolkit
```

Until then, non-elevated sessions (which the user-profile repairs need) show one warning and write to `audit.log` only. The account running the toolkit must be able to write to the `out` folder, so don't install it in a folder standard users can't write to. Anyone who can write to `out` can also edit `audit.log`; treat the event log as the copy you rely on. Each line records the time, severity, machine and analyst, script and action, and the outcome with any error details. This gives you a trail for ISO 27001, SOC 2 or client audit reviews.

<details>
<summary><b>Example audit log</b></summary>

```text
[2026-11-10 09:41:02] [INFO] [WS-FIN-0142\analyst] [Invoke-HelpdeskToolkit.ps1 / Invoke-RepairWindowsUpdate] Started menu option 5.
[2026-11-10 09:45:12] [INFO] [WS-FIN-0142\analyst] [Repair-WindowsUpdate.ps1 / RepairWindowsUpdate] Reset Windows Update components (stopped services, renamed SoftwareDistribution to SoftwareDistribution.old-20261110-094512, restarted services).
[2026-11-10 09:45:12] [INFO] [WS-FIN-0142\analyst] [Invoke-HelpdeskToolkit.ps1 / Invoke-RepairWindowsUpdate] Menu option 5 returned normally.
[2026-11-10 10:02:37] [ERROR] [WS-FIN-0142\adm-analyst] [Repair-OutlookOst.ps1 / RepairOutlookOst] Refused Outlook OST rebuild. | Details: Outlook OST rebuild would change the profile of CONTOSO\adm-analyst, but CONTOSO\jdoe is signed in to this session. Run it from CONTOSO\jdoe's own PowerShell session, without 'Run as different user'.
[2026-11-10 10:02:37] [ERROR] [WS-FIN-0142\adm-analyst] [Invoke-HelpdeskToolkit.ps1 / Invoke-OutlookOstRepair] Menu option 12 failed. | Details: Outlook OST rebuild would change the profile of CONTOSO\adm-analyst, but CONTOSO\jdoe is signed in to this session. Run it from CONTOSO\jdoe's own PowerShell session, without 'Run as different user'.
```

A normal return means the menu handler finished. Individual probe results, skipped steps and cancellations inside a script appear in its own report. Scripts run on their own (outside the menu) write audit entries only for the repairs they make.

</details>

## Scenario notes

<details>
<summary><b>🖥️ 🎧 Slow, crashing or misbehaving PCs (options 40-46)</b></summary>

Each report starts with its findings, then lists anything it could not check, then the evidence. All of these only read information, except option 45.

- **40, crashes and blue screens:** groups app crashes by app and faulting module, names common stop codes, and shows who or what requested each restart. Looks back 7 days by default.
- **41, what's slowing this PC now:** samples for 30 seconds, so run it while the PC is slow. For longer, run `.\scripts\Test-PerformanceNow.ps1 -Seconds 120`.
- **42, camera, microphone and headset:** run it in the affected user's own session, because privacy settings belong to the user. It can't see mute buttons, volume, or the device chosen inside Teams.
- **43, docks, monitors and USB:** lists device faults, connected displays, and devices that disconnected recently and are still missing.
- **44, battery and drive health:** elevate to include drive wear and error counters. Not every drive reports them.
- **45, repair Windows system files:** scans the component store, repairs it if needed, then runs SFC. Needs an elevated PowerShell, and may need Windows Update or WSUS for repair files. It stops first if Windows is waiting for a restart.
- **46, domain trust, clock and certificates:** elevate to test the trust, and connect to the office network or VPN first. It suggests fixes but doesn't make them.

</details>

<details>
<summary><b>🖥️ Missing desktop, files or settings (option 47)</b></summary>

Run it in the affected user's own session, before they sign out: Windows deletes a temporary profile at sign-out, along with anything saved in it. The report looks for:

- **Temporary or damaged profiles**, including ones Windows set aside with a `.bak` registry entry, and where the original files are.
- **Duplicate profile folders** such as `jdoe` and `jdoe.CONTOSO`, which can appear after a domain or Entra move.
- **Personal folders in the wrong place:** Desktop, Documents, Pictures and Downloads that point to a missing folder or unreachable server, or that are empty while OneDrive or the local profile has files.
- **Recent profile errors** in the Application log, 7 days back by default.

It only reads information, and it counts files without opening them. It doesn't repair the profile. Back up the user's folder before editing `ProfileList`.

</details>

<details>
<summary><b>🎧 Serial number and driver lookup (option 48)</b></summary>

Leave the serial number blank to read this PC. The report gives the maker, model, serial number, BIOS version and installed driver versions, and links to the maker's driver page. Devices that need a driver are listed with their hardware ID and a Microsoft Update Catalog search. To find the page for another PC, enter its serial number and maker.

Answer **Y** to open the maker's page with the serial number (or the model, for makers that search by model) on the clipboard, ready to paste. The toolkit doesn't send the serial number anywhere itself, and it doesn't download or install drivers. Pages are listed for Dell, Lenovo, HP, Microsoft Surface, ASUS, Acer, MSI and Dynabook.

</details>

<details>
<summary><b>📨 Check and repair Office (option 51)</b></summary>

The report shows the installed Office products, version, update channel, activation and COM add-ins. Nothing changes until you choose a repair:

- **Quick Repair** replaces damaged Office files. It usually takes a few minutes and works offline. Try it first.
- **Online Repair** removes Office and downloads it again. It can take an hour or more, needs 10 GB free and a reliable connection, and the user may have to sign in again.

Repairs need an elevated PowerShell. Activation and personal add-ins belong to the user, so if you elevate with a separate admin account, run the option once in the user's own session as well. Neither repair starts while an Office app is open in any session, because closing apps by force loses unsaved work.

Microsoft's repair window shows whether the repair worked. The toolkit waits for it to end but can't confirm the result, so open the affected app afterwards. A repair rarely fixes activation or a bad add-in: check those parts of the report first. Older MSI and Microsoft Store versions of Office are repaired from Windows Settings instead.

</details>

<details>
<summary><b>🖥️ Antivirus and firewall status (option 52)</b></summary>

Elevate to include Defender's detections and exclusions. The report covers:

- **Microsoft Defender:** whether it is protecting the PC, the age of its definitions, tamper protection and the last scans.
- **Other antivirus** registered with Windows. Defender normally steps back while another product is on, so that isn't reported as a problem. Windows Server doesn't keep this list.
- **Detections** from the last 30 days by default, including any that Defender didn't confirm as cleaned.
- **Exclusions**, with a warning for very broad ones such as a whole drive.
- **Firewall:** the settings that apply now for each network type, after Group Policy.

It only reads information. It doesn't scan, update definitions or remove threats. If it lists an active threat, disconnect the PC from the network and call the security team instead of cleaning it yourself: they may need the evidence. It reads only Defender's detections, so check another product's own console for its history.

</details>

<details>
<summary><b>🖥️ Turn antivirus and firewall back on (option 55)</b></summary>

If you don't know why protection is off, tell the security team first: malware can turn it off. The option shows the current state, then offers repairs. They need an elevated PowerShell.

- **T, turn on:** turns on Defender's real-time protection and Windows Firewall where they are off. Firewall rules and Defender exclusions are kept. If another antivirus or firewall is active, Windows' own is left alone.
- **P, remove the policy:** offered only when policy settings turn protection off and no organization manages the PC. It removes just those settings, including the copy that `gpedit.msc` keeps, then does the same as **T**. The old settings are saved next to the report.
- **D, reset the firewall to defaults:** removes every custom rule, so try **T** first. The old settings are saved next to the report, and the report shows the command that restores them. It won't run on Windows Server, where roles depend on their rules.

The report checks the result instead of assuming it worked. If a policy keeps protection off, it names the exact setting. On a PC that is joined to a domain or Microsoft Entra, enrolled in Intune, or managed by Configuration Manager or Defender for Endpoint, change the policy there. The toolkit won't remove it, because it's probably deliberate and would come back.

Over Remote Desktop, **T** and **P** won't turn on the firewall unless a built-in Remote Desktop rule is on, and **D** doesn't run, because either could end your session. Other remote-control tools aren't detected, so check that theirs is allowed first.

</details>

<details>
<summary><b>🖥️ Start menu, taskbar and search (option 53)</b></summary>

Run it in the affected user's own session. The report checks the services and app packages behind the Start menu and search, recent crashes, updates waiting for a restart, and apps such as ExplorerPatcher or Start11 that often break the taskbar after a Windows update. Then choose:

- **E, restart Explorer:** restarts the taskbar and Start menu in this session. File Explorer windows close and file copies in progress stop, so ask the user first. Other apps stay open.
- **S, restart Windows Search:** needs an elevated PowerShell. It won't enable a service that is disabled, because that may be on purpose.
- **R, rebuild the search index:** opens Indexing Options, where you choose **Advanced**, then **Rebuild**. A rebuild can take up to 24 hours, and Windows and Outlook searches can miss items until it finishes.

The toolkit doesn't reinstall Start menu packages. If one is missing, follow [Microsoft's Start menu guide](https://learn.microsoft.com/en-us/troubleshoot/windows-client/shell-experience/troubleshoot-start-menu-errors).

</details>

<details>
<summary><b>🖥️ Sleep, wake and shutdown (option 54)</b></summary>

For a PC that won't sleep, wakes by itself, goes flat in a bag or shuts down slowly. Elevate for the full report, and run it while the problem is happening if you can: it only sees what is keeping the PC awake at that moment. The report covers:

- **Awake now:** the apps, drivers and services asking Windows to stay awake, and why.
- **Settings that apply:** idle sleep, the lid and power button, and wake timers, including any your organization sets by policy.
- **What woke it:** the sleep and wake history, 7 days back by default, with timers, scheduled tasks and network adapters.
- **Charge lost while asleep**, on PCs with Modern Standby. An elevated run also saves Windows' own sleep study next to the report.
- **Shutdown:** what delayed it, and whether Fast Startup means Windows hasn't fully restarted for days.

It only reads information. Before changing a wake setting, ask whether your organization uses Wake-on-LAN or overnight updates.

</details>

<details>
<summary><b>📦 Ticket summary (option 50)</b></summary>

Run it last, with the same ticket ID you used for the other tools. It puts one block of text on the clipboard, ready to paste:

- **Findings first:** low disk space, a restart that is needed or overdue, no usable network address, blue screens, sudden shutdowns, failed updates, and apps that keep crashing.
- **Key facts:** model, serial number, signed-in user, Windows version, last restart, memory, disk and IP addresses.
- **Work done:** toolkit options run on this PC, 24 hours back by default, and the reports saved for this ticket with their findings.

The list of options comes from the audit log, which doesn't record ticket IDs, so it can include work for another ticket. "Finished" means the tool ran to the end, not that it fixed the problem. The summary contains the user's name, serial number and IP addresses, so check it before sending it outside your organization.

</details>

<details>
<summary><b>🖥️ Low free space on C: (option 39)</b></summary>

Run on the affected Windows endpoint. The report flags C: when free space falls below either 10 GiB or 10%. It ranks common locations, including Windows temporary files, update downloads, crash dumps, the Recycle Bin, and the running user's default Downloads and Temp folders on C:. Run in the affected user's session to include their folders. The scan reads file metadata and skips linked and offline paths. Inaccessible or capped scans are labeled. Reported sizes are logical file sizes across selected locations.

For a ticket with different thresholds, run `.\scripts\Test-CDriveSpace.ps1 -TicketId INC123 -MinimumFreeGiB 20 -MinimumFreePercent 5`. Each location has a default limit of 20,000 entries, configurable with `-MaxEntriesPerLocation`. Findings appear on screen before the toolkit saves the report under `out\HelpdeskLogs`.

</details>

<details>
<summary><b>🖥️ Clear junk files (option 49)</b></summary>

Run it in the affected user's own session. Choose **P** first to see how much each location would free without deleting anything. It clears:

- **The user's Temp folder**, and `C:\Windows\Temp` when PowerShell is elevated. If a separate admin account is used, only `C:\Windows\Temp` is cleared.
- **Browser caches** for Chrome, Edge, Brave and Firefox, plus the Windows web cache. Passwords, bookmarks, cookies, history and extensions are kept. An open browser is skipped unless you agree to close it.

In the Temp folders it leaves files less than 24 hours old, and documents such as Word, Excel and PDF files: someone may have edited one opened from a ZIP. It also leaves Outlook's attachment folder, files in use, and anything behind a link. The Recycle Bin and Downloads are not touched; check those with the user. To change the age limit, run `.\scripts\Clear-JunkFiles.ps1 -MinimumAgeHours 72`. Add `-WhatIf` to preview.

</details>

<details>
<summary><b>🔐 Microsoft 365 sign-in prompts (option 33)</b></summary>

Run it in the affected employee's **non-elevated** session and enter their UPN or `DOMAIN\user`. The report shows the running account, device join state, and whether a Primary Refresh Token, Windows Hello key and workplace registration are present. A missing Hello key is normal where Hello is optional. An elevated or unverified session produces device findings only, with instructions to repeat the user check. Option 34 reopens the report.
[dsregcmd field reference](https://learn.microsoft.com/en-us/entra/identity/devices/troubleshoot-device-dsregcmd)

</details>

<details>
<summary><b>🖥️ Intune app installs and Autopilot setup (option 38)</b></summary>

On the affected device, enter an app name or Intune app ID and the approximate failure time (device-local). The report checks auto-enrollment history, the latest MDM event in the window, and matching records in the current Win32 app logs. The default window is the last 24 hours; with a time, it searches one hour either side. For a stalled setup, choose **S** to optionally collect an Autopilot CAB next to the report. Review the CAB's enrollment and configuration details before sharing it.
[Win32 app logs](https://learn.microsoft.com/en-us/intune/app-management/deployment/troubleshoot-win32) · [Autopilot setup troubleshooting](https://learn.microsoft.com/en-us/troubleshoot/mem/intune/device-enrollment/understand-troubleshoot-esp)

</details>

<details>
<summary><b>🖥️ Windows Update failures (option 5)</b></summary>

Enter an optional ticket ID and KB number. The report covers the latest matching install attempt, up to ten recent failed, partial or aborted attempts with HRESULTs, the update source, WSUS policy, pending restarts and free disk space. It examines the newest 200 history records. Read it before deciding whether to reset update components. The reset renames `SoftwareDistribution` to `SoftwareDistribution.old-<timestamp>`; delete that folder once updates install. For unattended collection, run `.\scripts\Test-WindowsUpdateHealth.ps1 -TicketId INC123`.
[Update history fields](https://learn.microsoft.com/en-us/windows/win32/api/wuapi/nn-wuapi-iupdatehistoryentry)

</details>

<details>
<summary><b>🔐 Account lockouts (option 21)</b></summary>

Searches the Security log for lockout (4740) and failed-logon (4625) events for one user and groups them by source computer and IP. Run it on a domain controller, ideally the PDC emulator, or on a machine that collects DC Security logs. On a busy DC, a long lookback can take a while.

</details>

## Requirements

| For | You need |
|---|---|
| **OS** | Windows 10 21H2+ or Windows 11; Windows Server 2019/2022 for server-side checks |
| **PowerShell** | Windows PowerShell 5.1 or PowerShell 7+ |
| **AD options (18–21)** | RSAT Active Directory module on the analyst's machine |
| **Mailbox option (8)** | An Exchange Online or Exchange Management Shell connection |

<details>
<summary><b>Project layout and known limitations</b></summary>

```text
Start-HelpdeskWindow.ps1       Desktop window
gui/                           Window layout, colors, tool list and presets
scripts/
  Invoke-HelpdeskToolkit.ps1   Interactive menu
  Common.ps1                   Audit logging, paths and shared helpers
  Test-*.ps1                   Diagnostics
  Repair-*.ps1, Reset-*.ps1,
  Clear-*.ps1                  Repairs
tests/                         Pester tests (simulated Windows commands)
docs/images/                   README images and the script that builds them
out/                           Reports, ZIPs, CSV exports and audit.log (git-ignored)
```

- The Citrix check assumes the gateway listens on TCP 443.
- Running several copies of the toolkit at once on one machine can interleave log writes.
- Older builds wrote some reports to `..\out\HelpdeskLogs` and CSV exports to `..\exports` (one folder above the repo). Those files stay there. BitLocker exports can contain recovery keys, so delete them when no longer needed.

</details>

## Testing

```powershell
Invoke-Pester ./tests
```

Needs Pester 5. The tests run in temporary folders with simulated Windows, AD and Exchange commands, so they also run on Linux. On PowerShell 7, a syntax check also uses PSScriptAnalyzer.

GitHub Actions runs the tests and PSScriptAnalyzer on every push to `main` and every pull request (`.github/workflows/ci.yml`). Analyzer errors fail the build; warnings are listed on the run without failing it.

After changing the menu, `gui/tools.json` or `gui/themes.json`, rebuild the README images with PowerShell 7: `./docs/images/Build-Images.ps1`. A test fails if the README or banner no longer matches the menu.

## Author

**Tim Heverin** · [LinkedIn](https://www.linkedin.com/in/tim-heverin/)

[MIT licensed](LICENSE).
