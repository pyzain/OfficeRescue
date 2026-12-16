# What OfficeRescue checks

This list is generated from the source (`python3 tools/make_check_list.py`), so it matches the code.
Severity: **Critical** and **Fail** are problems that usually explain a failed install, **Warn** is worth knowing,
**Info** is context, **Pass** is a check that came out fine. A finding marked "stops the install" blocks `Auto`, `Clean` and `Install`
until it is fixed (or you press "Try anyway" / use `-Force`).

112 findings in 15 checks.

## Tool environment

| Id | Level | What it means | Stops the install |
| --- | --- | --- | --- |
| `ENV.NOTADMIN` | Warn | Not running as administrator |  |
| `ENV.32BIT` | Warn | Running in a 32-bit PowerShell on 64-bit Windows |  |
| `ENV.ZIPPATH` | Fail | OfficeRescue is running from inside a ZIP file | yes |
| `ENV.SYNCPATH` | Warn | The work folder is inside a cloud-sync folder |  |
| `OFFICE.APPS.OPEN` | Info | Office programs are open: ..., |  |
| `ENV.OTHERUSER` | Info | Elevated under a different account than the logged-on user |  |

## Windows version, edition and policy

| Id | Level | What it means | Stops the install |
| --- | --- | --- | --- |
| `OS.DOMAIN` | Info | Computer is joined to a domain |  |
| `OS.TOOOLD` | Critical | Windows build ... is too old for current Office installers | yes |
| `OS.WIN10` | Warn | Windows 10 is past its mainstream support date (14 Oct 2025) |  |
| `OS.ARM10` | Warn | Windows 10 on an Arm-based PC |  |
| `OS.ARM` | Info | Arm-based PC |  |
| `OS.SERVER` | Info | Windows Server detected |  |
| `OS.LTSC` | Info | Windows LTSC edition |  |
| `OS.SMODE` | Critical | Windows is in S mode | yes |
| `SEC.SAC` | Info | Smart App Control is on |  |
| `OS.WIN11` | Pass | Windows 11 (supported by every current Office edition) |  |

## Hardware: CPU, memory, disks, health

| Id | Level | What it means | Stops the install |
| --- | --- | --- | --- |
| `HW.RAM.LOW` | Fail | Only ... GB of RAM |  |
| `HW.RAM.LOW` | Warn | Low RAM: ... GB |  |
| `HW.PAGEFILE.NONE` | Warn | No pagefile configured on a low-memory PC |  |
| `HW.VOLUME.COMPRESSED` | Warn | Volume ... uses NTFS compression |  |
| `HW.DISK.LOW` | Fail | System drive has only ... GB free | yes |
| `HW.DISK.LOW` | Warn | System drive has only ... GB free |  |
| `HW.VOLUME.DIRTY` | Fail | System volume is flagged dirty |  |
| `HW.DISK.HEALTH` | Critical | Disk ... reports health: ... |  |
| `HW.DISK.HDD` | Warn | The PC runs from a mechanical hard disk |  |
| `HW.DISK.SMART` | Critical | A disk predicts imminent failure (SMART) |  |
| `HW.TEMP.HIGH` | Warn | Thermal zone reads ... C |  |

## Live load: CPU, disk, memory (6 s sample)

| Id | Level | What it means | Stops the install |
| --- | --- | --- | --- |
| `PERF.CPU` | Warn | CPU is saturated (...% average) |  |
| `PERF.DISK` | Warn | Disk is saturated (...% busy, queue ...) |  |
| `PERF.MEM` | Warn | Memory is almost used up (...% of the limit in use) |  |
| `PERF.MEM` | Warn | Memory is nearly full (... MB free, ... pages read back from disk per second) |  |
| `PERF.OK` | Pass | No sustained CPU, disk or memory pressure during the sample |  |

## Pending reboot, Windows Installer and Windows Update activity

| Id | Level | What it means | Stops the install |
| --- | --- | --- | --- |
| `PEND.REBOOT` | Fail | Windows has a restart pending | yes |
| `PEND.SESSIONS` | Info | A servicing session is marked pending (weak signal) |  |
| `PEND.FILERENAME` | Fail | Office files are queued for rename/delete at next boot | yes |
| `PEND.FILERENAME` | Info | ... file operations queued for next boot (none Office related) |  |
| `PEND.MSIEXEC` | Fail | Another Windows Installer transaction is running | yes |
| `PEND.SERVICING` | Warn | Windows servicing (TiWorker/TrustedInstaller) is active right now |  |
| `PEND.NONE` | Pass | No pending-restart flags |  |

## Services Office and Windows Installer depend on

| Id | Level | What it means | Stops the install |
| --- | --- | --- | --- |
| `SVC.WMI` | Fail | WMI/CIM returned no services |  |
| `SVC.MSI.MISSING` | Critical | Windows Installer service is missing | yes |
| `SVC.MSI.DISABLED` | Critical | Windows Installer service is disabled | yes |
| `SVC.CRYPT.DISABLED` | Fail | Cryptographic Services is disabled | yes |
| `OFFICE.C2R.SVC` | Fail | Click-to-Run service is disabled |  |
| `SVC.WMI.DISABLED` | Warn | WMI service is disabled |  |
| `SVC.SCHEDULE` | Warn | Task Scheduler is disabled |  |
| `SVC.MSI.OK` | Pass | Windows Installer service is available |  |

## Security software and install policies

| Id | Level | What it means | Stops the install |
| --- | --- | --- | --- |
| `SEC.AV.UNWANTED` | Fail | ... is installed and will most likely block the install | yes |
| `SEC.AV.SELFPROTECT` | Warn | ... cannot be stopped, even as administrator |  |
| `SEC.AV.UNREGISTERED` | Warn | ... is running but Windows does not list it as an antivirus |  |
| `SEC.AV.UNREGISTERED` | Info | A service that looks like security software is running: ... |  |
| `SEC.AV.THIRDPARTY` | Warn | Third-party security software is active: ... |  |
| `SEC.AV.NONE` | Info | No active antivirus was found |  |
| `SEC.POLICY.DISABLEMSI` | Critical | Windows Installer is restricted by policy | yes |
| `SEC.APPLOCKER` | Info | Application control policy (AppLocker / SRP) is configured |  |

## Power: battery

| Id | Level | What it means | Stops the install |
| --- | --- | --- | --- |
| `HW.POWER.BATTERY` | Fail | On battery with only ...% left | yes |
| `HW.POWER.BATTERY` | Warn | On battery at ...% |  |
| `HW.POWER.BATTERY` | Info | Running on battery |  |

## Disk write speed (short test)

| Id | Level | What it means | Stops the install |
| --- | --- | --- | --- |
| `HW.DISK.SPEED` | Fail | The drive is extremely slow (... MB/s) |  |
| `HW.DISK.SPEED` | Warn | The drive is slow (... MB/s) |  |

## Network, proxy, TLS and clock

| Id | Level | What it means | Stops the install |
| --- | --- | --- | --- |
| `NET.NOLINK` | Warn | Windows lists no connected network adapter |  |
| `NET.VPN` | Warn | VPN or tunnel adapter is connected: ..., |  |
| `NET.DNS` | Fail | Cannot resolve ... |  |
| `NET.TCP` | Fail | Cannot open a connection to ...:443 |  |
| `NET.TLS` | Fail | Connected to ... but the HTTPS request failed |  |
| `NET.NOINTERNET` | Fail | No Microsoft download host is reachable over HTTPS | yes |
| `NET.CLOCK` | Fail | The system clock is more than a day off | yes |
| `NET.CLOCK` | Warn | The system clock is off by about ... minutes |  |
| `NET.PROXY.DEAD` | Fail | A system-wide proxy is configured but not reachable |  |
| `NET.PROXY.WINHTTP` | Info | A system-wide proxy is configured and reachable |  |
| `NET.PROXY.MISMATCH` | Info | A browser proxy is set but the system (WinHTTP) setting is direct |  |
| `NET.HOSTS.BLOCK` | Fail | ... hosts-file entries block servers Office needs |  |
| `NET.HOSTS.MAP` | Warn | ... hosts-file entries redirect Microsoft/Office names |  |
| `NET.HOSTS.PRIVACY` | Info | ... hosts-file entries block other Microsoft services (usually telemetry) |  |
| `NET.TLS12` | Fail | TLS 1.2 is disabled for client connections | yes |
| `NET.OK` | Pass | All Microsoft download hosts are reachable over HTTPS |  |
| `NET.CLOCK.OK` | Pass | System clock agrees with Microsoft servers |  |

## Temp folder, long paths and file-system basics

| Id | Level | What it means | Stops the install |
| --- | --- | --- | --- |
| `FS.TEMP` | Fail | The TEMP folder is missing or not writable | yes |
| `FS.TEMP.NONASCII` | Warn | The TEMP path contains non-ASCII characters |  |
| `FS.TEMP.SPACE` | Warn | Less than 2 GB free on the drive holding TEMP |  |
| `FS.TEMP.OK` | Pass | TEMP folder is writable |  |

## Installed Office, leftovers and Click-to-Run health

| Id | Level | What it means | Stops the install |
| --- | --- | --- | --- |
| `OFFICE.PRESENT` | Info | Office traces: ... app file(s), ... uninstall entr(ies), ... Windows Installer registration(s), ... folder(s) |  |
| `OFFICE.ARP.BROKEN` | Fail | Uninstall entry points to a missing file: ... |  |
| `OFFICE.C2R.CLIENT.MISSING` | Fail | OfficeClickToRun.exe is missing but Click-to-Run Office is still registered |  |
| `OFFICE.C2R.SVC.MISSING` | Fail | Click-to-Run Office is registered but its service is not |  |
| `OFFICE.MSI.ORPHAN` | Warn | ... orphaned Windows Installer Office registration(s) |  |
| `OFFICE.MIXED` | Warn | Both Windows Installer (MSI) and Click-to-Run Office registrations exist |  |
| `OFFICE.C2R.LASTFAIL` | Warn | The last Click-to-Run operation did not succeed: ... / ... |  |
| `OFFICE.APPX` | Warn | A Microsoft Store (Desktop Bridge) Office is installed |  |
| `OFFICE.OLDVER` | Info | Registry roots of Office 2010/2013 exist |  |
| `OFFICE.UPDATEURL` | Warn | The Click-to-Run update source is a local folder that no longer exists |  |
| `OFFICE.POLICY.UPDATEPATH` | Warn | An Office update-path policy points to a folder that does not exist |  |
| `OFFICE.POLICY.UPDATEPATH` | Info | An Office update-path policy points to a network share (not probed) |  |
| `OFFICE.CLEAN` | Pass | No Office traces found (clean slate) |  |

## Recent Office setup logs (error codes and error lines only)

Collects facts for the report; no findings of its own.

## Crash, power, disk and installer events (counts only)

| Id | Level | What it means | Stops the install |
| --- | --- | --- | --- |
| `EVT.DISKIO` | Fail | ... disk error event(s) on the drive Windows is on |  |
| `EVT.DISKRETRY` | Warn | Windows had to retry ... reads or writes on the drive Windows is on |  |
| `EVT.DISKRETRY` | Info | Windows retried ... read(s) or write(s) on the drive Windows is on |  |
| `EVT.DISKIO.OTHER` | Info | ... disk event(s) on another drive: ..., |  |
| `EVT.KERNELPOWER` | $sev | ... unexpected restart(s) in the last ... days |  |
| `EVT.BUGCHECK` | Fail | ... blue screen(s) in the last ... days |  |
| `EVT.WHEA` | $sev | ... hardware error report(s) (WHEA), ... fatal |  |
| `EVT.NTFS` | Warn | ... NTFS error event(s) |  |
| `EVT.MSI` | Info | ... Windows Installer error event(s) |  |
| `EVT.OFFICECRASH` | Info | ... crash/hang event(s) involving Office or setup programs |  |
| `EVT.C2RSVC` | Warn | ... Click-to-Run service failure event(s) |  |

## WMI repository and Windows component store health (read-only)

| Id | Level | What it means | Stops the install |
| --- | --- | --- | --- |
| `INT.WMI` | Fail | The WMI repository is inconsistent |  |
| `INT.DISM` | Fail | The Windows component store is damaged (repairable) |  |
| `INT.DISM` | Info | DISM /CheckHealth returned exit code ... |  |
| `INT.SFC` | Fail | System File Checker found damaged system files |  |
| `INT.WMI.OK` | Pass | WMI repository is consistent |  |
| `INT.DISM.OK` | Pass | Windows component store reports no corruption |  |
| `INT.SFC.OK` | Pass | System File Checker found no integrity violations |  |

## What OfficeRescue can fix

After a check, these repairs are offered for the findings in the second column. Nothing runs until the person
ticks it and confirms (`-Mode Repair -Fix ID,ID` from PowerShell). Every one uses Windows' own tools and keeps
a copy of any setting it changes. `SPACE` is also offered, unticked, when 1 GB or more of old temporary files
can be cleared, `RECYCLE` when the Recycle Bin holds 100 MB or more, and Office's own repairs in
"Check and repair my Office".

| Id | Repair | Offered for | Time | Restart | Notes |
| --- | --- | --- | --- | --- | --- |
| `SERVICES` | Turn needed Windows services back on | `SVC.MSI.DISABLED`, `SVC.CRYPT.DISABLED`, `SVC.WMI.DISABLED`, `SVC.SCHEDULE`, `OFFICE.C2R.SVC` | a few seconds |  | done on the way by Fix Office for me |
| `TEMPDIR` | Recreate the missing TEMP folder | `FS.TEMP` | a few seconds |  | done on the way by Fix Office for me |
| `CLOCK` | Set the clock from the internet | `NET.CLOCK` | under a minute |  | done on the way by Fix Office for me; needs the internet |
| `DNS` | Clear the network name cache | `NET.DNS` | a few seconds |  | done on the way by Fix Office for me |
| `PROXY` | Remove a system proxy that does not work | `NET.PROXY.DEAD` | a few seconds |  | done on the way by Fix Office for me; never on a work or school PC |
| `HOSTS` | Unblock the servers Office needs in the hosts file | `NET.HOSTS.BLOCK` | a few seconds |  |  |
| `TLS12` | Turn TLS 1.2 back on | `NET.TLS12` | a few seconds | yes | never on a work or school PC |
| `MSIPOLICY` | Remove the block on Windows Installer | `SEC.POLICY.DISABLEMSI` | a few seconds |  | never on a work or school PC |
| `UPDATESOURCE` | Point Office back to Microsoft for updates | `OFFICE.UPDATEURL`, `OFFICE.POLICY.UPDATEPATH` | a few seconds |  | done on the way by Fix Office for me |
| `PAGEFILE` | Let Windows manage the page file again | `HW.PAGEFILE.NONE` | a few seconds | yes |  |
| `SPACE` | Free up disk space | `HW.DISK.LOW`, `FS.TEMP.SPACE`, `LOG.HR.80070070` | 1 to 5 minutes |  |  |
| `RECYCLE` | Empty the Recycle Bin | see the notes | a few seconds |  | optional, not ticked |
| `WMI` | Repair the Windows management database (WMI) | `INT.WMI`, `SVC.WMI` | 1 to 3 minutes | yes |  |
| `DRIVE` | Check the drive for errors | `EVT.DISKIO`, `EVT.DISKRETRY`, `EVT.NTFS`, `HW.VOLUME.DIRTY` | 2 to 15 minutes |  |  |
| `WINHEALTH` | Repair Windows system files | `INT.DISM`, `INT.SFC`, `SVC.MSI.MISSING` | 15 to 45 minutes | yes | needs the internet |
| `OFFICEQUICK` | Quick Repair of Office | `OFFICE.C2R.LASTFAIL`, `EVT.OFFICECRASH` | 5 to 15 minutes |  |  |
| `OFFICEONLINE` | Online Repair of Office | see the notes | 30 to 90 minutes |  | optional, not ticked; needs the internet |
