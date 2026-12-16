# Changelog

## 2.1.0

Added
- **OfficeRescue fixes what it finds.** After a check, a "can fix" list shows the problems OfficeRescue can repair, each with what it does, how long it takes and whether a restart or the internet is needed. Tick them and press **Fix the ticked problems**; nothing changes before that. The repairs use Windows' own tools only: turn switched-off services back on (Windows Installer, Cryptographic Services, Task Scheduler, WMI, Office Click-to-Run), recreate a missing TEMP folder, set the clock from the internet, clear the DNS cache, remove a system proxy that does not answer, unblock the servers Office needs in the hosts file (other blocks stay), turn TLS 1.2 back on, remove the policy that blocks Windows Installer, point Office updates back to Microsoft, let Windows manage the page file again, free disk space (temporary files, Windows Update downloads, the update-sharing cache; the Recycle Bin only when ticked separately), rebuild the WMI database, check the drive with chkdsk and book a repair for the next start when needed, repair Windows system files with DISM and sfc, and Office's own Quick Repair and Online Repair. A copy is kept of every setting a repair changes, and work or school PCs are never given proxy, TLS or policy changes. From PowerShell: `-Mode Repair -Fix SPACE,WINHEALTH`. [docs/WHAT-IT-CHECKS.md](docs/WHAT-IT-CHECKS.md) lists which finding offers which repair.
- **Check and repair my Office** (was "Check my Office") checks the apps and offers Microsoft's Quick Repair and Online Repair, for an Office that is installed but crashes or will not open.
- **Fix Office for me** fixes small, harmless problems on its way (a switched-off service, the clock, the DNS cache, a dead proxy, a missing TEMP folder, a stale update source) and checks the PC again before it removes anything. Slow repairs and repairs that need a restart are offered instead.
- After a run the window shows the next step as a button: **Next: Fix Office for me** after a check or repairs on a PC whose Office is missing or damaged, **Next: Install Office** after a removal. When a restart was needed, the window says so again the next time it opens ("Welcome back...").
- A scripted repair run in the Demo menu.

Changed
- The start page leads with **Step 1: Check and fix this PC** (selected), then **Step 2: Fix Office for me**.
- **More options** shows only the options that do something for the chosen action: "Deeper checks" for the check; preview, kept download, restore point, leftovers, Microsoft's setup window and the Excel file for "Fix Office for me"; preview, kept download, setup window and the Excel file for "Install Office"; preview, restore point and leftovers for "Remove Office"; none for "Check and repair my Office". A box ticked under another action no longer counts. To see which Office an Excel file needs, use **Tools > Check which Office an Excel file needs**.
- **Remove Office** in the window now also removes stubborn leftovers by hand when Microsoft's own tools leave some, as "Fix Office for me" does (and as the help already said). Tick **Do not remove stubborn leftovers by hand** to use Microsoft's tools only.
- "Deeper checks" said it adds a disk speed test; that test always runs. It reads 90 days of events and checks every Windows system file (sfc /verifyonly), which can take 10 minutes or more.
- **Your options** on the result page says what each option did in the run: whether a restore point was made (or why not), whether leftovers were removed by hand, where the downloaded Office files were kept, that Microsoft's setup window was hidden, what an Excel file needs and whether the Office being installed has it, and that a preview changed nothing. "Copy summary" includes them.
- **Preview only** runs are titled "Preview", end with "Preview finished" and offer no next step. A preview of **Remove Office** said "Office is removed" and marked the step "Done"; it now says nothing was removed.
- **An Excel file this PC must open** now stops "Fix Office for me" and "Install Office" in the window before anything is changed when the Office it would install is too old for the file's formulas (before, it only wrote a warning into the details and went on). The result names a newer product; **Try anyway** installs the chosen one all the same.
- A check that only finds optional fixes (old temporary files, a full Recycle Bin) says "Nothing needs fixing" and lists them as optional, instead of "can fix 3 problems".
- Windows skips a second restore point within 24 hours with a warning; OfficeRescue reported that as a restore point made. It now says none was made and why.
- The start page looks at whether Office is on this PC and says, in one line, what the chosen action will do here: **Fix Office for me** on a PC without Office simply installs it (and its question no longer promises to remove an Office); with Office installed it reminds you that it removes and reinstalls it; **Install Office** next to an installed Office adds the apps you choose; **Remove Office** without an installed Office still clears leftovers; **Check and repair my Office** cannot start without Office and points to Step 2.
- **Check and repair my Office** shows only the apps to check, instead of greyed-out product, language and version boxes.
- OfficeRescue's window has its own taskbar button with its icon, instead of Windows PowerShell's, and **Pin to taskbar** pins OfficeRescue. If you pinned an earlier version, unpin it and pin it again once.
- A check of a PC whose Office works no longer tells you to run **Fix Office for me** (which reinstalls it). It says Office looks healthy, and points to **Check and repair my Office** for apps that crash.
- Disk events are counted per drive. Events from a USB stick or memory card no longer count against the drive Windows is on, and reads or writes that Windows retried successfully (event 153) are a warning, not a failure.
- "Heavy paging" was reported whenever Windows read many pages from disk, which it also does when it simply loads programs. Memory is now reported as short only when little memory is free while pages are read back, or when almost all of the commit limit is in use.
- Hosts-file lines that block Microsoft telemetry are reported as information. Only lines that block servers Office needs (download, sign-in, Windows Update) count as a problem.

## 2.0.2

Security
- The work folder in ProgramData is checked before OfficeRescue uses it. Any account on the PC may create folders in ProgramData, so someone without administrator rights could make `C:\ProgramData\OfficeRescue` before OfficeRescue first runs there and place files that Microsoft's setup would then load with administrator rights. A folder that another account owns or can change, or that holds a link or something another account owns, is now moved aside and a new one is made with a protected permission list from the start. If no safe folder can be made, nothing that removes or installs Office starts.

Fixed
- **Choose for me** always meant Microsoft 365. Someone who had bought Office 2021 or 2024 once and pressed **Fix Office** got a subscription product their licence does not activate. It now installs the Office the PC has (or had, before OfficeRescue removed it, also across a restart), and Microsoft 365 only when nothing is known. The product list says which one it is.
- **Install Office** next to a 32-bit Office chose 64-bit, which Microsoft's installer refuses. A Click-to-Run Office that is still installed now decides the bitness when you leave **Version** on "Choose for me", and a conflicting choice of your own stops at once with an explanation instead of after the download.
- The Excel check skipped worksheets larger than 400 MB without saying so, and then reported too old a minimum edition. Worksheets are now read in pieces with a limit, every formula is counted once, and a result that had to stop early says so.
- A language code that the window accepted could be dropped by the engine without a word. Both now accept the same codes, and the engine says when it leaves something out.

Changed
- Before it starts, the window names the Office programs that are open (they are closed, so unsaved work in them is lost), says when Visio or Project would be removed too, warns when a bought Office is about to be replaced by a subscription, and mentions the download of about 3 GB.
- Messages name the apps as people know them (Word, not WINWORD).
- The language box says "Same as Windows" instead of "MatchOS".
- `SECURITY.md` describes how OfficeRescue protects the PC and how to report a security problem.

## 2.0.1

Fixed
- The last page of the installer offers "Open OfficeRescue now", but ticking it ended in an error: *CreateProcess failed; code 740. The requested operation requires elevation.* Setup was starting OfficeRescue without the administrator rights it asks for. It now starts it with the rights Setup has, so it opens at once and Windows does not ask a second time. Opening it later from the Start menu or desktop was never affected.

Added
- Updating without uninstalling. Running a newer `OfficeRescue-Setup.exe` over an installed copy updates it in the same folder, keeps the choices made last time and leaves one entry in Settings > Apps. The pages say "Update OfficeRescue" and show the old and the new version.
- Repair. Running the same version again puts back a program file that is missing, changed or read-only, a deleted shortcut and a lost entry in Settings > Apps. A file that something still holds is replaced at the next restart instead of stopping Setup.
- An older setup run over a newer copy asks first (Yes or No) instead of replacing it silently.
- An "Extra options" page with a box for the desktop icon (ticked by default). Windows does not let an installer pin a program to the taskbar, so the page says how to do it in two clicks. Unticking the box on an update removes the icon an earlier version made.
- `tests/Test-InstallerScript.ps1`, a check that reads the installer script and fails when a known mistake comes back: a "run now" entry that starts OfficeRescue without administrator rights (this error), a changed `AppId` or a switched-off update setting, a program file that would not be replaced, and installer lock names that do not match the ones the program uses. It runs in the `test` workflow.
- The installer test (`installer/Test-Installer.ps1`, option `-PreviousSetupPath`) now installs the previous release, damages that copy, installs the new setup over it and checks the result. The `installer` workflow downloads the latest release for this.

## 2.0.0

Added
- The OfficeRescue window: a start page (what to do, product, apps, language, version, options) and a run page with the steps, a live status, the likely causes and the findings. A double-click launcher (`Start-OfficeRescue.cmd`) and a desktop shortcut (Tools menu).
- A live view of whether setup is working: heartbeat trace, one status word, time since the last sign of life, data written, speed, and a time estimate from the measured download speed. If the engine itself goes quiet the window says so.
- Ranked causes with the evidence behind them, a note when running the tool again would not help, and a note when Windows must restart first.
- A machine-readable event stream (`-EventStream`), a stop request (`-CancelFile`), and scripted demo runs (`-Demo`, `-DemoFast`) that change nothing.
- All Office apps in the app list (Word, Excel, PowerPoint, Outlook, OneNote, Access, Publisher, OneDrive, Teams, Skype for Business) and Visio and Project as extras. Products: Microsoft 365, Office 2024, 2021, LTSC and 2019, and any Office Deployment Tool product id.
- Checks for Arm PCs, restricted PowerShell, battery power and disk write speed.
- `-Mode GuiCheck` builds the window without showing it, plays the demo runs through it and saves a picture of each page.
- Self-tests for the window model, launch options, markup structure and the engine-to-window pipeline; a GitHub Actions workflow; a markup checker and a lint tool.
- An installer, `OfficeRescue-Setup.exe`, for people who just want to click a download button: a short wizard with a "before you start" checklist and a last page that says what happens next, an install into Program Files with Start menu and desktop icons and an uninstall entry. Setup and the uninstaller ask the person to close OfficeRescue first instead of replacing a running copy, and the uninstaller offers to delete the work folder.
- `OfficeRescue.exe`, a small launcher with a loading screen that opens the window without a console, allows one copy at a time (a second launch brings the open window forward) and explains in plain words when Windows or security software stops PowerShell.
- `installer/Build-Installer.ps1` and `installer/Test-Installer.ps1`, and an `installer` workflow that builds the installer, tries it on a Windows machine and publishes the release when a version tag is pushed.

Changed
- A servicing-session marker on its own is treated as a weak signal and no longer reports a pending restart.
- `Auto` and the window remove stubborn leftovers by hand when the official removal leaves traces (turn off with `-NoEscalate`).
- A failed run in the window always leaves a report behind.
- A copy installed in Program Files saves its reports in an `OfficeRescue-Reports` folder on the desktop, not next to the program. The shortcut made by the Tools button opens `OfficeRescue.exe` when that file sits next to the script.

Fixed
- The README called the main button green. It is teal and carries the name of the action, for example **Fix Office**.

## 1.0.0

First version: a read-only health check, removal of old Office through the Office Deployment Tool and Microsoft's scrubber, a download-then-install flow, a check of which Office version an Excel file needs, and a built-in self-test. Command line only.
