# OfficeRescue

[![test](https://github.com/pyzain/OfficeRescue/actions/workflows/test.yml/badge.svg)](https://github.com/pyzain/OfficeRescue/actions/workflows/test.yml)
[![installer](https://github.com/pyzain/OfficeRescue/actions/workflows/installer.yml/badge.svg)](https://github.com/pyzain/OfficeRescue/actions/workflows/installer.yml)
[![latest release](https://img.shields.io/github/v/release/pyzain/OfficeRescue?label=download)](https://github.com/pyzain/OfficeRescue/releases/latest)

OfficeRescue fixes Microsoft Office installs that will not finish. It checks the PC and repairs what stands in the way, removes the broken Office the official way, installs a fresh copy, and shows at every moment whether anything is really happening. When something is wrong it names the cause instead of saying "try again later", and fixes it for you when it can.

<p align="center">
  <a href="https://github.com/pyzain/OfficeRescue/releases/latest/download/OfficeRescue-Setup.exe"><img alt="Download OfficeRescue for Windows" src="https://img.shields.io/badge/Download-OfficeRescue--Setup.exe-0E5A6E?style=for-the-badge&logo=windows&logoColor=white"></a>
</p>
<p align="center"><sub>For Windows 10 and 11. Free. <a href="#install-in-3-steps">Install in 3 steps</a> | <a href="#why-does-windows-warn-about-the-installer">Why does Windows show a warning?</a> | <a href="https://github.com/pyzain/OfficeRescue/releases/latest">All versions</a></sub></p>

<p align="center">
  <img src="docs/screenshots/home.png" alt="The start page" width="49%">
  <img src="docs/screenshots/run-live.png" alt="A run in progress, with the live heartbeat" width="49%">
</p>
<p align="center">
  <img src="docs/screenshots/run-success.png" alt="A finished run" width="49%">
  <img src="docs/screenshots/run-quiet.png" alt="A failed run with the cause named" width="49%">
</p>
<p align="center"><sub>The start page, a run in progress, a finished run, and a failed run with its cause named. The runs are the built-in demo, so nothing was changed on the PC.</sub></p>

> **Status, v2.1.0.** The engine (checks, clean-up, download, install) was used on a real PC whose Office installer kept failing, and it finished the job. The installer was installed on a real PC and updates in place. The window passes its automated checks on Windows 11, and the demo runs play through it. The repairs that are new in 2.1 are covered by the self-test and the scripted demo, but have not yet been run on a broken PC. See [Tested so far](#tested-so-far).

## Install in 3 steps

1. **Download** `OfficeRescue-Setup.exe` with the **Download** button at the top of this page. If your browser asks whether to keep the file, choose **Keep**.
2. **Open it.** If Windows says *"Windows protected your PC"*, click **More info**, then **Run anyway** (see [why](#why-does-windows-warn-about-the-installer)).
3. **Follow the pages.** They are short and explain each step. At the end OfficeRescue opens. If Windows asks *"Do you want to allow this app to make changes?"*, click **Yes**, then press the big button at the bottom right of the window. It says **Check this PC**: OfficeRescue looks for problems first and offers to fix them. Then choose **Step 2: Fix Office for me**.

The installer puts OfficeRescue in the Start menu, and on the desktop unless you untick the box on the **Extra options** page. Windows does not let an installer pin a program to the taskbar, so that page says how to do it yourself: open OfficeRescue, right-click its taskbar icon and choose **Pin to taskbar** (or right-click OfficeRescue in the Start menu). To remove it, open **Settings > Apps**, find **OfficeRescue** in the list and click **Uninstall**. The installer never changes Office; that only happens when you press **Fix Office** and confirm.

### Updating

Download the newer `OfficeRescue-Setup.exe` and open it. You do not uninstall anything first. Setup finds the copy that is already there, updates it in the same folder, keeps your choice about the desktop icon and leaves one entry in **Settings > Apps**. Its pages say *Update OfficeRescue* and show the old and the new version. Running the same version again repairs a copy that lost files, shortcuts or its entry in the list. An older setup asks before it replaces a newer copy. Close OfficeRescue first; Setup asks you to if it is open.

### Why does Windows warn about the installer?

Windows SmartScreen and some antivirus programs warn about every new program that is not signed with a paid code-signing certificate. OfficeRescue is free and not signed, so you may see *"Windows protected your PC"* or your browser may say the file is *"not commonly downloaded"*. Choose **More info > Run anyway** (Windows) or **Keep** (browser) if you trust it. You do not have to take that on trust:

- every line of OfficeRescue is in this repository, and GitHub builds the installer from it (see the **installer** workflow under **Actions**), not a personal computer;
- each release lists a SHA-256 checksum in `SHA256SUMS.txt`. In PowerShell, `Get-FileHash .\OfficeRescue-Setup.exe -Algorithm SHA256` must print the same value;
- OfficeRescue never activates, cracks or licenses Office, and the only servers it contacts are Microsoft's own (to check the connection and to download Office and Microsoft's tools).

If your security program removes the file, see [Known limits](#known-limits) or [run it from the ZIP](#without-installing-run-it-from-the-zip) instead.

## The problem

Office setup freezes at 10 %, fails with errors such as `30015-2016 (32)`, says "something went wrong" or "another installation is in progress", or the old Office refuses to uninstall. The usual advice is to try again, and the usual installer shows a spinner and nothing else, so nobody can tell whether it is working or dead.

## What makes OfficeRescue different

- **It always shows whether work is going on.** A moving trace and one word (LIVE, WORKING, WAITING, NO SIGN, STUCK) come from measured signals: bytes written to disk, activity of the setup processes, CPU use and log files. If the engine itself goes silent, the window says so too.
- **It names the real cause.** The usual suspects are security software that locks the installer's files, a damaged disk, a pending restart, a full drive, a proxy or a wrong clock. Each cause comes with the evidence and what to do, and with a note when running the tool again would not help.
- **It fixes what it finds.** A switched-off service, a wrong clock, a full disk, damaged Windows files, a broken disk structure, a dead proxy, a damaged Office: after a check you tick what to fix and OfficeRescue does it with Windows' own tools, keeping a copy of every setting it changes.
- **It says what to do next.** Including whether Windows has to restart first, with a button for the next step.
- **It never activates, cracks or licenses Office.** You activate Office afterwards with your own licence.
- **Everything the window does is also a command-line mode**, so it can be scripted.

## Before you start

- Windows 10 (version 1809 or later) or Windows 11. Windows 10 and 11 on Arm are recognised; see [Known limits](#known-limits).
- Administrator rights. The tool asks for them itself (the Windows prompt), and it can still run a read-only check without them.
- About 10 GB of free disk space and an internet connection.
- Your own Office licence or Microsoft account. OfficeRescue installs Office, it does not license it.

## Features

| | |
| --- | --- |
| Actions | Check and fix this PC, Fix Office for me (check, fix small problems, remove, install, verify), Check and repair my Office, Install Office, Remove Office |
| Repairs | 17 repairs with Windows' own tools (services, clock, DNS, proxy, hosts file, TLS 1.2, policies, page file, disk space, WMI, chkdsk, DISM and sfc, Office Quick and Online Repair), listed in [docs/WHAT-IT-CHECKS.md](docs/WHAT-IT-CHECKS.md#what-officerescue-can-fix) |
| Products | Microsoft 365 (Family/Personal, Business, Enterprise, EEA variants without Teams), Office 2024 and 2021 (retail, single apps, LTSC), Office 2019. Any other Office Deployment Tool product id works with `-Product` |
| Apps | Word, Excel, PowerPoint, Outlook (classic), OneNote, Access, Publisher, OneDrive, Teams, Skype for Business, plus Visio and Project as extras |
| Checks | 15 read-only checks with more than 100 possible findings, listed in [docs/WHAT-IT-CHECKS.md](docs/WHAT-IT-CHECKS.md) |
| Live view | Heartbeat trace, status word, time so far, data written, speed, time since the last sign of life, and a plain hint of how long this step usually takes |
| Safety | Restore point first, Microsoft's signature checked on every downloaded tool, registry keys exported before removal, deletions limited to an allow-list, reports with names, addresses and keys removed |
| Excel check | Reads an `.xlsx` and reports the lowest Office version that supports its formulas |
| Demo | Five scripted runs (everything works, a security program blocks the download, the disk has errors, a blocker is found, the PC is repaired) that change nothing, so the window can be shown without breaking a PC |

## Without installing: run it from the ZIP

1. Click the green **Code** button on this page, then **Download ZIP**.
2. Right-click the ZIP file, choose **Properties**, tick **Unblock** if you see it, press OK.
3. Right-click the ZIP and choose **Extract All**. Do not run the files from inside the ZIP.
4. Open the extracted folder (a short path such as `C:\OfficeRescue` is best) and double-click **Start-OfficeRescue.cmd**.

Windows asks for permission once (the administrator prompt) and opens the OfficeRescue window. If Windows says it protected your PC, choose **More info**, then **Run anyway**: the files are plain text scripts and are not signed.

## Using the window

1. Choose what to do. Start with **Step 1: Check and fix this PC** (it is selected). It changes nothing by itself: at the end it lists what OfficeRescue can fix. Tick what you want and press **Fix the ticked problems**. When a restart is needed, the window says so, and says what comes next the next time it opens.
2. Then choose **Step 2: Fix Office for me** (the **Next** button on the result page does that for you), and choose the product and the apps. **Choose for me** installs the Office this PC already has (or had, before OfficeRescue removed it), so a licence you bought once keeps working; on a PC without Office it means Microsoft 365. Word, Excel and PowerPoint are preselected.
3. Press the big button at the bottom right of the window. It is named after your choice, for example **Fix Office**. The window explains what will happen and asks once before it changes anything. That question also names the Office programs that are open (they are closed, so save your work first), says when Visio or Project would be removed too, and warns when you are about to replace an Office you bought once with a subscription.
4. Watch the run page. The banner at the top tells you in one word whether work is going on, and the steps on the left show where it is.
5. At the end the window says what happened and what to do next. If the install fails, the cause is shown in red with the fix, and the "can fix" list shows what OfficeRescue can repair.

For an Office that is installed but crashes or will not open, choose **Check and repair my Office**: it offers Microsoft's own Quick Repair and Online Repair.

| Banner | Meaning |
| --- | --- |
| LIVE | Data is being written right now |
| WORKING | Setup is busy but not writing, for example checking files |
| WAITING | Nothing new for under two minutes, which is normal between steps |
| NO SIGN | No sign of life for more than two minutes; OfficeRescue starts looking for the reason |
| STUCK | No sign for a long time (12 minutes by default); setup is stopped and the cause is shown |
| NO NEWS | The engine itself has not reported for 30 seconds |

The **Tools** button creates a desktop shortcut, checks which Office version an Excel file needs, and opens the reports folder. The **Demo** button plays the scripted runs. Reports are saved in an `OfficeRescue-Reports` folder on the desktop (or next to the script when you run it from a folder of your own).

## From the command line

```powershell
# window
.\OfficeRescue.ps1

# read-only health check, writes a redacted report and lists what OfficeRescue can fix
.\OfficeRescue.ps1 -Mode Diagnose

# fix what the check listed (ids from the report)
.\OfficeRescue.ps1 -Mode Repair -Fix SPACE,WINHEALTH

# check, remove, install, verify (without -Product: the Office this PC has, otherwise Microsoft 365)
.\OfficeRescue.ps1 -Mode Auto -Product M365-Home -Apps Word,Excel,PowerPoint,Outlook

# which Office does this Excel file need?
.\OfficeRescue.ps1 -Mode ScanTemplate -TemplatePath .\customer.xlsx

# show what would happen, change nothing
.\OfficeRescue.ps1 -Mode Auto -DryRun
```

Run `Get-Help .\OfficeRescue.ps1 -Full` for every option. Exit codes: `0` done, `1` failed, `2` usage or environment problem, `3` stopped, `10` done but Windows must restart.

## How it works

OfficeRescue is split in two parts that talk through a simple text protocol.

- **The engine** does the work: checks, clean-up, download and install through Microsoft's Office Deployment Tool. It prints one JSON event per line (steps, findings, liveness reports, causes).
- **The window** starts the engine as a child process, reads those events and draws them. It holds no logic about Office. If the window stops, the engine can still be driven from the command line.

The engine watches setup with several signals at once (folder growth, process I/O, CPU, log writes) and classifies every few seconds. When setup goes quiet it looks for the reason in the logs, the security software, the disk and the Windows Installer state, ranks the possible causes by the evidence, and sends the best ones to the window. [docs/HOW-IT-WORKS.md](docs/HOW-IT-WORKS.md) has the details.

## Project structure

```
OfficeRescue.ps1          the program (generated; this is the file to run)
Start-OfficeRescue.cmd    double-click launcher for the ZIP download
installer/                the installer people download
  OfficeRescue.iss          Inno Setup script (wizard pages, install, uninstall)
  launcher/                 OfficeRescue.exe: loading screen, then opens the window (C#)
  Build-Installer.ps1       builds OfficeRescue.exe and OfficeRescue-Setup.exe
  Test-Installer.ps1        updates from the previous release, installs, starts and removes it again to check it
src/                      the source, one file per part; the build joins them in file-name order
  1x  core, events         2x  helpers, probes
  3x  Office catalog       4x  checks            5x  diagnoser (ranks the causes)
  6x  engine, demo         7x  Excel scanner
  8x  window: model, controller, markup, view, app
  9x  self-test, entry point
build/Build-OfficeRescue.ps1   joins src/ into OfficeRescue.ps1 and parses the result
tests/Test-OfficeRescue.ps1    runs the checks on Windows
tests/Test-InstallerScript.ps1 checks the installer script by reading it (runs anywhere)
tools/                    icon and installer-picture generators, lint, markup checker, check-list generator (need Python)
assets/                   icon (SVG, PNG, ICO), installer pictures and social preview
docs/                     how it works, list of checks, screenshots
SECURITY.md               how OfficeRescue protects the PC, and how to report a security problem
```

## Build and test

Edit the files in `src/`, then:

```powershell
powershell -NoProfile -File build\Build-OfficeRescue.ps1
powershell -NoProfile -File tests\Test-OfficeRescue.ps1
```

`Test-OfficeRescue.ps1` runs the self-test (`-Mode SelfTest`, about 600 checks that change nothing on the PC) and the window check (`-Mode GuiCheck`, which builds the window without showing it, plays the demo runs through it and saves a picture of each page). The Python tools in `tools/` are optional: `lint.py` (needs `pip install tree-sitter tree-sitter-powershell`), `xaml_check.py`, `make_icon.py` (needs Pillow and librsvg) and `make_check_list.py`.

To build the installer on Windows, open PowerShell in the repository and run:

```powershell
.\installer\Build-Installer.ps1          # needs Inno Setup 6.6 or newer; offers to install it with winget
.\installer\Test-Installer.ps1           # in a PowerShell opened as administrator: installs, starts, updates, uninstalls
.\installer\Test-Installer.ps1 -PreviousSetupPath C:\Downloads\OfficeRescue-Setup.exe   # also tries updating from that release
```

The result is `dist\OfficeRescue-Setup.exe`. `tests\Test-InstallerScript.ps1` reads `installer\OfficeRescue.iss` and fails when a known installer mistake comes back, such as a "run now" entry that starts the program without administrator rights (the error 740 of version 2.0.0) or a changed AppId that would stop updates from finding the installed copy. It runs on any system with PowerShell and takes a second.

Two GitHub Actions workflows in `.github/workflows` do the same without a personal computer. `test.yml` builds the script, checks that the committed copy matches the sources, and runs the tests (and the installer script check) on Linux and on Windows after every push. `installer.yml` builds the installer and tries it on a Windows machine: it downloads the latest release and updates it with the new setup (with a damaged copy, and with Windows' list entry lost), then installs on a clean PC, starts it, starts a second copy, installs over it and uninstalls. When a version tag such as `v2.0.1` is pushed, it publishes the release with `OfficeRescue-Setup.exe` and its checksum.

## Tested so far

- **Engine, on a real PC:** a Windows 10 laptop whose Office install failed with `30015-2016 (32)`. The cause was a third-party security program that kept the installer's files locked. After it was removed with its own uninstaller, the tool completed the install of the Microsoft 365 apps. The live-signal logic was built from what that run showed.
- **Automated, on Linux with PowerShell 7:** the self-test (logic, report ranking, command-line quoting, the work-folder rules, the choice of product and of 32 or 64-bit, the model behind the window, launch options, the whole engine-to-window pipeline with real child processes playing the demo runs, the stop button, a crashing engine, an Excel check through the engine process). The work-folder tests on real folders (permissions, a folder other accounts can change, a link inside it) run on Windows as administrator, in the `test` workflow and when you run the self-test yourself. The program parses cleanly with the real PowerShell parser, and the window markup is checked with `tools/xaml_check.py`.
- **The window, on Windows 11 (build 26100) with Windows PowerShell 5.1, as administrator:** the self-test passed with 390 checks (before the installer was added) and the window check with 57. The window opens, the four demo runs and the stop button play through it, and the pictures above come from that run.
- **The installer, on a real PC:** version 2.0.0 installed and opened from the Start menu with the permission prompt, as intended. Its "Open OfficeRescue now" box on the last page failed with *CreateProcess failed; code 740* (Setup started the program without administrator rights). Version 2.0.1 fixed that: run over the installed 2.0.0 without uninstalling it, it updated the copy in place and opened OfficeRescue from its last page.
- **The installer, in development:** the installer pages, install, update (from the published 2.0.0 over to 2.0.1, with a damaged copy, a lost list entry, a custom folder and a read-only script), repair, uninstall and the "close OfficeRescue first" check were run under Wine on Linux, and the launcher's loading screen, failure messages and one-copy rule were run under Mono. The Windows build and the same steps on a real Windows machine are what the **installer** workflow does; its badge above shows whether the latest run passed. Not yet verified: how SmartScreen and antivirus programs treat a brand-new unsigned file, and Windows 10.
- **Version 2.1, automated:** 630 self-test checks on Linux with PowerShell 7, including the repair catalog (which finding offers which repair), the parsers for DISM, sfc, chkdsk and winmgmt output, the disk clean-up on a real folder tree (old files only, never through a link), the hosts-file edit, the advice for a healthy, damaged or missing Office, and the scripted repair run through the engine-to-window pipeline. The taskbar code compiles; whether the taskbar shows OfficeRescue's own icon can only be seen on a real Windows PC.
- **Not yet verified:** the 2.1 repairs on a broken PC, a real removal and install through the window on a test PC (the engine itself was field-tested once, see above), the window on Windows 10, the desktop shortcut, "Restart as administrator", the taskbar progress, and Arm PCs. If something fails, please open an issue and attach the text from `-Mode GuiCheck` (`gui-check.txt`).

## Known limits

- The installer and OfficeRescue.exe are not code-signed, so Windows and some antivirus programs warn about them (see above). Code signing is a possible later step.
- Not tested on Arm PCs (Snapdragon). The installer picks the 64-bit edition there, as Microsoft documents.
- PowerShell restricted by a company policy ("Constrained Language Mode") cannot run it; the tool says so and stops.
- Company-managed PCs may restrict installers or update sources through policy. The checks report this but cannot override it.
- Your documents and your own templates are not touched, but OfficeRescue does not back them up either. Keep them in OneDrive or on another drive before removing Office. Add-ins from other vendors may have to be installed again.
- Publisher is being retired by Microsoft (October 2026); newer Office builds may no longer include it.

## Security

OfficeRescue runs as administrator, so it is careful about what it runs and where: only Microsoft-signed programs, started from a work folder that no other account can change, and nothing deleted outside a fixed list of Office folders. Repairs run only when ticked and confirmed, use Windows' own tools, and keep a copy of every setting they change. [SECURITY.md](SECURITY.md) explains the rules and how to report a problem privately.

## License

MIT, see [LICENSE](LICENSE).

## Author

Zain Raza ([pyzain](https://github.com/pyzain))
