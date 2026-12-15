# OfficeRescue

OfficeRescue fixes Microsoft Office installs that will not finish. It checks the PC, removes the broken Office the official way, installs a fresh copy, and shows at every moment whether anything is really happening. When something is wrong it names the cause instead of saying "try again later".

<!--
Screenshots: run `-Mode GuiCheck`, copy the pictures from OfficeRescue-Reports\gui-check into docs/screenshots,
then remove this comment and add lines such as:
![Home](docs/screenshots/home.png)
![A run in progress](docs/screenshots/run-live.png)
-->

> **Status, v2.0.0.** The engine (checks, clean-up, download, install) was used on a real PC whose Office installer kept failing, and it finished the job. The window was added afterwards and is covered by automated tests, but it has not yet been run on Windows by the author. See [Tested so far](#tested-so-far).

## The problem

Office setup freezes at 10 %, fails with errors such as `30015-2016 (32)`, says "something went wrong" or "another installation is in progress", or the old Office refuses to uninstall. The usual advice is to try again, and the usual installer shows a spinner and nothing else, so nobody can tell whether it is working or dead.

## What makes OfficeRescue different

- **It always shows whether work is going on.** A moving trace and one word (LIVE, WORKING, WAITING, NO SIGN, STUCK) come from measured signals: bytes written to disk, activity of the setup processes, CPU use and log files. If the engine itself goes silent, the window says so too.
- **It names the real cause.** The usual suspects are security software that locks the installer's files, a damaged disk, a pending restart, a full drive, a proxy or a wrong clock. Each cause comes with the evidence and what to do, and with a note when running the tool again would not help.
- **It says what to do next.** Including whether Windows has to restart first.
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
| Actions | Fix Office for me (check, remove, install, verify), Only check this PC, Remove Office, Install Office, Check my Office |
| Products | Microsoft 365 (Family/Personal, Business, Enterprise, EEA variants without Teams), Office 2024 and 2021 (retail, single apps, LTSC), Office 2019. Any other Office Deployment Tool product id works with `-Product` |
| Apps | Word, Excel, PowerPoint, Outlook (classic), OneNote, Access, Publisher, OneDrive, Teams, Skype for Business, plus Visio and Project as extras |
| Checks | 15 read-only checks with more than 100 possible findings, listed in [docs/WHAT-IT-CHECKS.md](docs/WHAT-IT-CHECKS.md) |
| Live view | Heartbeat trace, status word, time so far, data written, speed, time since the last sign of life, and a plain hint of how long this step usually takes |
| Safety | Restore point first, Microsoft's signature checked on every downloaded tool, registry keys exported before removal, deletions limited to an allow-list, reports with names, addresses and keys removed |
| Excel check | Reads an `.xlsx` and reports the lowest Office version that supports its formulas |
| Demo | Four scripted runs (everything works, a security program blocks the download, the disk has errors, a blocker is found) that change nothing, so the window can be shown without breaking a PC |

## How to download

1. Click the green **Code** button on this page, then **Download ZIP**.
2. Right-click the ZIP file, choose **Properties**, tick **Unblock** if you see it, press OK.
3. Right-click the ZIP and choose **Extract All**. Do not run the files from inside the ZIP.
4. Open the extracted folder (a short path such as `C:\OfficeRescue` is best) and double-click **Start-OfficeRescue.cmd**.

Windows asks for permission once (the administrator prompt) and opens the OfficeRescue window. If Windows says it protected your PC, choose **More info**, then **Run anyway**: the files are plain text scripts and are not signed.

## Using the window

1. Choose what to do. For a broken install, leave **Fix Office for me** selected.
2. Choose the product and the apps. Microsoft 365 with Word, Excel and PowerPoint is preselected.
3. Press **Start**. The window explains what will happen and asks once before it changes anything.
4. Watch the run page. The banner at the top tells you in one word whether work is going on, and the steps on the left show where it is.
5. At the end the window says what happened and what to do next. If the install fails, the cause is shown in red with the fix.

| Banner | Meaning |
| --- | --- |
| LIVE | Data is being written right now |
| WORKING | Setup is busy but not writing, for example checking files |
| WAITING | Nothing new for under two minutes, which is normal between steps |
| NO SIGN | No sign of life for more than two minutes; OfficeRescue starts looking for the reason |
| STUCK | No sign for a long time (12 minutes by default); setup is stopped and the cause is shown |
| NO NEWS | The engine itself has not reported for 30 seconds |

The **Tools** button creates a desktop shortcut, checks which Office version an Excel file needs, and opens the reports folder. The **Demo** button plays the scripted runs.

## From the command line

```powershell
# window
.\OfficeRescue.ps1

# read-only health check, writes a redacted report
.\OfficeRescue.ps1 -Mode Diagnose

# check, remove, install, verify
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
Start-OfficeRescue.cmd    double-click launcher
src/                      the source, one file per part; the build joins them in file-name order
  1x  core, events         2x  helpers, probes
  3x  Office catalog       4x  checks            5x  diagnoser (ranks the causes)
  6x  engine, demo         7x  Excel scanner
  8x  window: model, controller, markup, view, app
  9x  self-test, entry point
build/Build-OfficeRescue.ps1   joins src/ into OfficeRescue.ps1 and parses the result
tests/Test-OfficeRescue.ps1    runs the checks on Windows
tools/                    icon generator, lint, markup checker, check-list generator (need Python)
assets/                   icon (SVG, PNG, ICO) and social preview
docs/                     how it works, list of checks, screenshots
```

## Build and test

Edit the files in `src/`, then:

```powershell
powershell -NoProfile -File build\Build-OfficeRescue.ps1
powershell -NoProfile -File tests\Test-OfficeRescue.ps1
```

`Test-OfficeRescue.ps1` runs the self-test (`-Mode SelfTest`, about 380 checks that change nothing on the PC) and the window check (`-Mode GuiCheck`, which builds the window without showing it, plays the demo runs through it and saves a picture of each page). The Python tools in `tools/` are optional: `lint.py` (needs `pip install tree-sitter tree-sitter-powershell`), `xaml_check.py`, `make_icon.py` (needs Pillow and librsvg) and `make_check_list.py`.

A GitHub Actions workflow in `.github/workflows` runs the build and the tests on Windows after every push.

## Tested so far

- **Engine, on a real PC:** a Windows 10 laptop whose Office install failed with `30015-2016 (32)`. The cause was a third-party security program that kept the installer's files locked. After it was removed with its own uninstaller, the tool completed the install of the Microsoft 365 apps. The live-signal logic was built from what that run showed.
- **Automated, on Linux with PowerShell 7:** the self-test (logic, report ranking, command-line quoting, the model behind the window, launch options, the whole engine-to-window pipeline with real child processes playing the demo runs, the stop button, a crashing engine, an Excel check through the engine process). The program parses cleanly with the real PowerShell parser, and the window markup is checked with `tools/xaml_check.py`.
- **Not yet verified on Windows:** how the window looks and behaves (drawing, buttons, taskbar progress), the desktop shortcut, "Restart as administrator", and the new code under Windows PowerShell 5.1. The workflow in `.github/workflows` and `-Mode GuiCheck` are meant to settle this; please open an issue with `gui-check.txt` if something fails.

## Known limits

- Not tested on Arm PCs (Snapdragon). The installer picks the 64-bit edition there, as Microsoft documents.
- PowerShell restricted by a company policy ("Constrained Language Mode") cannot run it; the tool says so and stops.
- Company-managed PCs may restrict installers or update sources through policy. The checks report this but cannot override it.
- Your documents and your own templates are not touched, but OfficeRescue does not back them up either. Keep them in OneDrive or on another drive before removing Office. Add-ins from other vendors may have to be installed again.
- Publisher is being retired by Microsoft (October 2026); newer Office builds may no longer include it.

## License

MIT, see [LICENSE](LICENSE).

## Author

Zain Raza ([pyzain](https://github.com/pyzain))
