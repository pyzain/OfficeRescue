# How OfficeRescue works

## Two parts

```
 window (WPF)                         engine (OfficeRescue.ps1 -EventStream)
 ------------                         ----------------------------------------
 LaunchOptions  --- command line --->  checks, clean-up, download, install
 GuiController  <--- JSON lines -----  one event per line on stdout
 RunModel                              stop request: a flag file
 WpfView                               if the window disappears: the engine stops
```

The window is the elevated process. It runs a second copy of the same script as a child with `-Mode ... -EventStream -NoElevate -Yes`, standard input closed (so a stray prompt cannot hang the run) and standard output read from a 100 ms timer. Nothing about Office is decided in the window: it only draws what the events say.

The code is layered so that the window logic can be tested without a screen:

| Layer | Class | Needs WPF |
| --- | --- | --- |
| Choices to command line | `LaunchOptions`, `ArgLine` | no |
| Events to state | `EventLine`, `EventData`, `RunModel` | no |
| Child process | `EngineRunner` | no |
| Glue and rules (what to ask, when Stop is allowed) | `GuiController`, `GuiView` (empty base), `RecordingView` (tests) | no |
| Markup, helpers, drawing | `GuiXaml`, `WpfKit`, `Heartbeat`, `BrandIcon`, `WpfView`, `GuiApp` | yes |

WPF types are never named in a class body. They are held as `[object]` and looked up by name at run time, because Windows PowerShell 5.1 cannot parse a script whose classes mention a type that is not loaded yet.

## The event protocol

Every line the engine prints that starts with `@@OR@@` is a JSON object. Text is escaped to ASCII, so a line never breaks. Everything else on stdout is shown as plain log text.

| `t` | Fields | Meaning |
| --- | --- | --- |
| `hello` | version, mode, elevated, powershell, demo, workDir, outDir | engine started |
| `plan` | phases: list of {id, title} | the steps this run will take |
| `phase` | id, state (`start`, `ok`, `warn`, `fail`, `skip`, `note`), note | a step changed |
| `log` | level, text | a line for the details box |
| `progress` | text, done, total | counted work, for example "Checking 4 of 15", or a percentage (total 100) |
| `summary` | product, productId, apps, edition, channel, language | what the run is about to do |
| `finding` | id, severity, title, detail, fix, blocking | something the checks found |
| `pulse` | label, state, text, why, elapsed, bytes, files, rate, io, idle, procs | liveness report, every few seconds while setup works |
| `cause` | id, strength (1 to 3), title, detail, fix, noRetry, restart | a likely reason, ranked by evidence |
| `counts` | critical, fail, warn, pass | totals of the checks |
| `offer` | id, title, what, time, minutes, restart, internet, ticked, caution, reason | a repair OfficeRescue can make for what was found |
| `fixed` | id, title, state, message, restart | what one repair did |
| `health` | office (`healthy`, `broken`, `none`), blockers | the state of Office, which decides the next step |
| `report` | txt, json | where the report was written |
| `done` | code, ok, restart, message | the run ended |

Exit codes: `0` success, `1` failed, `2` usage or environment, `3` stopped, `10` success but Windows must restart.

If the engine process ends without sending `done` (a crash, a security program killing it), the window says so and shows what the process printed.

## Is it going on? (liveness)

While setup runs, the engine samples these signals:

- bytes and file count in the download or install folders,
- I/O bytes of the setup processes (`setup`, `OfficeClickToRun`, `OfficeC2RClient`, `IntegratedOffice`, `msiexec`),
- CPU time of those processes,
- writes to the setup log files.

Every few seconds it reduces them to one state:

| State | Rule | Window shows |
| --- | --- | --- |
| Active | data was written in the last 30 s | LIVE |
| Busy | no data, but some other signal in the last 30 s | WORKING |
| Waiting | nothing for 30 to 120 s | WAITING |
| Quiet | nothing for more than 120 s | NO SIGN, and the investigation starts |
| Stalled | nothing for `-StallMinutes` (default 12) | STUCK; setup is stopped, the causes are shown |

The window adds one more case on its own: if the engine itself has sent nothing for 30 seconds it shows NO NEWS, so a frozen engine is not mistaken for a busy setup. The trace beside the word is drawn from a synthetic heartbeat whose height and speed follow the state, and it goes flat when nothing is happening. The progress bar stops animating whenever there is no sign of life.

The download step also turns the measured speed into a time estimate. Other steps show a usual range, never a promise.

## What went wrong? (causes)

When setup goes quiet, fails, or a check finds a blocker, the diagnoser scores hypotheses from the evidence: which findings exist, which Windows Installer and Office setup error codes are in the logs, what the event log counts say, what security software is present. Each hypothesis has a weight per piece of evidence, for example an installed program that is known to lock installer files outweighs a third-party antivirus that merely exists.

The top three go to the window as `cause` events. A cause can say that running the tool again would not help (`noRetry`, for a failing disk or a blocked installer) or that Windows must restart first (`restart`). The window then hides "Try again" and, where it fits, shows "Restart Windows now".

## Fixing what was found (repairs)

Every check ends with a list of repairs that answer its findings. The catalog (`src/63-engine-repair.ps1`) names, for each repair, the finding ids that ask for it, a plain description, how long it takes, and whether it needs a restart or the internet. The engine sends one `offer` event per repair; the window shows them as tick boxes, ticked when a real problem asks for them and unticked when they are optional (old temporary files, a full Recycle Bin, Office's repair on an Office that seems fine). The report lists them with the `-Mode Repair -Fix ...` command.

`-Mode Repair` runs the chosen repairs in catalog order: quick settings first, then the slow Windows repairs, Office's own repair last, because it needs a healthy Windows underneath. Each repair is a step of its own and ends with a `fixed` event: fixed, nothing to fix, booked for the next restart, partly fixed, failed or not run. Long tools (DISM, sfc, chkdsk) are read while they run, so the window shows their percentage; they are never stopped half way, because that can damage Windows, so Stop ends the run after the repair that is running.

How the results are read, in any Windows language where possible: chkdsk by its exit code (0 nothing found, 1 fixed while running, 2 or 3 needs the drive offline, which `fsutil dirty set` books for the next start); DISM by its exit code (0x800F081F and its relatives mean it could not get repair files); sfc by the `[SR]` lines it writes to `CBS.log` during the run (that log is always in English); Office's repair by its `LastScenarioResult` and the Office apps being there afterwards.

**Fix Office for me** runs the quick, harmless repairs by itself (`Quick` in the catalog) when its preflight finds what they answer, then checks the PC again. Anything slow, anything that needs a restart, and anything that changes a policy is only ever offered.

When a run ends with a restart, a small note in the work folder (`next-step.txt`) remembers the next step, and the window says it when it is opened again within three days.

## Safety rules the code keeps

- Nothing is activated, cracked or licensed. Product keys are never read.
- Microsoft's Authenticode signature is checked on the Office Deployment Tool and on Microsoft's Support and Recovery Assistant before they run.
- Those programs run from the work folder (`%ProgramData%\OfficeRescue`), which only administrators and SYSTEM can change. Any account may create folders in ProgramData, so a work folder that is already there is checked first: it must belong to Administrators, SYSTEM or the account OfficeRescue runs as, no other account may be able to write to it, and nothing directly inside it may belong to another account or be a link. A folder that fails is moved aside (`OfficeRescue.untrusted-<date>-<random>`) and a new one is made with a protected permission list from the start. If no safe folder can be made, nothing that removes or installs Office starts.
- Folders are deleted only from an allow-list (Office program folders, Click-to-Run folders, the tool's own work folder). Registry keys are exported before the manual clean-up removes them.
- Only one run that changes Office can be active at a time (a machine-wide mutex), and only one window per Windows session.
- Reports are redacted before they are written: user and computer name, SIDs, e-mail addresses, IP and MAC addresses, network paths and key-shaped strings.
- Windows is kept awake while setup runs.
- Repairs change only what they name, with Windows' own tools. Registry values and the hosts file are copied to the work folder first. Proxy, TLS and policy settings are never changed on a PC joined to a domain or to Microsoft Entra ID. The disk clean-up deletes only old files in the temporary and update-download folders and never follows a link.

## Choosing what to install

**Choose for me** (`-Product Auto`, the default) installs the product the PC already has. OfficeRescue reads the Click-to-Run product ids (`ProductReleaseIds`) and takes the first one that is a suite in its catalog, then a single app; Visio, Project, language packs and ids that are not in the catalog do not count. Before it removes Office it writes those ids to `removed-office.txt` in the work folder, so after a restart, or after **Remove Office** and a later **Install Office**, the same product comes back. Only when nothing is known does it mean Microsoft 365. The point: someone who bought Office 2021 once and presses **Fix Office** gets Office 2021 back, which their licence activates, not a subscription they do not have.

32 or 64-bit: what the person chooses wins. Otherwise 32-bit Windows gets 32-bit Office, and a Click-to-Run Office that is still installed decides, because Microsoft's installer refuses to put 32-bit and 64-bit Office side by side. Then a PC with less than 3.5 GB of memory gets 32-bit and every other PC 64-bit. When the person chose the other bitness than the Office that is still installed, the install stops at once with that explanation instead of failing after the download.

## Demo mode

`-Demo Success|Quiet|Locked|DiskErrors|Fixes` plays a scripted run through the same events, without touching the PC (`Fixes` is a repair run). The window's **Demo** button uses it, and so do the tests. `-DemoFast` skips the waiting.

## The installer

Most people never see the script. They download `OfficeRescue-Setup.exe` from the Releases page. Four small pieces take them from the download to the window:

1. **Setup** (`installer/OfficeRescue.iss`, built with Inno Setup). It shows the OfficeRescue loading picture, then a short wizard: what OfficeRescue is, a numbered "before you start" checklist, and a last page that says what happens next. It installs into Program Files and adds the Start menu entry, the desktop icon (a box on the extra options page that the person can untick) and an entry under Settings > Apps. Program Files is on purpose: the window runs with administrator rights, so nobody without those rights may be able to change the files it runs. Windows does not let an installer pin a program to the taskbar, so the extra options page says how to do it by hand.
2. **OfficeRescue.exe** (`installer/launcher`, C#, built with the compiler that comes with Windows). It asks Windows for administrator rights once, shows a loading screen, starts `OfficeRescue.ps1` with Windows PowerShell and no console window, and hands over when the window appears. The status line on the loading screen never promises a time; it says honestly when a slow PC needs longer. If PowerShell stops before a window appears, it says why in plain words and saves the details in `%TEMP%\OfficeRescue-launch.log`.
3. **One copy at a time.** The launcher holds the name `Global\OfficeRescue.Launcher` while it runs and the engine holds `Global\OfficeRescue.Engine` while it works. A second launch brings the open window forward, and Setup and the uninstaller ask the person to close OfficeRescue first, because it may be in the middle of repairing Office.
4. **The script** (`OfficeRescue.ps1`), unchanged, with one difference: an installed copy keeps its reports in an `OfficeRescue-Reports` folder on the desktop, because Program Files is not a place people look.

### Opening OfficeRescue from the last page

Setup itself runs with administrator rights, but an entry in its `[Run]` section that has the `postinstall` flag (the "Open OfficeRescue now" box) starts its program with the ordinary rights the person had before the permission prompt, unless the entry says otherwise. `OfficeRescue.exe` asks Windows for administrator rights, so Windows refused with *CreateProcess failed; code 740* in version 2.0.0. The entry now carries `runascurrentuser`, which starts the program with the rights Setup has: it opens at once and Windows does not ask a second time. `tests/Test-InstallerScript.ps1` fails when a "run now" entry for a program that needs administrator rights loses that flag, because the build machine cannot see this mistake (it has administrator rights and no permission prompt).

### Updating, repairing, downgrading

The installer has a fixed `AppId`, the name Windows files the installed copy under. A newer setup finds the old copy through it, installs into the same folder (`UsePreviousAppDir`), keeps the choices made last time (`UsePreviousTasks`) and appends to the same uninstall record, so there is one entry in Settings > Apps and one uninstaller. Nobody has to uninstall first. The wizard reads the installed version and says what will happen: *Update* (older copy found), *Repair* (the same version found) or, for a newer copy, a plain yes/no question before an older setup replaces it. Program files are written with `ignoreversion overwritereadonly`, so a missing, changed or read-only file is put back, and with `restartreplace`, so a file that something still holds is replaced at the next restart instead of stopping Setup. Setup and the uninstaller refuse to touch the program while it runs (the two names above). Unticking the desktop icon box on an update removes the icon an earlier version made. The `AppId` must never change; the static check enforces that.

The build (`installer/Build-Installer.ps1`) and the test (`installer/Test-Installer.ps1`) run on a Windows machine, locally or in the `installer` workflow on GitHub. The test first installs the previous release (the workflow downloads the latest one), damages that copy (no program, a changed read-only script, no shortcuts, then Windows' list entry gone too), runs the new setup over it and checks that everything is back, that Settings > Apps lists OfficeRescue once and that one uninstaller exists. Then it installs on a clean PC, starts OfficeRescue, starts a second copy, tries a second installer while OfficeRescue is open, installs over the top and uninstalls. It never touches Office.

## Tests

| What | How |
| --- | --- |
| Logic, quoting, catalog, report ranking, safety allow-lists | `-Mode SelfTest` |
| Installed layout: reports stay out of Program Files, the shortcut finds the launcher | `-Mode SelfTest` (group `Installed`) |
| Work folder rules; on Windows as administrator also real folders: a safe new folder, a folder Users can change, a link inside | `-Mode SelfTest` (group `WorkFolder`) |
| "Choose for me", 32 or 64-bit, language codes, app names | `-Mode SelfTest` (group `Choices`) |
| Window model, launch options, markup structure, event round trip | `-Mode SelfTest` (groups `Args` to `Drawing`) |
| Engine to window pipeline with a real child process | `-Mode SelfTest` (groups `Pipeline`, `TemplateRun`) |
| The real window on Windows | `-Mode GuiCheck` |
| Installer: update from the previous release, install, start, second copy, update, uninstall | `installer\Test-Installer.ps1` (also the `installer` workflow) |
| Installer script: error 740 rule, AppId, update settings, replaced files, mutex names | `tests\Test-InstallerScript.ps1` (also the `test` workflow) |
| Markup structure, resources, names | `python3 tools/xaml_check.py` |
| Static check of the PowerShell classes | `python3 tools/lint.py OfficeRescue.ps1` |
