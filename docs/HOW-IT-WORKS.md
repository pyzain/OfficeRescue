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
| `progress` | text, done, total | counted work, for example "Checking 4 of 15" |
| `summary` | product, productId, apps, edition, channel, language | what the run is about to do |
| `finding` | id, severity, title, detail, fix, blocking | something the checks found |
| `pulse` | label, state, text, why, elapsed, bytes, files, rate, io, idle, procs | liveness report, every few seconds while setup works |
| `cause` | id, strength (1 to 3), title, detail, fix, noRetry, restart | a likely reason, ranked by evidence |
| `counts` | critical, fail, warn, pass | totals of the checks |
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

## Safety rules the code keeps

- Nothing is activated, cracked or licensed. Product keys are never read.
- Microsoft's Authenticode signature is checked on the Office Deployment Tool and on Microsoft's Support and Recovery Assistant before they run.
- Folders are deleted only from an allow-list (Office program folders, Click-to-Run folders, the tool's own work folder). Registry keys are exported before the manual clean-up removes them.
- Only one run that changes Office can be active at a time (a machine-wide mutex), and only one window per Windows session.
- Reports are redacted before they are written: user and computer name, SIDs, e-mail addresses, IP and MAC addresses, network paths and key-shaped strings.
- Windows is kept awake while setup runs.

## Demo mode

`-Demo Success|Quiet|Locked|DiskErrors` plays a scripted run through the same events, without touching the PC. The window's **Demo** button uses it, and so do the tests. `-DemoFast` skips the waiting.

## The installer

Most people never see the script. They download `OfficeRescue-Setup.exe` from the Releases page. Four small pieces take them from the download to the window:

1. **Setup** (`installer/OfficeRescue.iss`, built with Inno Setup). It shows the OfficeRescue loading picture, then a short wizard: what OfficeRescue is, a numbered "before you start" checklist, and a last page that says what happens next. It installs into Program Files and adds the Start menu entry, the desktop icon and an entry under Settings > Apps. Program Files is on purpose: the window runs with administrator rights, so nobody without those rights may be able to change the files it runs.
2. **OfficeRescue.exe** (`installer/launcher`, C#, built with the compiler that comes with Windows). It asks Windows for administrator rights once, shows a loading screen, starts `OfficeRescue.ps1` with Windows PowerShell and no console window, and hands over when the window appears. The status line on the loading screen never promises a time; it says honestly when a slow PC needs longer. If PowerShell stops before a window appears, it says why in plain words and saves the details in `%TEMP%\OfficeRescue-launch.log`.
3. **One copy at a time.** The launcher holds the name `Global\OfficeRescue.Launcher` while it runs and the engine holds `Global\OfficeRescue.Engine` while it works. A second launch brings the open window forward, and Setup and the uninstaller ask the person to close OfficeRescue first, because it may be in the middle of repairing Office.
4. **The script** (`OfficeRescue.ps1`), unchanged, with one difference: an installed copy keeps its reports in an `OfficeRescue-Reports` folder on the desktop, because Program Files is not a place people look.

The build (`installer/Build-Installer.ps1`) and the test (`installer/Test-Installer.ps1`) run on a Windows machine, locally or in the `installer` workflow on GitHub. The test installs, starts, starts a second copy, tries a second installer while OfficeRescue is open, installs over the top and uninstalls. It never touches Office.

## Tests

| What | How |
| --- | --- |
| Logic, quoting, catalog, report ranking, safety allow-lists | `-Mode SelfTest` |
| Installed layout: reports stay out of Program Files, the shortcut finds the launcher | `-Mode SelfTest` (group `Installed`) |
| Window model, launch options, markup structure, event round trip | `-Mode SelfTest` (groups `Args` to `Drawing`) |
| Engine to window pipeline with a real child process | `-Mode SelfTest` (groups `Pipeline`, `TemplateRun`) |
| The real window on Windows | `-Mode GuiCheck` |
| Installer: build, install, start, second copy, update, uninstall | `installer\Test-Installer.ps1` (also the `installer` workflow) |
| Markup structure, resources, names | `python3 tools/xaml_check.py` |
| Static check of the PowerShell classes | `python3 tools/lint.py OfficeRescue.ps1` |
