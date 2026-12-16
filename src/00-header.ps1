<#
.SYNOPSIS
    OfficeRescue - diagnose, clean and (re)install Microsoft Office the official way, with a live
    progress window.

.DESCRIPTION
    Double-click Start-OfficeRescue.cmd (or run this script without parameters) to open the window.
    Everything the window does is also available from the command line:

      Gui           The window (default). Needs a desktop session; falls back to the menu otherwise.
      Menu          Interactive console menu.
      Diagnose      READ-ONLY. Collects a redacted health report about Windows, hardware, security
                    software, network, installer state and every trace of Office, ranks the likely
                    causes by the evidence found and lists what OfficeRescue can fix (see Repair).
      Repair        Fixes the problems named with -Fix, with Windows' own tools (DISM, sfc, chkdsk,
                    winmgmt, netsh, w32tm, Office's Quick or Online Repair). Copies are kept of every
                    setting it changes. Diagnose lists the ids that apply to this PC.
      Clean         Removes existing Office: Office Deployment Tool "Remove All", then Microsoft's
                    Support and Recovery Assistant scrub, then (with -Aggressive, or automatically in
                    Auto/GUI runs when traces are left) the documented manual leftover removal with
                    registry backups.
      Install       Gets the Office Deployment Tool (signature checked), downloads Office to disk,
                    installs the apps you choose and watches the install for signs of life.
      Auto          Preflight, Clean (only if needed), Install, Verify.
      Verify        Checks that the expected apps are really installed and offers Office's own repair.
      ScanTemplate  Reads an .xlsx/.xlsm/.xltx and reports the minimum Excel version it needs.
      Shortcut      Creates a desktop shortcut with the OfficeRescue icon.
      SelfTest      Runs the built-in tests. Changes nothing on the system.
      GuiCheck      Builds the window without showing it, plays the demo scenarios through it and
                    saves a picture of each screen (OutDir\gui-check). Changes nothing.

    What it never does: activate or crack Office; read documents, mail, browser data, passwords,
    product keys or account identities. Every string in a report is redacted (user name, computer
    name, SIDs, e-mail, IP, MAC, UNC paths, key-shaped strings) before it is written to disk.

.PARAMETER Mode
    What to do. See DESCRIPTION.

.PARAMETER Fix
    With -Mode Repair: comma separated repair ids, for example SPACE,WINHEALTH. The ids are SERVICES,
    TEMPDIR, CLOCK, DNS, PROXY, HOSTS, TLS12, MSIPOLICY, UPDATESOURCE, PAGEFILE, SPACE, RECYCLE, WMI,
    DRIVE, WINHEALTH, OFFICEQUICK and OFFICEONLINE.

.PARAMETER Product
    'Auto' (Microsoft 365), a catalog key such as M365-Home, 2024-Home, 2021-HomeBusiness, or a raw
    ODT product id such as O365HomePremRetail.

.PARAMETER Apps
    Comma separated apps to KEEP, everything else is excluded. Names: Word, Excel, PowerPoint, Outlook,
    OneNote, Access, Publisher, OneDrive, Teams, Skype. 'All' keeps every app, 'Essentials' means
    Word, Excel and PowerPoint (the default).

.PARAMETER AddOns
    Comma separated extra products installed next to the suite: Visio, Project. They need their own
    licence.

.PARAMETER Aggressive
    With Clean: allow the documented manual leftover removal (registry keys, folders, tasks, orphaned
    Windows Installer registrations). Registry keys are exported first. Auto and the window do this
    automatically when the official removal leaves traces behind.

.PARAMETER DryRun
    Show what would be changed without changing anything (no downloads, no deletions, no installs).

.PARAMETER Deep
    Diagnose: widen the event-log window to 90 days and add the slow System File Checker pass
    (sfc /verifyonly, often 10 minutes or more).

.PARAMETER Yes
    Answer "yes" to the confirmation prompts (unattended runs).

.PARAMETER Force
    Continue past blocking findings and low disk space. You own the consequences.

.PARAMETER Silent
    Install without the Office setup window (ODT Display Level None).

.PARAMETER NoRestorePoint
    Do not try to create a System Restore point before removing Office.

.PARAMETER KeepSource
    Keep the multi-gigabyte download after a successful install (useful for a second PC).

.PARAMETER SkipSignatureCheck
    UNSAFE. Accept an Office Deployment Tool or SaRA binary whose Microsoft signature cannot be verified.

.PARAMETER StallMinutes
    Minutes without any sign of life before setup is treated as stalled (default 12).

.PARAMETER MaxAttempts
    Install attempts, each preceded by clearing the half-finished install (default 2).

.PARAMETER Architecture
    Office bitness: Auto (64-bit on 64-bit Windows), x64 or x86.

.PARAMETER Channel
    Update channel (Current, MonthlyEnterprise, SemiAnnual, ...). Empty means the default for the product.

.PARAMETER Language
    'MatchOS' (the Windows display language), or comma separated language ids such as en-us,fr-fr.

.PARAMETER WorkDir
    Folder for the download and the work files (default: a folder under ProgramData). It is deleted
    again after a successful install unless -KeepSource is set. Keep it outside OneDrive.

.PARAMETER OutDir
    Folder for the reports (default: OfficeRescue-Reports next to the script).

.PARAMETER NoEscalate
    Never use the documented manual leftover removal, even when the official removal leaves traces.

.PARAMETER NoUpdates
    Turn automatic updates of the installed Office off after the install.

.PARAMETER NoElevate
    Do not ask for administrator rights (Diagnose then runs with a reduced view; Clean and Install refuse).

.PARAMETER NoClipboard
    Do not copy the report path to the clipboard.

.PARAMETER HideConsole
    Hide the console window once the OfficeRescue window is up (the launcher and the shortcut use it).

.PARAMETER ParentPid
    Process id of the program that started the engine. The engine stops by itself if that program disappears.

.PARAMETER CancelFile
    Path of a file whose appearance asks a running engine to stop at the next safe point (the window
    uses it for its Stop button).

.PARAMETER EventStream
    Machine-readable output: one JSON event per line. Used by the window to follow the engine.

.PARAMETER Demo
    Plays a scripted run (Success, Quiet, Locked, DiskErrors, Fixes) without touching the system. Works with
    the window and with -EventStream, to preview what each situation looks like.

.PARAMETER DemoFast
    With -Demo: skip the waiting so a scripted run finishes in a few seconds (used by the tests).

.EXAMPLE
    .\OfficeRescue.ps1
.EXAMPLE
    .\OfficeRescue.ps1 -Mode Diagnose
.EXAMPLE
    .\OfficeRescue.ps1 -Mode Repair -Fix SPACE,WINHEALTH
.EXAMPLE
    .\OfficeRescue.ps1 -Mode Auto -Product M365-Home -Apps Word,Excel,PowerPoint,Outlook
.EXAMPLE
    .\OfficeRescue.ps1 -Mode ScanTemplate -TemplatePath .\customer.xlsx
.NOTES
    Author : pyzain (https://github.com/pyzain)
    License: MIT
    Written for Windows PowerShell 5.1 (built into Windows 10/11). ASCII-only source on purpose.
#>
#Requires -Version 5.1
[CmdletBinding()]
param(
    [ValidateSet('Gui', 'Menu', 'Diagnose', 'Repair', 'Clean', 'Install', 'Auto', 'Verify', 'ScanTemplate', 'Shortcut', 'SelfTest', 'GuiCheck')]
    [string]$Mode = 'Gui',

    [string]$Fix = '',

    [string]$Product = 'Auto',

    [ValidateSet('Auto', 'x64', 'x86')]
    [string]$Architecture = 'Auto',

    [string]$Channel = '',
    [string]$Language = 'MatchOS',
    [string]$Apps = 'Word,Excel,PowerPoint',
    [string]$AddOns = '',

    [string]$WorkDir = '',
    [string]$OutDir = '',
    [string]$OdtPath = '',
    [string]$TemplatePath = '',
    [string]$CancelFile = '',
    [int]$ParentPid = 0,

    [ValidateSet('', 'Success', 'Quiet', 'Locked', 'DiskErrors', 'Fixes')]
    [string]$Demo = '',

    [switch]$DemoFast,
    [switch]$EventStream,
    [switch]$Deep,
    [switch]$Aggressive,
    [switch]$DryRun,
    [switch]$Yes,
    [switch]$Force,
    [switch]$Silent,
    [switch]$NoUpdates,
    [switch]$NoElevate,
    [switch]$NoEscalate,
    [switch]$NoClipboard,
    [switch]$HideConsole,
    [switch]$NoRestorePoint,
    [switch]$KeepSource,
    [switch]$SkipSignatureCheck,

    [ValidateRange(2, 240)]
    [int]$StallMinutes = 12,

    [ValidateRange(1, 5)]
    [int]$MaxAttempts = 2,

    # internal: set when this process was started by the self-elevation relaunch
    [switch]$ElevatedChild
)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$script:ToolVersion = '2.1.0'
$script:OnWindows = ([Environment]::OSVersion.Platform -eq [PlatformID]::Win32NT)
# Windows can lock PowerShell into a restricted mode (AppLocker / Device Guard). Classes, windows and the
# installer helpers do not work there, so say so plainly instead of failing with a confusing error.
if ($script:OnWindows -and ([string]$ExecutionContext.SessionState.LanguageMode -ne 'FullLanguage')) {
    Write-Host ''
    Write-Host 'OfficeRescue cannot run in this PowerShell.' -ForegroundColor Red
    Write-Host ('PowerShell is locked to "' + [string]$ExecutionContext.SessionState.LanguageMode + '" mode by a security policy on this PC (usually a work or school computer).') -ForegroundColor Yellow
    Write-Host 'Ask the person who manages the PC, or use the Office installer from your Microsoft account page instead.' -ForegroundColor Yellow
    exit 2
}
# Bootstrap: 64-bit host + elevation. Plain functions on purpose (they run before
# anything else and must stay tiny).
function Test-RescueAdmin {
    if (-not $script:OnWindows) { return $false }
    try {
        $id = [Security.Principal.WindowsIdentity]::GetCurrent()
        $principal = New-Object Security.Principal.WindowsPrincipal($id)
        return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    }
    catch { return $false }
}

function ConvertTo-RescueArg {
    # CommandLineToArgvW quoting, so paths with spaces, quotes or trailing backslashes survive the relaunch.
    param([string]$Value)
    if ($null -eq $Value) { $Value = '' }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('"')
    $slashes = 0
    foreach ($ch in $Value.ToCharArray()) {
        if ($ch -eq [char]'\') { $slashes++; continue }
        if ($ch -eq [char]'"') {
            [void]$sb.Append([char]'\', ($slashes * 2 + 1))
            [void]$sb.Append([char]'"')
            $slashes = 0
            continue
        }
        if ($slashes -gt 0) { [void]$sb.Append([char]'\', $slashes); $slashes = 0 }
        [void]$sb.Append($ch)
    }
    if ($slashes -gt 0) { [void]$sb.Append([char]'\', ($slashes * 2)) }
    [void]$sb.Append('"')
    return $sb.ToString()
}

function Restart-RescueHost {
    param(
        [System.Collections.IDictionary]$Bound,
        [bool]$Elevate,
        [bool]$Fix64
    )
    if ([string]::IsNullOrEmpty($PSCommandPath)) {
        throw 'Save the script as a .ps1 file and run it from disk (self-elevation needs the file path).'
    }
    $exe = [System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName
    if ($Fix64) { $exe = Join-Path $env:windir 'sysnative\WindowsPowerShell\v1.0\powershell.exe' }

    $argv = New-Object System.Collections.Generic.List[string]
    foreach ($t in @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA', '-File')) { $argv.Add($t) }
    $argv.Add((ConvertTo-RescueArg $PSCommandPath))
    foreach ($k in $Bound.Keys) {
        if ($k -eq 'ElevatedChild') { continue }
        $v = $Bound[$k]
        if ($v -is [System.Management.Automation.SwitchParameter]) {
            if ($v.IsPresent) { $argv.Add('-' + $k) }
        }
        else {
            $argv.Add('-' + $k)
            $argv.Add((ConvertTo-RescueArg ([string]$v)))
        }
    }
    if ($Elevate) { $argv.Add('-ElevatedChild') }

    $sp = @{ FilePath = $exe; ArgumentList = $argv.ToArray(); PassThru = $true; Wait = $true }
    if ($Elevate) { $sp['Verb'] = 'RunAs' }
    if ($Bound['Mode'] -eq 'Gui' -or (-not $Bound.ContainsKey('Mode'))) { $sp['WindowStyle'] = 'Hidden' }
    $p = Start-Process @sp
    return $p.ExitCode
}

function Hide-RescueConsole {
    # Used by the launcher and the shortcut: the console only exists to catch a start-up failure.
    try {
        if (-not ('OfficeRescueBoot.Win' -as [type])) {
            Add-Type -Namespace OfficeRescueBoot -Name Win -ErrorAction Stop -MemberDefinition @'
[DllImport("kernel32.dll")] public static extern IntPtr GetConsoleWindow();
[DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
'@
        }
        $h = [OfficeRescueBoot.Win]::GetConsoleWindow()
        if ($h -ne [IntPtr]::Zero) { [void][OfficeRescueBoot.Win]::ShowWindow($h, 0) }
    }
    catch { }
}

$script:ElevationDeclined = $false
if ($script:OnWindows) {
    $modesNeedingAdmin = @('Gui', 'Menu', 'Diagnose', 'Repair', 'Clean', 'Install', 'Auto', 'Verify')
    $needAdmin = ($modesNeedingAdmin -contains $Mode) -and (-not (Test-RescueAdmin)) -and (-not $NoElevate) -and ([string]::IsNullOrEmpty($Demo))
    $needFix64 = [Environment]::Is64BitOperatingSystem -and (-not [Environment]::Is64BitProcess) -and ($PSVersionTable.PSEdition -ne 'Core')
    if ($needAdmin -or $needFix64) {
        if ($HideConsole -and ($Mode -eq 'Gui')) { Hide-RescueConsole }
        try {
            if ($needAdmin) { Write-Host 'Requesting administrator rights (UAC prompt)...' -ForegroundColor Cyan }
            $relaunchArgs = @{ Bound = $PSBoundParameters; Elevate = [bool]$needAdmin; Fix64 = [bool]$needFix64 }
            $relaunchCode = Restart-RescueHost @relaunchArgs
            exit $relaunchCode
        }
        catch {
            Write-Host ('Could not relaunch: ' + $_.Exception.Message) -ForegroundColor Yellow
            Write-Host 'Continuing with the current rights; some checks will be limited.' -ForegroundColor Yellow
            $script:ElevationDeclined = $true
        }
    }
}
