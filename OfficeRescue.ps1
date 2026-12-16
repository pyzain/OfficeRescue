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

enum Severity {
    Info = 0
    Pass = 1
    Warn = 2
    Fail = 3
    Critical = 4
}

enum ExitCode {
    Success = 0
    Failed = 1
    Usage = 2
    Cancelled = 3
    RestartNeeded = 10
}

class Ui {
    static [bool] $Quiet = $false

    static [bool] Muted() { return ([Ui]::Quiet -or [EventBus]::Enabled) }

    static [void] Line([string]$text, [string]$color) {
        if ([Ui]::Muted()) { return }
        if ([string]::IsNullOrEmpty($color)) { Write-Host $text } else { Write-Host $text -ForegroundColor $color }
    }
    static [void] Info([string]$t) { [EventBus]::Log('info', $t); [Ui]::Line('    ' + $t, 'Gray') }
    static [void] Ok([string]$t) { [EventBus]::Log('ok', $t); [Ui]::Line('  [ ok ] ' + $t, 'Green') }
    static [void] Warn([string]$t) { [EventBus]::Log('warn', $t); [Ui]::Line('  [warn] ' + $t, 'Yellow') }
    static [void] Fail([string]$t) { [EventBus]::Log('fail', $t); [Ui]::Line('  [FAIL] ' + $t, 'Red') }
    static [void] Step([string]$t) { [EventBus]::Log('step', $t); [Ui]::Line('>> ' + $t, 'Cyan') }
    # What one of the person's options did in this run: the window lists these under "Your options".
    static [void] Choice([string]$t) { [EventBus]::Emit('choice', @{ text = $t }); [EventBus]::Log('info', $t); [Ui]::Line('  [opt ] ' + $t, 'Cyan') }

    static [int] Width() {
        $w = 110
        try { if ([Console]::WindowWidth -gt 40) { $w = [Console]::WindowWidth - 3 } } catch { }
        return $w
    }

    # Single status line that is rewritten in place.
    static [void] Progress([string]$text) {
        if ([EventBus]::Enabled) {
            [EventBus]::Emit('progress', @{ text = $text; done = 0; total = 0 })
            return
        }
        if ([Ui]::Muted()) { return }
        $w = [Ui]::Width()
        $t = $text
        if ($t.Length -gt ($w - 2)) { $t = $t.Substring(0, $w - 2) }
        Write-Host ("`r  " + $t.PadRight($w - 2)) -NoNewline
    }
    static [void] EndProgress() {
        if (-not [Ui]::Muted()) { Write-Host '' }
    }
    static [void] Head([string]$t) {
        [EventBus]::Log('head', $t)
        $bar = '=' * 72
        [Ui]::Line('', '')
        [Ui]::Line($bar, 'DarkCyan')
        [Ui]::Line('  ' + $t, 'White')
        [Ui]::Line($bar, 'DarkCyan')
    }
    static [bool] Confirm([string]$question, [bool]$assumeYes, [bool]$interactive) {
        if ($assumeYes) { return $true }
        if ((-not $interactive) -or [EventBus]::Enabled) { return $false }
        $answer = Read-Host ($question + ' [y/N]')
        return [bool]($answer -match '^\s*(y|yes)\s*$')
    }
    static [string] Ask([string]$prompt, [string]$default) {
        if ([EventBus]::Enabled) { return $default }
        $answer = Read-Host $prompt
        if ([string]::IsNullOrWhiteSpace($answer)) { return $default }
        return $answer.Trim()
    }
}

class EnvUtil {
    static [string] Get([string]$name) {
        $v = [Environment]::GetEnvironmentVariable($name)
        if ($null -eq $v) { return '' }
        return $v
    }
    static [string] Join([string]$a, [string]$b) {
        if ([string]::IsNullOrEmpty($a)) { return '' }
        return [System.IO.Path]::Combine($a, $b)
    }
    static [bool] OnWindows() {
        return ([Environment]::OSVersion.Platform -eq [PlatformID]::Win32NT)
    }
}

class Fmt {
    static [string] Bytes([double]$b) {
        if ($b -lt 0) { return 'n/a' }
        $units = @('B', 'KB', 'MB', 'GB', 'TB')
        $i = 0
        while ($b -ge 1024 -and $i -lt 4) { $b = $b / 1024; $i++ }
        return [string]::Format([Globalization.CultureInfo]::InvariantCulture, '{0:N1} {1}', $b, $units[$i])
    }
    static [string] Dur([double]$sec) {
        if ($sec -lt 0) { $sec = 0 }
        $t = [TimeSpan]::FromSeconds($sec)
        if ($t.TotalHours -ge 1) { return ([string][int][Math]::Floor($t.TotalHours)) + 'h ' + $t.Minutes.ToString('00') + 'm ' + $t.Seconds.ToString('00') + 's' }
        if ($t.TotalMinutes -ge 1) { return ([string]$t.Minutes) + 'm ' + $t.Seconds.ToString('00') + 's' }
        return ([string][int]$t.TotalSeconds) + 's'
    }
    static [string] Trunc([string]$s, [int]$max) {
        if ($null -eq $s) { return '' }
        $s = $s.Replace("`r", ' ').Replace("`n", ' ').Trim()
        if ($s.Length -le $max) { return $s }
        return $s.Substring(0, $max - 3) + '...'
    }
    static [string] Stamp() { return [datetime]::Now.ToString('yyyyMMdd-HHmmss', [Globalization.CultureInfo]::InvariantCulture) }
    static [string] Iso([datetime]$d) { return $d.ToString('yyyy-MM-dd HH:mm:ss', [Globalization.CultureInfo]::InvariantCulture) }
}

# Redaction
class RedactRule {
    [regex] $Rx
    [string] $Rep
    RedactRule([string]$pattern, [string]$replacement) {
        $this.Rx = [regex]::new($pattern, [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
        $this.Rep = $replacement
    }
}

# Two levels: Redact() = identity data only (safe for typed facts such as versions),
# RedactText() = Redact() + IPv4/IPv6 (for free text: log lines, event messages, command output).
class Redactor {
    hidden [System.Collections.Generic.List[object]] $Strict
    hidden [System.Collections.Generic.List[object]] $Net

    Redactor() {
        $users = [string[]]@([Environment]::UserName)
        $hostNames = [string[]]@([Environment]::MachineName, [EnvUtil]::Get('COMPUTERNAME'))
        $domains = [string[]]@([EnvUtil]::Get('USERDOMAIN'), [EnvUtil]::Get('USERDNSDOMAIN'))
        $this.Init($users, $hostNames, $domains)
    }
    Redactor([string[]]$users, [string[]]$hostNames) {
        $this.Init($users, $hostNames, [string[]]@())
    }

    hidden [void] Init([string[]]$users, [string[]]$hostNames, [string[]]$domains) {
        $this.Strict = [System.Collections.Generic.List[object]]::new()
        $this.Net = [System.Collections.Generic.List[object]]::new()
        $s = $this.Strict
        # credentials inside a URL must go first, otherwise the e-mail rule would eat "pass@host" and leave "user:" behind
        $s.Add([RedactRule]::new('(?<=://)[^/@\s:]+(?::[^/@\s]*)?@', '<CRED>@'))
        $s.Add([RedactRule]::new('[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}', '<EMAIL>'))
        $s.Add([RedactRule]::new('S-1-5-21-\d+-\d+-\d+(?:-\d+)?', '<SID>'))
        $s.Add([RedactRule]::new('\b[A-Z0-9]{5}(?:-[A-Z0-9]{5}){4}\b', '<KEY>'))
        $s.Add([RedactRule]::new('\\\\(?![?.])[A-Za-z0-9._$-]+\\[^\s"''<>|]+', '\\<SERVER>\<SHARE>'))
        $s.Add([RedactRule]::new('(\\Users\\)(?!Public\b|Default\b|All Users\b|Default User\b)[^\\\s"''<>|:*?/]+', '${1}<USER>'))
        foreach ($u in $users) { $this.AddWord($u, '<USER>', 2) }
        foreach ($h in $hostNames) { $this.AddWord($h, '<HOST>', 2) }
        foreach ($d in $domains) { if ($d -ne 'WORKGROUP') { $this.AddWord($d, '<DOMAIN>', 3) } }
        $s.Add([RedactRule]::new('\b(?:[0-9A-Fa-f]{2}[:-]){5}[0-9A-Fa-f]{2}\b', '<MAC>'))
        $n = $this.Net
        $n.Add([RedactRule]::new('(?<![\d.])(?:(?:25[0-5]|2[0-4]\d|1?\d?\d)\.){3}(?:25[0-5]|2[0-4]\d|1?\d?\d)(?![\d.])', '<IP>'))
        $n.Add([RedactRule]::new('(?<![0-9A-Fa-f:])(?:[0-9A-Fa-f]{1,4}:){4,7}[0-9A-Fa-f]{1,4}(?![0-9A-Fa-f:])', '<IP6>'))
        $n.Add([RedactRule]::new('\bfe80::[0-9A-Fa-f:%.]+', '<IP6>'))
    }

    hidden [void] AddWord([string]$word, [string]$token, [int]$minLen) {
        if ([string]::IsNullOrWhiteSpace($word)) { return }
        $w = $word.Trim()
        if ($w.Length -lt $minLen) { return }
        if ($w -ieq 'SYSTEM') { return }
        $pattern = '(?<![A-Za-z0-9_])' + [regex]::Escape($w) + '(?![A-Za-z0-9_])'
        $this.Strict.Add([RedactRule]::new($pattern, $token))
    }

    [string] Redact([string]$text) {
        if ([string]::IsNullOrEmpty($text)) { return $text }
        $t = $text
        foreach ($r in $this.Strict) { $t = $r.Rx.Replace($t, $r.Rep) }
        return $t
    }

    [string] RedactText([string]$text) {
        $t = $this.Redact($text)
        if ([string]::IsNullOrEmpty($t)) { return $t }
        foreach ($r in $this.Net) { $t = $r.Rx.Replace($t, $r.Rep) }
        return $t
    }
}

class Logger {
    [string] $Path
    hidden [Redactor] $Red

    Logger([string]$path, [Redactor]$red) {
        $this.Path = $path
        $this.Red = $red
        try {
            $dir = [System.IO.Path]::GetDirectoryName($path)
            if ($dir -and -not [System.IO.Directory]::Exists($dir)) { [void][System.IO.Directory]::CreateDirectory($dir) }
        }
        catch { }
    }

    [void] Write([string]$level, [string]$message) {
        try {
            $ts = [datetime]::Now.ToString('yyyy-MM-dd HH:mm:ss', [Globalization.CultureInfo]::InvariantCulture)
            $safe = $message
            if ($null -ne $this.Red) { $safe = $this.Red.RedactText($message) }
            [System.IO.File]::AppendAllText($this.Path, ($ts + ' [' + $level + '] ' + $safe + [Environment]::NewLine))
        }
        catch { }
    }
    [void] Info([string]$m) { $this.Write('INFO', $m) }
    [void] Warn([string]$m) { $this.Write('WARN', $m) }
    [void] Error([string]$m) { $this.Write('ERROR', $m) }
}

# Findings and report
class Finding {
    [string] $Id
    [string] $Category
    [Severity] $Severity
    [string] $Title
    [string] $Detail
    [string] $Remedy
    [bool] $Blocking

    Finding([string]$id, [string]$category, [Severity]$severity, [string]$title, [string]$detail, [string]$remedy, [bool]$blocking) {
        $this.Id = $id
        $this.Category = $category
        $this.Severity = $severity
        $this.Title = $title
        $this.Detail = $detail
        $this.Remedy = $remedy
        $this.Blocking = $blocking
    }

    [string] Tag() {
        switch ([int]$this.Severity) {
            0 { return 'info' }
            1 { return ' ok ' }
            2 { return 'WARN' }
            3 { return 'FAIL' }
            default { return 'CRIT' }
        }
        return 'info'
    }
}

class Report {
    [object] $Findings
    [object] $Facts
    [object] $Excerpts
    # the repairs OfficeRescue can make for these findings (RepairInfo)
    [object] $Offers
    [datetime] $Started
    hidden [Redactor] $Red

    Report([Redactor]$redactor) {
        $this.Red = $redactor
        $this.Findings = [System.Collections.Generic.List[object]]::new()
        $this.Facts = [ordered]@{}
        $this.Excerpts = [ordered]@{}
        $this.Offers = @()
        $this.Started = [datetime]::Now
    }

    # typed fact (identity redaction only)
    [void] AddFact([string]$section, [string]$key, [object]$value) { $this.Put($section, $key, $value, $false) }
    # free-text fact (identity + IP redaction)
    [void] AddText([string]$section, [string]$key, [object]$value) { $this.Put($section, $key, $value, $true) }

    hidden [void] Put([string]$section, [string]$key, [object]$value, [bool]$net) {
        if (-not $this.Facts.Contains($section)) { $this.Facts[$section] = [ordered]@{} }
        $this.Facts[$section][$key] = $this.Scrub($value, $net)
    }

    hidden [object] Scrub([object]$v, [bool]$net) {
        if ($null -eq $v) { return $null }
        if ($v -is [string]) {
            if ($net) { return $this.Red.RedactText([string]$v) }
            return $this.Red.Redact([string]$v)
        }
        if ($v -is [bool] -or $v -is [int] -or $v -is [long] -or $v -is [double] -or $v -is [decimal]) { return $v }
        if ($v -is [datetime]) { return [Fmt]::Iso([datetime]$v) }
        if ($v -is [System.Collections.IEnumerable]) {
            $out = [System.Collections.Generic.List[object]]::new()
            foreach ($i in $v) { $out.Add($this.Scrub($i, $net)) }
            return $out.ToArray()
        }
        $s = [string]$v
        if ($net) { return $this.Red.RedactText($s) }
        return $this.Red.Redact($s)
    }

    [void] AddExcerpt([string]$name, [string[]]$lines) {
        $safe = [System.Collections.Generic.List[string]]::new()
        foreach ($l in $lines) { $safe.Add($this.Red.RedactText([Fmt]::Trunc($l, 240))) }
        $this.Excerpts[$name] = $safe.ToArray()
    }

    [object] Add([string]$id, [string]$category, [Severity]$severity, [string]$title, [string]$detail, [string]$remedy, [bool]$blocking) {
        $f = [Finding]::new($id, $category, $severity, $this.Red.RedactText($title), $this.Red.RedactText($detail), $this.Red.RedactText($remedy), $blocking)
        $this.Findings.Add($f)
        return $f
    }
    [object] Add([string]$id, [string]$category, [Severity]$severity, [string]$title, [string]$detail, [string]$remedy) {
        return $this.Add($id, $category, $severity, $title, $detail, $remedy, $false)
    }

    [bool] Has([string]$idPrefix) {
        foreach ($f in $this.Findings) { if ($f.Id -like ($idPrefix + '*')) { return $true } }
        return $false
    }

    [int] Count([Severity]$sev) {
        $n = 0
        foreach ($f in $this.Findings) { if ($f.Severity -eq $sev) { $n++ } }
        return $n
    }

    [object] Blockers() {
        $b = [System.Collections.Generic.List[object]]::new()
        foreach ($f in $this.Findings) { if ($f.Blocking -and [int]$f.Severity -ge 3) { $b.Add($f) } }
        return $b.ToArray()
    }

    hidden [string] Render([object]$v) {
        if ($null -eq $v) { return '' }
        if ($v -is [bool]) { if ($v) { return 'true' } else { return 'false' } }
        if ($v -is [System.Collections.IEnumerable] -and -not ($v -is [string])) {
            $parts = [System.Collections.Generic.List[string]]::new()
            foreach ($i in $v) { $parts.Add([string]$i) }
            return ($parts.ToArray() -join '; ')
        }
        return [string]$v
    }

    # most severe first, insertion order kept inside a severity
    hidden [object] Sorted() {
        $out = [System.Collections.Generic.List[object]]::new()
        for ($s = 4; $s -ge 0; $s--) {
            foreach ($f in $this.Findings) { if ([int]$f.Severity -eq $s) { $out.Add($f) } }
        }
        return $out.ToArray()
    }

    [string] ToText([object]$hypotheses, [string]$toolVersion, [object]$meta) {
        $sb = [System.Text.StringBuilder]::new()
        [void]$sb.AppendLine('OfficeRescue diagnostic report  v' + $toolVersion)
        [void]$sb.AppendLine('generated: ' + [Fmt]::Iso([datetime]::Now))
        if ($null -ne $meta) { foreach ($k in $meta.Keys) { [void]$sb.AppendLine($k + ': ' + $this.Render($meta[$k])) } }
        [void]$sb.AppendLine('All identity data (user, host, SID, e-mail, IP, MAC, keys) is redacted. Review before sharing.')
        [void]$sb.AppendLine('')
        [void]$sb.AppendLine('SUMMARY  critical=' + $this.Count([Severity]::Critical) + '  fail=' + $this.Count([Severity]::Fail) + '  warn=' + $this.Count([Severity]::Warn) + '  ok=' + $this.Count([Severity]::Pass))
        [void]$sb.AppendLine('------------------------------------------------------------------------')
        $sorted = $this.Sorted()
        $passes = [System.Collections.Generic.List[string]]::new()
        foreach ($f in $sorted) {
            if ($f.Severity -eq [Severity]::Pass) { $passes.Add($f.Title); continue }
            $flag = ''
            if ($f.Blocking) { $flag = '  [blocks install]' }
            [void]$sb.AppendLine('[' + $f.Tag() + '] ' + $f.Id + $flag)
            [void]$sb.AppendLine('       ' + $f.Title)
            if ($f.Detail) { [void]$sb.AppendLine('       why: ' + $f.Detail) }
            if ($f.Remedy) { [void]$sb.AppendLine('       fix: ' + $f.Remedy) }
        }
        if ($passes.Count -gt 0) {
            [void]$sb.AppendLine('')
            [void]$sb.AppendLine('CHECKED AND FINE')
            foreach ($p in $passes) { [void]$sb.AppendLine('  [ ok ] ' + $p) }
        }
        if ($null -ne $hypotheses -and @($hypotheses).Count -gt 0) {
            [void]$sb.AppendLine('')
            [void]$sb.AppendLine('LIKELY ROOT CAUSES (ranked)')
            [void]$sb.AppendLine('------------------------------------------------------------------------')
            $rank = 1
            foreach ($h in $hypotheses) {
                [void]$sb.AppendLine([string]$rank + '. ' + $h.Title + '  (' + $h.Strength() + ')')
                foreach ($e in $h.Evidence) { [void]$sb.AppendLine('     - ' + $e) }
                [void]$sb.AppendLine('     plan: ' + $h.Plan)
                $rank++
            }
        }
        if (@($this.Offers).Count -gt 0) {
            [void]$sb.AppendLine('')
            [void]$sb.AppendLine('WHAT OFFICERESCUE CAN FIX')
            [void]$sb.AppendLine('------------------------------------------------------------------------')
            $ids = [System.Collections.Generic.List[string]]::new()
            foreach ($o in $this.Offers) {
                $mark = '[ ]'
                if ($o.Ticked) { $mark = '[x]'; $ids.Add($o.Id) }
                [void]$sb.AppendLine($mark + ' ' + $o.Id + '  ' + $o.Title + '  (' + $o.Time + ')')
                if ($o.Reason) { [void]$sb.AppendLine('       for: ' + $this.Red.RedactText($o.Reason)) }
                [void]$sb.AppendLine('       what: ' + $o.What)
            }
            [void]$sb.AppendLine('In the window: tick them and press "Fix the ticked problems". From PowerShell, as administrator:')
            if ($ids.Count -eq 0) { foreach ($o in $this.Offers) { $ids.Add($o.Id) } }
            [void]$sb.AppendLine('  .\OfficeRescue.ps1 -Mode Repair -Fix ' + ($ids.ToArray() -join ','))
        }
        [void]$sb.AppendLine('')
        [void]$sb.AppendLine('FACTS')
        [void]$sb.AppendLine('------------------------------------------------------------------------')
        foreach ($sec in $this.Facts.Keys) {
            [void]$sb.AppendLine('[' + $sec + ']')
            $d = $this.Facts[$sec]
            foreach ($k in $d.Keys) { [void]$sb.AppendLine('  ' + $k + ' = ' + $this.Render($d[$k])) }
        }
        if ($this.Excerpts.Count -gt 0) {
            [void]$sb.AppendLine('')
            [void]$sb.AppendLine('LOG / EVENT EXCERPTS (redacted, trimmed)')
            [void]$sb.AppendLine('------------------------------------------------------------------------')
            foreach ($name in $this.Excerpts.Keys) {
                [void]$sb.AppendLine('[' + $name + ']')
                foreach ($l in $this.Excerpts[$name]) { [void]$sb.AppendLine('  ' + $l) }
            }
        }
        return $sb.ToString()
    }

    [string] ToJson([object]$hypotheses, [string]$toolVersion, [object]$meta) {
        $f = [System.Collections.Generic.List[object]]::new()
        foreach ($x in $this.Findings) {
            $f.Add([ordered]@{ id = $x.Id; category = $x.Category; severity = $x.Severity.ToString(); blocking = $x.Blocking; title = $x.Title; detail = $x.Detail; remedy = $x.Remedy })
        }
        $h = [System.Collections.Generic.List[object]]::new()
        if ($null -ne $hypotheses) {
            foreach ($x in $hypotheses) { $h.Add([ordered]@{ id = $x.Id; title = $x.Title; strength = $x.Strength(); score = $x.Score; evidence = @($x.Evidence); plan = $x.Plan }) }
        }
        $fx = [System.Collections.Generic.List[object]]::new()
        foreach ($o in $this.Offers) { $fx.Add([ordered]@{ id = $o.Id; title = $o.Title; ticked = [bool]$o.Ticked; time = $o.Time; restart = [bool]$o.Restart; reason = $this.Red.RedactText([string]$o.Reason) }) }
        $doc = [ordered]@{
            tool       = 'OfficeRescue'
            version    = $toolVersion
            generated  = [Fmt]::Iso([datetime]::Now)
            meta       = $meta
            findings   = $f.ToArray()
            hypotheses = $h.ToArray()
            repairs    = $fx.ToArray()
            facts      = $this.Facts
            excerpts   = $this.Excerpts
        }
        $json = $doc | ConvertTo-Json -Depth 8
        return $json.Replace('\u003c', '<').Replace('\u003e', '>').Replace('\u0027', "'").Replace('\u0026', '&')
    }
}

class Ctx {
    [string] $Mode = 'Diagnose'
    [string] $ScriptDir = ''
    [string] $OutDir = ''
    [string] $WorkDir = ''
    # set when no safe work folder could be made; nothing that runs downloaded programs may start then
    [string] $WorkProblem = ''
    [string] $Stamp = ''
    [string] $Version = ''
    [string] $PSVer = ''
    [string] $PSEdition = ''
    [bool] $IsAdmin = $false
    [bool] $Deep = $false
    [bool] $DryRun = $false
    [bool] $Yes = $false
    [bool] $Force = $false
    [bool] $Interactive = $false
    [bool] $Aggressive = $false
    [bool] $Silent = $false
    [bool] $NoUpdates = $false
    [bool] $NoRestorePoint = $false
    [bool] $NoClipboard = $false
    [bool] $HideConsole = $false
    [bool] $KeepSource = $false
    [bool] $SkipSig = $false
    [string] $OdtPath = ''
    [string] $ProductKey = 'Auto'
    [string] $Arch = 'Auto'
    [string] $Channel = ''
    [string] $Language = 'MatchOS'
    [string] $Apps = 'Word,Excel,PowerPoint'
    [string] $TemplatePath = ''
    # -Mode Repair: the repair ids to run
    [string] $Fix = ''
    # measured by the check: what "Free up disk space" and "Empty the Recycle Bin" would free (-1 = not measured)
    [long] $Freeable = -1
    [long] $Recycle = -1
    [int] $StallMinutes = 12
    [int] $MaxAttempts = 2
    [bool] $EventStream = $false
    [bool] $Escalate = $false
    [string] $Demo = ''
    [bool] $DemoFast = $false
    [string] $CancelFile = ''
    [string] $AddOns = ''
    [string] $ScriptPath = ''
    [int] $ParentPid = 0
    [datetime] $ParentCheckedAt = [datetime]::MinValue
    [bool] $ParentGone = $false
    [string] $ResultMessage = ''
    [Redactor] $Redactor
    [Logger] $Log
    [Report] $Report

    # True when the front end asked for a stop (the cancel file appeared) or has gone away.
    [bool] Cancelled() {
        if (-not [string]::IsNullOrEmpty($this.CancelFile) -and [System.IO.File]::Exists($this.CancelFile)) { return $true }
        if ($this.ParentPid -gt 0) {
            if ($this.ParentGone) { return $true }
            $now = [datetime]::Now
            if (($now - $this.ParentCheckedAt).TotalSeconds -ge 3) {
                $this.ParentCheckedAt = $now
                try { [void][System.Diagnostics.Process]::GetProcessById($this.ParentPid) }
                catch { $this.ParentGone = $true }
            }
            return $this.ParentGone
        }
        return $false
    }
}

class Json {
    static [string] Esc([string]$s) {
        if ($null -eq $s) { return '' }
        $sb = [System.Text.StringBuilder]::new($s.Length + 8)
        foreach ($ch in $s.ToCharArray()) {
            $n = [int]$ch
            if ($ch -eq [char]'"') { [void]$sb.Append('\"') }
            elseif ($ch -eq [char]'\') { [void]$sb.Append('\\') }
            elseif ($n -eq 10) { [void]$sb.Append('\n') }
            elseif ($n -eq 13) { [void]$sb.Append('\r') }
            elseif ($n -eq 9) { [void]$sb.Append('\t') }
            elseif ($n -lt 32 -or $n -gt 126) { [void]$sb.Append('\u' + $n.ToString('x4')) }
            else { [void]$sb.Append($ch) }
        }
        return $sb.ToString()
    }

    static [string] Value([object]$v) {
        if ($null -eq $v) { return 'null' }
        if ($v -is [bool]) { if ($v) { return 'true' } else { return 'false' } }
        if ($v -is [string]) { return '"' + [Json]::Esc($v) + '"' }
        if ($v -is [char]) { return '"' + [Json]::Esc([string]$v) + '"' }
        if ($v -is [datetime]) { return '"' + [Json]::Esc($v.ToString('yyyy-MM-ddTHH:mm:ss', [Globalization.CultureInfo]::InvariantCulture)) + '"' }
        if ($v -is [enum]) { return '"' + [Json]::Esc($v.ToString()) + '"' }
        if ($v -is [double] -or $v -is [single]) {
            $d = [double]$v
            if ([double]::IsNaN($d) -or [double]::IsInfinity($d)) { return 'null' }
            return $d.ToString('R', [Globalization.CultureInfo]::InvariantCulture)
        }
        if ($v -is [int] -or $v -is [long] -or $v -is [int16] -or $v -is [byte] -or $v -is [uint32] -or $v -is [uint64] -or $v -is [uint16] -or $v -is [decimal]) {
            return ([System.Convert]::ToString($v, [Globalization.CultureInfo]::InvariantCulture))
        }
        if ($v -is [System.Collections.IDictionary]) {
            $parts = [System.Collections.Generic.List[string]]::new()
            foreach ($k in $v.Keys) { $parts.Add('"' + [Json]::Esc([string]$k) + '":' + [Json]::Value($v[$k])) }
            return '{' + ($parts.ToArray() -join ',') + '}'
        }
        if ($v -is [System.Collections.IEnumerable]) {
            $items = [System.Collections.Generic.List[string]]::new()
            foreach ($x in $v) { $items.Add([Json]::Value($x)) }
            return '[' + ($items.ToArray() -join ',') + ']'
        }
        return '"' + [Json]::Esc([string]$v) + '"'
    }
}

# One JSON object per line on stdout, each starting with a fixed prefix, so a parent process
# (the GUI) can follow the engine without scraping console text.
class EventBus {
    static [bool] $Enabled = $false
    static [long] $Count = 0
    static [string] $Prefix = '@@OR@@'

    static [void] Emit([string]$type, [System.Collections.IDictionary]$data) {
        if (-not [EventBus]::Enabled) { return }
        [EventBus]::Count = [EventBus]::Count + 1
        $obj = [ordered]@{ t = $type; n = [EventBus]::Count }
        if ($null -ne $data) { foreach ($k in $data.Keys) { $obj[[string]$k] = $data[$k] } }
        $line = [EventBus]::Prefix + [Json]::Value($obj)
        try {
            [Console]::Out.WriteLine($line)
            [Console]::Out.Flush()
        }
        catch { }
    }

    static [void] Log([string]$level, [string]$text) {
        [EventBus]::Emit('log', @{ level = $level; text = $text })
    }

    # Declares the steps of the run up front, as 'id|title' pairs, so a front end can draw them.
    static [void] Plan([string[]]$phases) {
        $list = [System.Collections.Generic.List[object]]::new()
        foreach ($p in $phases) {
            $i = $p.IndexOf('|')
            $list.Add(@{ id = $p.Substring(0, $i); title = $p.Substring($i + 1) })
        }
        [EventBus]::Emit('plan', @{ phases = $list.ToArray() })
    }

    # state: start | ok | warn | fail | skip
    static [void] Phase([string]$id, [string]$state, [string]$note) {
        [EventBus]::Emit('phase', @{ id = $id; state = $state; note = $note })
    }

    static [void] Done([int]$code, [bool]$ok, [bool]$restart, [string]$message) {
        [EventBus]::Emit('done', @{ code = $code; ok = $ok; restart = $restart; message = $message })
    }
}

class NativeResult {
    [int] $ExitCode = -1
    [string] $StdOut = ''
    [string] $StdErr = ''
    [bool] $Started = $false
    [bool] $TimedOut = $false
    [double] $Seconds = 0
    [string] $Error = ''

    [string] Combined() { return (($this.StdOut + [Environment]::NewLine + $this.StdErr).Trim()) }
    [bool] Ok() { return ($this.Started -and (-not $this.TimedOut) -and $this.ExitCode -eq 0) }
}

class NativeProc {
    # Full path to a System32 tool (never rely on PATH while elevated).
    static [string] Sys32([string]$exe) {
        return [EnvUtil]::Join([EnvUtil]::Join([EnvUtil]::Get('SystemRoot'), 'System32'), $exe)
    }

    # Windows command-line quoting (CommandLineToArgvW rules).
    static [string] Quote([string]$arg) {
        if ($null -eq $arg -or $arg.Length -eq 0) { return '""' }
        if ($arg -notmatch '[\s"]') { return $arg }
        $sb = [System.Text.StringBuilder]::new()
        [void]$sb.Append('"')
        $backslashes = 0
        foreach ($ch in $arg.ToCharArray()) {
            if ($ch -eq [char]'\') { $backslashes++; continue }
            if ($ch -eq [char]'"') {
                [void]$sb.Append([char]'\', ($backslashes * 2 + 1))
                [void]$sb.Append([char]'"')
                $backslashes = 0
                continue
            }
            if ($backslashes -gt 0) { [void]$sb.Append([char]'\', $backslashes); $backslashes = 0 }
            [void]$sb.Append($ch)
        }
        if ($backslashes -gt 0) { [void]$sb.Append([char]'\', ($backslashes * 2)) }
        [void]$sb.Append('"')
        return $sb.ToString()
    }

    static [string] JoinArgs([string[]]$argv) {
        if ($null -eq $argv -or $argv.Length -eq 0) { return '' }
        $parts = [System.Collections.Generic.List[string]]::new()
        foreach ($a in $argv) { $parts.Add([NativeProc]::Quote($a)) }
        return ($parts.ToArray() -join ' ')
    }

    # Runs a console tool, captures stdout/stderr without deadlocks, enforces a timeout.
    static [NativeResult] Run([string]$file, [string[]]$argv, [int]$timeoutSec) {
        $r = [NativeResult]::new()
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $p = $null
        try {
            $psi = New-Object System.Diagnostics.ProcessStartInfo
            $psi.FileName = $file
            $psi.Arguments = [NativeProc]::JoinArgs($argv)
            $psi.UseShellExecute = $false
            $psi.CreateNoWindow = $true
            $psi.RedirectStandardOutput = $true
            $psi.RedirectStandardError = $true
            $psi.RedirectStandardInput = $true
            $p = [System.Diagnostics.Process]::Start($psi)
            $r.Started = $true
            try { $p.StandardInput.Close() } catch { }
            $outTask = $p.StandardOutput.ReadToEndAsync()
            $errTask = $p.StandardError.ReadToEndAsync()
            if ($p.WaitForExit($timeoutSec * 1000)) {
                $p.WaitForExit()
                $r.ExitCode = $p.ExitCode
            }
            else {
                $r.TimedOut = $true
                try { $p.Kill() } catch { }
                [void]$p.WaitForExit(3000)
            }
            if ($outTask.Wait(5000)) { $r.StdOut = $outTask.Result }
            if ($errTask.Wait(5000)) { $r.StdErr = $errTask.Result }
        }
        catch { $r.Error = $_.Exception.Message }
        finally {
            if ($null -ne $p) { $p.Dispose() }
            $sw.Stop()
            $r.Seconds = [Math]::Round($sw.Elapsed.TotalSeconds, 1)
        }
        return $r
    }

    static [NativeResult] Run([string]$file, [string[]]$argv) {
        return [NativeProc]::Run($file, $argv, 60)
    }

    static [void] KillTree([int]$processId) {
        try {
            [void][NativeProc]::Run([NativeProc]::Sys32('taskkill.exe'), @('/F', '/T', '/PID', [string]$processId), 30)
        }
        catch { }
    }
}

class RegUtil {
    static [object] Open([string]$hive, [string]$view, [string]$subKey) {
        $key = $null
        try {
            $h = [Microsoft.Win32.RegistryHive]::LocalMachine
            if ($hive -eq 'HKCU') { $h = [Microsoft.Win32.RegistryHive]::CurrentUser }
            $v = [Microsoft.Win32.RegistryView]::Registry64
            if ($view -eq '32') { $v = [Microsoft.Win32.RegistryView]::Registry32 }
            $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey($h, $v)
            try { $key = $base.OpenSubKey($subKey, $false) } finally { $base.Dispose() }
        }
        catch { $key = $null }
        return $key
    }

    static [bool] KeyExists([string]$hive, [string]$view, [string]$subKey) {
        $k = [RegUtil]::Open($hive, $view, $subKey)
        if ($null -eq $k) { return $false }
        $k.Dispose()
        return $true
    }

    static [object] Get([string]$hive, [string]$view, [string]$subKey, [string]$name) {
        $result = $null
        $k = [RegUtil]::Open($hive, $view, $subKey)
        if ($null -ne $k) {
            try { $result = $k.GetValue($name, $null) }
            catch { $result = $null }
            finally { $k.Dispose() }
        }
        return $result
    }

    static [string] GetString([string]$hive, [string]$view, [string]$subKey, [string]$name) {
        $v = [RegUtil]::Get($hive, $view, $subKey, $name)
        if ($null -eq $v) { return '' }
        return [string]$v
    }

    static [int] GetInt([string]$hive, [string]$view, [string]$subKey, [string]$name, [int]$default) {
        $v = [RegUtil]::Get($hive, $view, $subKey, $name)
        $result = $default
        if ($null -ne $v) {
            try { $result = [int]$v } catch { $result = $default }
        }
        return $result
    }

    static [string[]] SubKeyNames([string]$hive, [string]$view, [string]$subKey) {
        $names = [string[]]@()
        $k = [RegUtil]::Open($hive, $view, $subKey)
        if ($null -ne $k) {
            try { $names = [string[]]$k.GetSubKeyNames() }
            catch { $names = [string[]]@() }
            finally { $k.Dispose() }
        }
        return $names
    }

    static [string[]] ValueNames([string]$hive, [string]$view, [string]$subKey) {
        $names = [string[]]@()
        $k = [RegUtil]::Open($hive, $view, $subKey)
        if ($null -ne $k) {
            try { $names = [string[]]$k.GetValueNames() }
            catch { $names = [string[]]@() }
            finally { $k.Dispose() }
        }
        return $names
    }
}

class CimUtil {
    static [string] $LastError = ''

    static [object[]] Query([string]$className, [string]$ns, [string]$filter) {
        $result = @()
        try {
            $p = @{ ClassName = $className; ErrorAction = 'Stop' }
            if ($ns) { $p['Namespace'] = $ns }
            if ($filter) { $p['Filter'] = $filter }
            $result = @(Get-CimInstance @p)
        }
        catch { [CimUtil]::LastError = $_.Exception.Message }
        return $result
    }
    static [object[]] Query([string]$className) { return [CimUtil]::Query($className, '', '') }
    static [object[]] Query([string]$className, [string]$ns) { return [CimUtil]::Query($className, $ns, '') }

    static [object] First([string]$className, [string]$ns, [string]$filter) {
        $rows = [CimUtil]::Query($className, $ns, $filter)
        if ($rows.Count -gt 0) { return $rows[0] }
        return $null
    }
    static [object] First([string]$className) { return [CimUtil]::First($className, '', '') }
    static [object] First([string]$className, [string]$ns) { return [CimUtil]::First($className, $ns, '') }
}

class FsUtil {
    static [bool] DirExists([string]$p) {
        if ([string]::IsNullOrEmpty($p)) { return $false }
        return [System.IO.Directory]::Exists($p)
    }
    static [bool] FileExists([string]$p) {
        if ([string]::IsNullOrEmpty($p)) { return $false }
        return [System.IO.File]::Exists($p)
    }

    # True when the path is inside Program Files (either one). OfficeRescue is installed there, but its reports belong
    # somewhere the person can find them, so they are not written into that folder.
    static [bool] IsUnderProgramFiles([string]$path) {
        if ([string]::IsNullOrWhiteSpace($path)) { return $false }
        $full = $path
        try { $full = [System.IO.Path]::GetFullPath($path) } catch { $full = $path }
        $sep = [System.IO.Path]::DirectorySeparatorChar
        foreach ($name in @('ProgramFiles', 'ProgramFiles(x86)', 'ProgramW6432')) {
            $root = [EnvUtil]::Get($name)
            if ([string]::IsNullOrWhiteSpace($root)) { continue }
            $prefix = $root.TrimEnd([char]'\', [char]'/') + $sep
            if ($full.StartsWith($prefix, [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
        }
        return $false
    }

    static [string] FirstWritable([string[]]$candidates) {
        foreach ($c in $candidates) {
            if ([string]::IsNullOrWhiteSpace($c)) { continue }
            try {
                if (-not [System.IO.Directory]::Exists($c)) { [void][System.IO.Directory]::CreateDirectory($c) }
                $probe = [System.IO.Path]::Combine($c, ('.w' + [guid]::NewGuid().ToString('N')))
                [System.IO.File]::WriteAllText($probe, 'x')
                [System.IO.File]::Delete($probe)
                return $c
            }
            catch { }
        }
        return ''
    }

    static [string] EnsureDir([string]$p) {
        if (-not [System.IO.Directory]::Exists($p)) { [void][System.IO.Directory]::CreateDirectory($p) }
        return $p
    }

    # Administrators + SYSTEM only (well-known SIDs, so it works on any Windows language).
    # Prevents a standard user from swapping setup.exe between verification and execution.
    static [bool] SecureDir([string]$path) {
        $r = [NativeProc]::Run([NativeProc]::Sys32('icacls.exe'), @($path, '/inheritance:r', '/grant:r', '*S-1-5-32-544:(OI)(CI)F', '*S-1-5-18:(OI)(CI)F'), 30)
        return $r.Ok()
    }

    # Files / bytes under a folder, with entry and time budgets. Skips reparse points.
    # Size, file count and newest write time (UTC ticks) of a folder tree, bounded by entries and seconds.
    static [hashtable] Measure([string]$root, [int]$maxEntries, [int]$maxSeconds) {
        $res = @{ Files = 0; Bytes = [long]0; Truncated = $false; NewestTicks = [long]0 }
        if (-not [System.IO.Directory]::Exists($root)) { return $res }
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $stack = [System.Collections.Generic.Stack[string]]::new()
        $stack.Push($root)
        while ($stack.Count -gt 0) {
            if ($res.Files -ge $maxEntries -or $sw.Elapsed.TotalSeconds -gt $maxSeconds) { $res.Truncated = $true; break }
            $d = $stack.Pop()
            try {
                foreach ($f in [System.IO.Directory]::EnumerateFiles($d)) {
                    try {
                        $fi = [System.IO.FileInfo]::new($f)
                        $res.Bytes += $fi.Length
                        $res.Files++
                        $tk = $fi.LastWriteTimeUtc.Ticks
                        if ($tk -gt $res.NewestTicks) { $res.NewestTicks = $tk }
                    }
                    catch { }
                }
            }
            catch { }
            try {
                foreach ($sd in [System.IO.Directory]::EnumerateDirectories($d)) {
                    $isLink = $false
                    try { $isLink = (([System.IO.File]::GetAttributes($sd) -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) } catch { }
                    if (-not $isLink) { $stack.Push($sd) }
                }
            }
            catch { }
        }
        return $res
    }

    # The most recently written files of several folder trees (newest first), bounded by entries and seconds.
    static [string[]] Newest([string[]]$roots, [int]$take, [int]$maxEntries, [int]$maxSeconds) {
        $found = [System.Collections.Generic.List[object]]::new()
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $seen = 0
        foreach ($root in $roots) {
            if ([string]::IsNullOrEmpty($root) -or -not [System.IO.Directory]::Exists($root)) { continue }
            $stack = [System.Collections.Generic.Stack[string]]::new()
            $stack.Push($root)
            while ($stack.Count -gt 0) {
                if ($seen -ge $maxEntries -or $sw.Elapsed.TotalSeconds -gt $maxSeconds) { break }
                $d = $stack.Pop()
                try {
                    foreach ($f in [System.IO.Directory]::EnumerateFiles($d)) {
                        $seen++
                        try { $found.Add([pscustomobject]@{ Path = $f; Ticks = ([System.IO.FileInfo]::new($f)).LastWriteTimeUtc.Ticks }) } catch { }
                    }
                }
                catch { }
                try {
                    foreach ($sd in [System.IO.Directory]::EnumerateDirectories($d)) {
                        $isLink = $false
                        try { $isLink = (([System.IO.File]::GetAttributes($sd) -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) } catch { }
                        if (-not $isLink) { $stack.Push($sd) }
                    }
                }
                catch { }
            }
        }
        $sorted = @($found | Sort-Object -Property Ticks -Descending | Select-Object -First $take)
        $out = [System.Collections.Generic.List[string]]::new()
        foreach ($o in $sorted) { $out.Add([string]$o.Path) }
        return $out.ToArray()
    }

    # Last lines of a (possibly locked / UTF-16) text file.
    static [string[]] Tail([string]$path, [int]$maxLines, [int]$maxBytes) {
        $lines = [string[]]@()
        try {
            $fs = [System.IO.FileStream]::new($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
            try {
                $head = New-Object byte[] 2
                $hn = $fs.Read($head, 0, 2)
                $utf16 = ($hn -eq 2 -and $head[0] -eq 255 -and $head[1] -eq 254)
                $len = $fs.Length
                $start = [long][Math]::Max(0, ($len - $maxBytes))
                if ($utf16 -and ($start % 2) -ne 0) { $start++ }
                [void]$fs.Seek($start, [System.IO.SeekOrigin]::Begin)
                $count = [int]($len - $start)
                $buf = New-Object byte[] $count
                $read = $fs.Read($buf, 0, $count)
                $enc = [System.Text.Encoding]::UTF8
                if ($utf16) { $enc = [System.Text.Encoding]::Unicode }
                $text = $enc.GetString($buf, 0, $read)
                $all = [regex]::Split($text, '\r?\n')
                if ($start -gt 0 -and $all.Length -gt 1) { $all = $all[1..($all.Length - 1)] }
                $keep = [System.Collections.Generic.List[string]]::new()
                foreach ($l in $all) { if ($l.Trim().Length -gt 0) { $keep.Add($l.TrimEnd([char]0)) } }
                if ($keep.Count -gt $maxLines) { $keep.RemoveRange(0, $keep.Count - $maxLines) }
                $lines = $keep.ToArray()
            }
            finally { $fs.Dispose() }
        }
        catch { $lines = [string[]]@() }
        return $lines
    }
}

# The work folder holds the Microsoft programs that OfficeRescue downloads and runs as administrator, so
# only administrators may be able to change it. Any account can create folders in ProgramData (and in the
# root of a drive), so a folder that already exists is only used when its owner and its permissions show
# that no other account can change it. Otherwise it is moved aside and a new one is made.
class WorkFolder {
    # Administrators, SYSTEM, TrustedInstaller, and the account OfficeRescue itself runs as.
    static [string[]] TrustedSids([string]$self) {
        $l = [System.Collections.Generic.List[string]]::new()
        foreach ($s in @('S-1-5-32-544', 'S-1-5-18', 'S-1-5-80-956008885-3418522649-1831038044-1853292631-2271478464')) { $l.Add($s) }
        if (-not [string]::IsNullOrEmpty($self)) { $l.Add($self) }
        return $l.ToArray()
    }

    # Rights that let an account add, replace or delete files, or change the permissions: write and append
    # data, extended and plain attributes, delete child, delete, change permissions, take ownership, and the
    # generic write / all bits that inherited entries can carry.
    static [long] WriteMask() { return [long]0x500D0156 }

    # The decision itself, kept free of Windows calls so the self-test can check it anywhere.
    # $aces holds 'Allow;S-1-...;rights' or 'Deny;S-1-...;rights' strings. Returns '' when only trusted
    # accounts own the item and can change it, otherwise the reason in plain words.
    static [string] Problem([string]$owner, [string[]]$aces, [bool]$isLink, [string[]]$trusted) {
        if ($isLink) { return 'it is a link to another place' }
        if ([string]::IsNullOrEmpty($owner)) { return 'its owner could not be read' }
        if ($trusted -notcontains $owner) { return ('it belongs to another account (' + $owner + ')') }
        foreach ($a in $aces) {
            $p = ([string]$a).Split([char]';')
            if ($p.Length -ne 3) { return 'its permissions could not be read' }
            if ($p[0] -ne 'Allow') { continue }
            $rights = [long]0
            if (-not [long]::TryParse($p[2], [ref]$rights)) { return 'its permissions could not be read' }
            if (($rights -band [WorkFolder]::WriteMask()) -eq 0) { continue }
            if ($trusted -notcontains $p[1]) { return ('another account can change it (' + $p[1] + ')') }
        }
        return ''
    }

    # True when this process runs with administrator rights (checked by SID, so any Windows language works).
    static [bool] IsAdmin() {
        $ok = $false
        try {
            $wi = 'System.Security.Principal.WindowsIdentity' -as [type]
            $wp = 'System.Security.Principal.WindowsPrincipal' -as [type]
            $sidType = 'System.Security.Principal.SecurityIdentifier' -as [type]
            if ($null -ne $wi -and $null -ne $wp -and $null -ne $sidType) {
                $principal = New-Object -TypeName $wp.FullName -ArgumentList $wi::GetCurrent()
                $ok = [bool]$principal.IsInRole((New-Object -TypeName $sidType.FullName -ArgumentList 'S-1-5-32-544'))
            }
        }
        catch { $ok = $false }
        return $ok
    }

    static [string] CurrentSid() {
        $sid = ''
        try {
            $wi = 'System.Security.Principal.WindowsIdentity' -as [type]
            if ($null -ne $wi) { $sid = [string]$wi::GetCurrent().User.Value }
        }
        catch { $sid = '' }
        return $sid
    }

    # Owner, access entries and link flag of a file or folder (Windows only).
    static [hashtable] Read([string]$path) {
        $res = @{ Owner = ''; Aces = [string[]]@(); IsLink = $false; Error = '' }
        try {
            $res.IsLink = (([System.IO.File]::GetAttributes($path) -band [System.IO.FileAttributes]::ReparsePoint) -ne 0)
            $sidType = 'System.Security.Principal.SecurityIdentifier' -as [type]
            $acl = Get-Acl -LiteralPath $path -ErrorAction Stop
            $res.Owner = [string]$acl.GetOwner($sidType).Value
            $l = [System.Collections.Generic.List[string]]::new()
            foreach ($r in $acl.GetAccessRules($true, $true, $sidType)) {
                $bits = [long][int]$r.FileSystemRights
                if ($bits -lt 0) { $bits += 4294967296 }
                $l.Add([string]$r.AccessControlType + ';' + [string]$r.IdentityReference.Value + ';' + [string]$bits)
            }
            $res.Aces = $l.ToArray()
        }
        catch { $res.Error = $_.Exception.Message }
        return $res
    }

    # '' when the folder is safe to use. The folder itself must be owned and changeable only by trusted
    # accounts. What is directly inside must be owned by them and must not be a link; anything someone else
    # put there while the folder was still open to them would show up as owned by that account.
    static [string] Check([string]$root, [string[]]$trusted) {
        if (-not [System.IO.Directory]::Exists($root)) { return 'it is not a folder' }
        $top = [WorkFolder]::Read($root)
        if ($top.Error) { return ('its permissions could not be read: ' + $top.Error) }
        $why = [WorkFolder]::Problem($top.Owner, $top.Aces, $top.IsLink, $trusted)
        if ($why) { return $why }
        $entries = [string[]]@()
        try { $entries = [System.IO.Directory]::GetFileSystemEntries($root) }
        catch { return ('it could not be listed: ' + $_.Exception.Message) }
        if ($entries.Length -gt 500) { return 'it holds too many items to check' }
        foreach ($e in $entries) {
            $s = [WorkFolder]::Read($e)
            if ($s.Error) { return ([System.IO.Path]::GetFileName($e) + ': its permissions could not be read') }
            $why = [WorkFolder]::Problem($s.Owner, [string[]]@(), $s.IsLink, $trusted)
            if ($why) { return ([System.IO.Path]::GetFileName($e) + ': ' + $why) }
        }
        return ''
    }

    # Makes the folder with a protected permission list (full control for Administrators and SYSTEM, nothing
    # inherited), so no other account can put anything in it, not even for a moment. Returns '' or the error.
    # If the folder appeared in the meantime nothing is changed here; the caller checks it again.
    static [string] CreateSecure([string]$path) {
        $sec = $null
        $secType = 'System.Security.AccessControl.DirectorySecurity' -as [type]
        try {
            $sidType = 'System.Security.Principal.SecurityIdentifier' -as [type]
            $ruleType = 'System.Security.AccessControl.FileSystemAccessRule' -as [type]
            if ($null -ne $secType -and $null -ne $sidType -and $null -ne $ruleType) {
                $sec = New-Object -TypeName $secType.FullName
                $sec.SetAccessRuleProtection($true, $false)
                foreach ($s in @('S-1-5-32-544', 'S-1-5-18')) {
                    $id = New-Object -TypeName $sidType.FullName -ArgumentList $s
                    $rule = New-Object -TypeName $ruleType.FullName -ArgumentList @($id, 'FullControl', 'ContainerInherit, ObjectInherit', 'None', 'Allow')
                    $sec.AddAccessRule($rule)
                }
            }
        }
        catch { $sec = $null }
        if ($null -ne $sec) {
            # Called directly, not through reflection: PowerShell then passes the permission object itself.
            # (New-Object wraps what it makes, and reflection cannot unwrap it in Windows PowerShell 5.1.)
            try {
                if ($null -ne [System.IO.Directory].GetMethod('CreateDirectory', [type[]]@([string], $secType))) {
                    # Windows PowerShell 5.1 (.NET Framework)
                    [void][System.IO.Directory]::CreateDirectory($path, $sec)
                    return ''
                }
                $ext = 'System.IO.FileSystemAclExtensions' -as [type]
                if ($null -ne $ext) {
                    # PowerShell 7 (.NET)
                    $ext::Create([System.IO.DirectoryInfo]::new($path), $sec)
                    return ''
                }
            }
            catch { }
        }
        # last resort: an ordinary folder, closed to other accounts straight away (Check finds anything that
        # slipped in before that)
        try {
            [void][System.IO.Directory]::CreateDirectory($path)
            if (-not [FsUtil]::SecureDir($path)) { return 'its permissions could not be set' }
        }
        catch { return $_.Exception.Message }
        return ''
    }

    # Returns @{ Path; Problem; Notes }. Path is the folder to use (it changes only when an unsafe folder
    # could not be moved aside); Problem is '' when Path is safe for running downloaded programs.
    static [hashtable] Prepare([string]$path) {
        $notes = [System.Collections.Generic.List[string]]::new()
        $res = @{ Path = $path; Problem = ''; Notes = $notes }
        $trusted = [WorkFolder]::TrustedSids([WorkFolder]::CurrentSid())
        $exists = ([System.IO.Directory]::Exists($path) -or [System.IO.File]::Exists($path))
        if ($exists) {
            $why = [WorkFolder]::Check($path, $trusted)
            if ($why.Length -eq 0) { return $res }
            $aside = $path.TrimEnd([char]'\') + '.untrusted-' + [Fmt]::Stamp() + '-' + [guid]::NewGuid().ToString('N').Substring(0, 6)
            try {
                if ([System.IO.Directory]::Exists($path)) { [System.IO.Directory]::Move($path, $aside) }
                else { [System.IO.File]::Move($path, $aside) }
                $notes.Add('The work folder ' + $path + ' was not safe (' + $why + '). It was moved to ' + $aside + ' and a new one was made.')
            }
            catch {
                $fresh = [System.IO.Path]::Combine([System.IO.Path]::GetDirectoryName($path.TrimEnd([char]'\')), 'OfficeRescue-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
                $notes.Add('The work folder ' + $path + ' was not safe (' + $why + ') and could not be moved (' + $_.Exception.Message + '). Using ' + $fresh + ' instead.')
                $path = $fresh
                $res.Path = $fresh
            }
        }
        $err = [WorkFolder]::CreateSecure($path)
        if ($err.Length -eq 0) { $err = [WorkFolder]::Check($path, $trusted) }
        if ($err.Length -gt 0) {
            # someone may have made the folder again in the meantime: one more try under a name nobody can guess
            $fresh = [System.IO.Path]::Combine([System.IO.Path]::GetDirectoryName($path.TrimEnd([char]'\')), 'OfficeRescue-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
            $err2 = [WorkFolder]::CreateSecure($fresh)
            if ($err2.Length -eq 0) { $err2 = [WorkFolder]::Check($fresh, $trusted) }
            if ($err2.Length -eq 0) {
                $notes.Add('The work folder ' + $path + ' could not be used (' + $err + '). Using ' + $fresh + ' instead.')
                $res.Path = $fresh
                return $res
            }
            $res.Problem = ('OfficeRescue could not make a work folder that only administrators can change (' + $path + ': ' + $err + ').')
        }
        return $res
    }
}

class NetUtil {
    static [string] $LastError = ''

    static [hashtable] TcpProbe([string]$hostName, [int]$port, [int]$timeoutMs) {
        $r = @{ Resolved = $false; Connected = $false; Ms = -1; Error = '' }
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        try {
            $addrs = [System.Net.Dns]::GetHostAddresses($hostName)
            $target = $null
            foreach ($a in $addrs) { if ($a.AddressFamily -eq [System.Net.Sockets.AddressFamily]::InterNetwork) { $target = $a; break } }
            if ($null -eq $target -and $addrs.Length -gt 0) { $target = $addrs[0] }
            if ($null -ne $target) {
                $r.Resolved = $true
                $c = [System.Net.Sockets.TcpClient]::new()
                try {
                    $ar = $c.BeginConnect($target, $port, $null, $null)
                    if ($ar.AsyncWaitHandle.WaitOne($timeoutMs, $false)) {
                        $c.EndConnect($ar)
                        $r.Connected = $true
                        $r.Ms = [int]$sw.ElapsedMilliseconds
                    }
                    else { $r.Error = 'timeout' }
                }
                finally { $c.Close() }
            }
        }
        catch { $r.Error = $_.Exception.Message }
        return $r
    }

    # Any HTTP answer (even 404) proves routing + TLS + proxy path. Returns the Date header for clock checks.
    # Minutes this PC's clock is ahead of a server's HTTP "Date" header (negative: behind). NaN when unreadable.
    static [double] SkewMinutes([string]$dateHeader) {
        $result = [double]::NaN
        $dt = [datetime]::MinValue
        $styles = [System.Globalization.DateTimeStyles]::AssumeUniversal -bor [System.Globalization.DateTimeStyles]::AdjustToUniversal
        if ([datetime]::TryParse($dateHeader, [System.Globalization.CultureInfo]::InvariantCulture, $styles, [ref]$dt)) {
            $result = ([datetime]::UtcNow - $dt).TotalMinutes
        }
        return $result
    }

    static [hashtable] HttpProbe([string]$url, [int]$timeoutMs) {
        $r = @{ Answered = $false; Status = 0; Ms = -1; Date = ''; Error = ''; ViaProxy = $false }
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $resp = $null
        try {
            $req = [System.Net.HttpWebRequest]::Create($url)
            $req.Method = 'HEAD'
            $req.Timeout = $timeoutMs
            $req.ReadWriteTimeout = $timeoutMs
            $req.AllowAutoRedirect = $false
            $req.KeepAlive = $false
            $req.UserAgent = 'OfficeRescue/1.0'
            try { if ($null -ne $req.Proxy) { $r.ViaProxy = (-not $req.Proxy.IsBypassed([uri]$url)) } } catch { }
            $resp = $req.GetResponse()
            $r.Answered = $true
            $r.Status = [int]$resp.StatusCode
            $r.Date = [string]$resp.Headers['Date']
        }
        catch [System.Net.WebException] {
            $we = $_.Exception
            if ($null -ne $we.Response) {
                $r.Answered = $true
                $r.Status = [int]$we.Response.StatusCode
                $r.Date = [string]$we.Response.Headers['Date']
            }
            else { $r.Error = [string]$we.Status + ': ' + $we.Message }
        }
        catch { $r.Error = $_.Exception.Message }
        finally {
            if ($null -ne $resp) { $resp.Close() }
            $r.Ms = [int]$sw.ElapsedMilliseconds
        }
        return $r
    }

    static [string] GetString([string]$url, [int]$timeoutSec) {
        $text = ''
        try {
            $req = [System.Net.HttpWebRequest]::Create($url)
            $req.UserAgent = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) OfficeRescue/1.0'
            $req.Timeout = $timeoutSec * 1000
            $req.ReadWriteTimeout = $timeoutSec * 1000
            $req.AllowAutoRedirect = $true
            $resp = $req.GetResponse()
            try {
                $sr = [System.IO.StreamReader]::new($resp.GetResponseStream())
                try { $text = $sr.ReadToEnd() } finally { $sr.Dispose() }
            }
            finally { $resp.Close() }
        }
        catch { [NetUtil]::LastError = $_.Exception.Message }
        return $text
    }

    # Streaming download to <dest>.part then rename. Honors the system proxy (with default credentials).
    static [bool] Download([string]$url, [string]$dest, [int]$timeoutSec, [string]$label) {
        $ok = $false
        $tmp = $dest + '.part'
        try {
            if ([System.IO.File]::Exists($tmp)) { [System.IO.File]::Delete($tmp) }
            $req = [System.Net.HttpWebRequest]::Create($url)
            $req.UserAgent = 'OfficeRescue/1.0'
            $req.Timeout = $timeoutSec * 1000
            $req.ReadWriteTimeout = $timeoutSec * 1000
            $req.AllowAutoRedirect = $true
            if ($null -ne $req.Proxy) { $req.Proxy.Credentials = [System.Net.CredentialCache]::DefaultCredentials }
            $resp = $req.GetResponse()
            try {
                $total = [long]$resp.ContentLength
                $inStream = $resp.GetResponseStream()
                $outStream = [System.IO.File]::Create($tmp)
                try {
                    $buf = New-Object byte[] 81920
                    $done = [long]0
                    $sw = [System.Diagnostics.Stopwatch]::StartNew()
                    $lastShown = [long]0
                    while ($true) {
                        $n = $inStream.Read($buf, 0, $buf.Length)
                        if ($n -le 0) { break }
                        $outStream.Write($buf, 0, $n)
                        $done += $n
                        if (($sw.ElapsedMilliseconds - $lastShown) -gt 1000) {
                            $lastShown = $sw.ElapsedMilliseconds
                            $rate = $done / [Math]::Max(0.001, $sw.Elapsed.TotalSeconds)
                            $pct = ''
                            if ($total -gt 0) { $pct = ' ' + [int](100 * $done / $total) + '%' }
                            [Ui]::Progress($label + ': ' + [Fmt]::Bytes($done) + $pct + '  (' + [Fmt]::Bytes($rate) + '/s)')
                        }
                    }
                    [Ui]::EndProgress()
                }
                finally { $outStream.Dispose(); $inStream.Dispose() }
            }
            finally { $resp.Close() }
            if ([System.IO.File]::Exists($dest)) { [System.IO.File]::Delete($dest) }
            [System.IO.File]::Move($tmp, $dest)
            $ok = $true
        }
        catch {
            [NetUtil]::LastError = $_.Exception.Message
            try { if ([System.IO.File]::Exists($tmp)) { [System.IO.File]::Delete($tmp) } } catch { }
        }
        return $ok
    }
}

# Windows Installer "packed" (compressed) GUID <-> normal product code.
class PackedGuid {
    hidden static [string] Rev([string]$s) {
        $c = $s.ToCharArray()
        [array]::Reverse($c)
        return (-join $c)
    }
    hidden static [string] Swap([string]$s) {
        $sb = [System.Text.StringBuilder]::new()
        for ($i = 0; ($i + 1) -lt $s.Length; $i += 2) { [void]$sb.Append($s[$i + 1]); [void]$sb.Append($s[$i]) }
        return $sb.ToString()
    }
    static [string] Unpack([string]$packed) {
        if ($packed -notmatch '^[0-9A-Fa-f]{32}$') { return '' }
        $d1 = [PackedGuid]::Rev($packed.Substring(0, 8))
        $d2 = [PackedGuid]::Rev($packed.Substring(8, 4))
        $d3 = [PackedGuid]::Rev($packed.Substring(12, 4))
        $d4 = [PackedGuid]::Swap($packed.Substring(16, 4))
        $d5 = [PackedGuid]::Swap($packed.Substring(20, 12))
        return ('{' + $d1 + '-' + $d2 + '-' + $d3 + '-' + $d4 + '-' + $d5 + '}').ToUpper()
    }
    static [string] Pack([string]$guid) {
        $g = $guid.Trim().TrimStart('{').TrimEnd('}').Replace('-', '')
        if ($g -notmatch '^[0-9A-Fa-f]{32}$') { return '' }
        $p = [PackedGuid]::Rev($g.Substring(0, 8)) + [PackedGuid]::Rev($g.Substring(8, 4)) + [PackedGuid]::Rev($g.Substring(12, 4)) + [PackedGuid]::Swap($g.Substring(16, 4)) + [PackedGuid]::Swap($g.Substring(20, 12))
        return $p.ToUpper()
    }
}

# Explains Windows / Windows Installer / Office error codes.
class Hresult {
    static [hashtable] $Table = $null

    static [hashtable] Build() {
        $rows = @(
            '0x80004005|E_FAIL - unspecified error. The generic failure behind many Office 30015-xx codes: leftovers of older Office, security software, proxy/firewall, pending updates or damaged registry.',
            '0x80004004|E_ABORT - operation aborted.',
            '0x80070002|File not found.',
            '0x80070003|Path not found.',
            '0x80070005|Access denied (permissions, security software or a locked file).',
            '0x80070015|The device is not ready (a drive that is not responding, or a network share that went away).',
            '0x80070017|Data error (cyclic redundancy check): the drive returned damaged data. Typical of a failing disk or a bad cable.',
            '0x8007001B|Sector not found: a disk hardware error.',
            '0x8007001D|Write fault: the drive could not write. Typical of a failing disk.',
            '0x8007001E|Read fault: the drive could not read. Typical of a failing disk.',
            '0x8007001F|General device failure (disk or controller).',
            '0x80070020|Sharing violation - a file is in use by another process (often security software that holds the installer files).',
            '0x80070021|Lock violation - part of a file is locked by another process.',
            '0x80070057|Invalid parameter.',
            '0x8007000E|Out of memory.',
            '0x80070070|Disk full.',
            '0x80070079|The semaphore timeout period expired (often a failing disk, a network share or a very slow drive).',
            '0x800700E1|The operation was blocked because the file contains a virus or unwanted software (security software).',
            '0x800700E2|The file was removed because it contained a virus (security software).',
            '0x80070422|A required service is disabled.',
            '0x80070424|A required service does not exist (damaged install).',
            '0x80070490|Element not found (damaged component store or installer database).',
            '0x80070643|Fatal error during installation (MSI 1603).',
            '0x8007045D|I/O device error: the drive or controller failed to carry out the request (failing disk, cable or controller).',
            '0x800704C7|The operation was cancelled by the user.',
            '0x80070570|The file or folder is corrupted and unreadable (file system or disk problem).',
            '0x80070571|The disk structure is corrupted and unreadable.',
            '0x80070652|Another installation is already in progress (MSI 1618).',
            '0x80070BC2|Success, but a restart is required.',
            '0x80070BC9|The operation failed because a restart is required.',
            '0x800706BA|RPC server unavailable.',
            '0x800706BE|RPC call failed.',
            '0x80072EE2|Network timeout.',
            '0x80072EE7|Server name could not be resolved (DNS).',
            '0x80072EFD|Could not connect to the server.',
            '0x80072EFE|Connection was terminated.',
            '0x80072F8F|Secure-channel failure - wrong system clock or untrusted certificate.',
            '0x800B0101|Certificate expired or not yet valid (check the system clock).',
            '0x800B0109|Certificate chain ends in an untrusted root.',
            '0x800B010A|Certificate chain could not be built.'
        )
        $h = @{}
        foreach ($row in $rows) {
            $i = $row.IndexOf('|')
            $h[$row.Substring(0, $i).ToUpper()] = $row.Substring($i + 1)
        }
        return $h
    }

    static [string] Msi([int]$code) {
        switch ($code) {
            1603 { return 'MSI 1603: fatal error during installation.' }
            1618 { return 'MSI 1618: another installation is already in progress.' }
            1619 { return 'MSI 1619: the package could not be opened (missing or corrupt cached MSI).' }
            1620 { return 'MSI 1620: the package is invalid.' }
            1625 { return 'MSI 1625: blocked by system policy.' }
            1638 { return 'MSI 1638: another version of this product is already installed.' }
            1641 { return 'MSI 1641: success, restart was initiated.' }
            3010 { return 'MSI 3010: success, restart required.' }
        }
        return ''
    }

    # Accepts '30015-25', '30015-25 (2147500037)', '0x80004005', '-2147467259', '2147500037'.
    static [string] Describe([string]$input1) {
        if ([string]::IsNullOrWhiteSpace($input1)) { return '' }
        if ($null -eq [Hresult]::Table) { [Hresult]::Table = [Hresult]::Build() }
        $c = $input1.Trim()
        $out = [System.Collections.Generic.List[string]]::new()
        $m = [regex]::Match($c, '^(\d{1,5})-(\d{1,5})(?:\s*\((-?\d+|0x[0-9A-Fa-f]+)\))?$')
        if ($m.Success) {
            $family = 'generic install/update failure family'
            if ($m.Groups[1].Value.StartsWith('17')) { $family = 'reported by the Click-to-Run client itself; the setup log line above it has the specific reason' }
            $out.Add('Office Click-to-Run error ' + $m.Groups[1].Value + '-' + $m.Groups[2].Value + ': ' + $family + '; the Windows code in parentheses (if any) is the real cause.')
            if ($m.Groups[3].Success) { $out.Add([Hresult]::Describe($m.Groups[3].Value)) }
            return ($out.ToArray() -join ' ')
        }
        $hex = ''
        if ($c -match '^0x[0-9A-Fa-f]{1,8}$') {
            $hex = '0x' + ([Convert]::ToUInt32($c.Substring(2), 16)).ToString('X8')
        }
        elseif ($c -match '^-?\d+$') {
            $n = [int64]$c
            if ($n -ge 0 -and $n -lt 100000) {
                $msi = [Hresult]::Msi([int]$n)
                if ($msi) { return $msi }
            }
            $u = [uint32]($n -band 4294967295)
            $hex = '0x' + $u.ToString('X8')
            # a small number is a plain Win32 error code, for example the (32) in 30015-2056 (32)
            if ($n -ge 1 -and $n -le 65535) { $hex = '0x8007' + ([int]$n).ToString('X4') }
        }
        if ($hex) {
            if ([Hresult]::Table.ContainsKey($hex)) { return $hex + ' = ' + [Hresult]::Table[$hex] }
            return $hex + ' = not in the local table (search the code on Microsoft Learn).'
        }
        return ''
    }
}

class NativeProbe {
    static [object] $Api = $null
    static [bool] $Tried = $false
    static [string] $LastError = ''

    # One small C# helper (kernel32, advapi32, rstrtmgr, user32). Compiled on first use, only on Windows.
    # The source must stay C# 5 (what Add-Type in Windows PowerShell 5.1 understands).
    static [object] Load() {
        if ([NativeProbe]::Tried) { return [NativeProbe]::Api }
        [NativeProbe]::Tried = $true
        try {
            $existing = 'OfficeRescueNative.Probe' -as [type]
            if ($null -ne $existing) {
                [NativeProbe]::Api = $existing
                return $existing
            }
            $src = @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;

namespace OfficeRescueNative
{
    public static class Probe
    {
        [StructLayout(LayoutKind.Sequential)]
        private struct RM_UNIQUE_PROCESS
        {
            public int dwProcessId;
            public System.Runtime.InteropServices.ComTypes.FILETIME ProcessStartTime;
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct RM_PROCESS_INFO
        {
            public RM_UNIQUE_PROCESS Process;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 256)]
            public string strAppName;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 64)]
            public string strServiceShortName;
            public int ApplicationType;
            public uint AppStatus;
            public uint TSSessionId;
            [MarshalAs(UnmanagedType.Bool)]
            public bool bRestartable;
        }

        [DllImport("rstrtmgr.dll", CharSet = CharSet.Unicode)]
        private static extern int RmStartSession(out uint pSessionHandle, int dwSessionFlags, StringBuilder strSessionKey);

        [DllImport("rstrtmgr.dll")]
        private static extern int RmEndSession(uint pSessionHandle);

        [DllImport("rstrtmgr.dll", CharSet = CharSet.Unicode)]
        private static extern int RmRegisterResources(uint pSessionHandle, uint nFiles, string[] rgsFilenames, uint nApplications, RM_UNIQUE_PROCESS[] rgApplications, uint nServices, string[] rgsServiceNames);

        [DllImport("rstrtmgr.dll")]
        private static extern int RmGetList(uint dwSessionHandle, out uint pnProcInfoNeeded, ref uint pnProcInfo, [In, Out] RM_PROCESS_INFO[] rgAffectedApps, ref uint lpdwRebootReasons);

        [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
        private static extern IntPtr OpenSCManager(string machineName, string databaseName, uint access);

        [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
        private static extern IntPtr OpenService(IntPtr hSCManager, string serviceName, uint access);

        [DllImport("advapi32.dll", SetLastError = true)]
        private static extern bool CloseServiceHandle(IntPtr hSCObject);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern IntPtr OpenProcess(uint access, bool inherit, int pid);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool CloseHandle(IntPtr handle);

        [DllImport("kernel32.dll")]
        private static extern IntPtr GetConsoleWindow();

        [DllImport("user32.dll")]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        // One line per process that holds at least one of the files open: pid|name|service|type|restartable
        public static string[] Holders(string[] files)
        {
            List<string> result = new List<string>();
            uint handle = 0;
            StringBuilder key = new StringBuilder(64);
            int res = RmStartSession(out handle, 0, key);
            if (res != 0) { throw new InvalidOperationException("RmStartSession failed: " + res.ToString()); }
            try
            {
                res = RmRegisterResources(handle, (uint)files.Length, files, 0, null, 0, null);
                if (res != 0) { throw new InvalidOperationException("RmRegisterResources failed: " + res.ToString()); }
                uint needed = 0;
                uint count = 0;
                uint reasons = 0;
                res = RmGetList(handle, out needed, ref count, null, ref reasons);
                if (res == 234 && needed > 0)
                {
                    RM_PROCESS_INFO[] info = new RM_PROCESS_INFO[needed];
                    count = needed;
                    res = RmGetList(handle, out needed, ref count, info, ref reasons);
                    if (res != 0) { throw new InvalidOperationException("RmGetList failed: " + res.ToString()); }
                    for (int i = 0; i < count; i++)
                    {
                        string line = info[i].Process.dwProcessId.ToString() + "|" + info[i].strAppName + "|" + info[i].strServiceShortName + "|" + info[i].ApplicationType.ToString() + "|" + (info[i].bRestartable ? "1" : "0");
                        result.Add(line);
                    }
                }
                else if (res != 0) { throw new InvalidOperationException("RmGetList (size) failed: " + res.ToString()); }
            }
            finally { RmEndSession(handle); }
            return result.ToArray();
        }

        // 0 = a handle with the right to stop the service could be opened, otherwise the Win32 error
        // (5 = access denied even for an administrator, 1060 = no such service).
        public static int ServiceStopAccess(string name)
        {
            IntPtr scm = OpenSCManager(null, null, 0x0001);
            if (scm == IntPtr.Zero) { return Marshal.GetLastWin32Error(); }
            try
            {
                IntPtr svc = OpenService(scm, name, 0x0020 | 0x0004);
                if (svc == IntPtr.Zero) { return Marshal.GetLastWin32Error(); }
                CloseServiceHandle(svc);
                return 0;
            }
            finally { CloseServiceHandle(scm); }
        }

        // 0 = the process could be opened with the right to end it, otherwise the Win32 error.
        public static int ProcessTerminateAccess(int pid)
        {
            IntPtr h = OpenProcess(0x0001, false, pid);
            if (h == IntPtr.Zero) { return Marshal.GetLastWin32Error(); }
            CloseHandle(h);
            return 0;
        }

        public static bool ConsoleVisible(bool show)
        {
            IntPtr w = GetConsoleWindow();
            if (w == IntPtr.Zero) { return false; }
            ShowWindow(w, show ? 9 : 0);
            return true;
        }
    }
}
'@
            $types = @(Add-Type -TypeDefinition $src -Language CSharp -PassThru -ErrorAction Stop)
            foreach ($t in $types) {
                if ($t.Name -eq 'Probe') { [NativeProbe]::Api = $t }
            }
        }
        catch { [NativeProbe]::LastError = $_.Exception.Message }
        return [NativeProbe]::Api
    }

    static [string[]] Holders([string[]]$files) {
        $out = [string[]]@()
        if ($files.Length -eq 0) { return $out }
        $native = [NativeProbe]::Load()
        if ($null -eq $native) { return $out }
        try { $out = [string[]]$native::Holders($files) }
        catch { [NativeProbe]::LastError = $_.Exception.Message }
        return $out
    }

    # -1 when the probe is unavailable.
    static [int] ServiceStopAccess([string]$name) {
        $native = [NativeProbe]::Load()
        if ($null -eq $native) { return -1 }
        try { return [int]$native::ServiceStopAccess($name) }
        catch { [NativeProbe]::LastError = $_.Exception.Message }
        return -1
    }

    static [int] ProcessTerminateAccess([int]$processId) {
        $native = [NativeProbe]::Load()
        if ($null -eq $native) { return -1 }
        try { return [int]$native::ProcessTerminateAccess($processId) }
        catch { [NativeProbe]::LastError = $_.Exception.Message }
        return -1
    }

    static [bool] ShowConsole([bool]$show) {
        $native = [NativeProbe]::Load()
        if ($null -eq $native) { return $false }
        try { return [bool]$native::ConsoleVisible($show) }
        catch { [NativeProbe]::LastError = $_.Exception.Message }
        return $false
    }
}

class LockHolder {
    [int] $ProcessId = 0
    [string] $App = ''
    [string] $Service = ''
    [string] $Path = ''
    [bool] $Restartable = $false
    [int] $Files = 0

    [string] Label() {
        $n = $this.App
        if ([string]::IsNullOrEmpty($n)) { $n = 'process ' + [string]$this.ProcessId }
        if ($this.Service) { $n = $n + ' (service ' + $this.Service + ')' }
        return $n
    }
}

# Asks the Windows Restart Manager which programs hold files open. This is the real answer to
# "(32) = a sharing violation": it names the program that is in the way.
class LockFinder {
    static [LockHolder[]] Find([string[]]$roots, [int]$maxFiles) {
        $list = [System.Collections.Generic.List[LockHolder]]::new()
        $files = [System.Collections.Generic.List[string]]::new()
        foreach ($f in [FsUtil]::Newest($roots, $maxFiles, 30000, 4)) { $files.Add($f) }
        $byPid = @{}
        $me = [System.Diagnostics.Process]::GetCurrentProcess().Id
        for ($i = 0; $i -lt $files.Count; $i += 100) {
            $n = [Math]::Min(100, $files.Count - $i)
            $batch = [string[]]$files.GetRange($i, $n).ToArray()
            foreach ($line in [NativeProbe]::Holders($batch)) {
                $p = $line.Split('|')
                if ($p.Length -lt 5) { continue }
                $id = 0
                if (-not [int]::TryParse($p[0], [ref]$id)) { continue }
                if ($id -eq $me) { continue }
                if ($byPid.ContainsKey($id)) { $byPid[$id].Files += $n; continue }
                $h = [LockHolder]::new()
                $h.ProcessId = $id
                $h.App = $p[1]
                $h.Service = $p[2]
                $h.Restartable = ($p[4] -eq '1')
                $h.Files = $n
                try {
                    $proc = Get-Process -Id $id -ErrorAction Stop
                    if ([string]::IsNullOrEmpty($h.App)) { $h.App = [string]$proc.ProcessName }
                    try { $h.Path = [string]$proc.Path } catch { }
                }
                catch { }
                $byPid[$id] = $h
                $list.Add($h)
            }
        }
        return $list.ToArray()
    }
}

class SecuritySig {
    [string] $Name
    [string] $Match
    [string] $Proc
    [string] $Svc
    [bool] $Unwanted = $false
    [bool] $Microsoft = $false
    [string] $Note = ''

    SecuritySig([string]$name, [string]$match, [string]$proc, [string]$svc, [bool]$unwanted, [string]$note) {
        $this.Name = $name
        $this.Match = $match
        $this.Proc = $proc
        $this.Svc = $svc
        $this.Unwanted = $unwanted
        $this.Note = $note
    }
}

# Process, service and program-name patterns of security software. A pattern that does not match
# changes nothing; the scan also reports unknown security-style services so this list is a head start,
# not a limit.
class SecurityCatalog {
    static [SecuritySig[]] All() {
        $l = [System.Collections.Generic.List[SecuritySig]]::new()
        $l.Add([SecuritySig]::new('Segurazo', 'Segurazo', '^Segurazo', '^Segurazo', $true, 'Reported as a potentially unwanted program (PUP) by Malwarebytes. It protects itself from being stopped, even by an administrator, and held Office files open during a real failed install. Remove it with its own uninstaller (SegurazoUninstaller.exe: tick both boxes), restart, then install.'))
        $l.Add([SecuritySig]::new('Windows Defender', 'Defender|Windows Security', '^(MsMpEng|NisSrv|MpDefenderCoreService)$', '^(WinDefend|WdNisSvc|Sense)$', $false, ''))
        $l[$l.Count - 1].Microsoft = $true
        $l.Add([SecuritySig]::new('Norton / Symantec', 'Norton|Symantec', '^(NortonSecurity|NortonUI|ccSvcHst|NortonLifeLock|nsWscSvc|SepMasterService|smc)$', '^(NortonSecurity|Norton|N360|ccSetMgr|ccEvtMgr|SepMasterService|SmcService)', $false, ''))
        $l.Add([SecuritySig]::new('McAfee', 'McAfee', '^(mcshield|mfemms|mfevtps|McUICnt|mcapexe|McAfee)', '^(McShield|mfefire|mfevtp|mfemms|McAPExe|masvc|macmnsvc|mcpltui)', $false, ''))
        $l.Add([SecuritySig]::new('Kaspersky', 'Kaspersky', '^(avp|avpui|kavtray)$', '^(AVP|klif|KSDE)', $false, ''))
        $l.Add([SecuritySig]::new('Avast / AVG', '^(Avast|AVG)', '^(AvastSvc|AvastUI|avast|AVGSvc|AVGUI|avgnt)', '^(avast|Avast|AVG|avgwd)', $false, ''))
        $l.Add([SecuritySig]::new('Bitdefender', 'Bitdefender', '^(bdagent|vsserv|bdservicehost|bdntwrk)$', '^(vsserv|bdredline|BDAuxSrv|bdservicehost)', $false, ''))
        $l.Add([SecuritySig]::new('ESET', '^ESET', '^(ekrn|egui|eguiProxy)$', '^(ekrn|EsetService)$', $false, ''))
        $l.Add([SecuritySig]::new('Trend Micro', 'Trend Micro', '^(uiSeAgnt|coreServiceShell|PccNTMon|TmPfw|ntrtscan|TMBMSRV)$', '^(Amsp|TmCCSF|TmPfw|ntrtscan|TMBMServer|tmlisten)', $false, ''))
        $l.Add([SecuritySig]::new('Sophos', 'Sophos', '^(SAVService|SophosUI|SophosFS|ALsvc|swi_service|SophosHealth)', '^(Sophos|SAVService|SAVAdminService|swi_)', $false, ''))
        $l.Add([SecuritySig]::new('Malwarebytes', 'Malwarebytes', '^(mbam|MBAMService|mbamtray)$', '^(MBAMService)$', $false, ''))
        $l.Add([SecuritySig]::new('Webroot', 'Webroot', '^WRSA$', '^WRSVC$', $false, ''))
        $l.Add([SecuritySig]::new('Comodo', 'Comodo', '^(cmdagent|cis|cavwp)$', '^(CmdAgent|cmdvirth)$', $false, ''))
        $l.Add([SecuritySig]::new('Avira', 'Avira', '^(avguard|avgnt|Avira\.ServiceHost|avshadow)', '^(AntiVirService|Avira)', $false, ''))
        $l.Add([SecuritySig]::new('Panda', 'Panda', '^(PSANHost|PavFnSvr|PavSrv|PSUAMain)', '^(PandaAgent|PAVSRV|PSANHost)', $false, ''))
        $l.Add([SecuritySig]::new('F-Secure', 'F-Secure', '^(fshoster|fsulprothoster|fsgk32|fsav32|fsorsp)', '^(F-Secure|FSMA|fshoster)', $false, ''))
        $l.Add([SecuritySig]::new('G DATA', 'G DATA', '^(AVKService|AVKWCtl|GDScan)', '^(AVKService|AVKProxy)', $false, ''))
        $l.Add([SecuritySig]::new('Dr.Web', 'Dr\.?\s?Web', '^(dwengine|dwservice|spideragent|dwarkdaemon)', '^(DrWebEngine|DrWebService|dwservice)', $false, ''))
        $l.Add([SecuritySig]::new('Emsisoft', 'Emsisoft', '^(a2service|a2guard)', '^(a2AntiMalware|a2start)', $false, ''))
        $l.Add([SecuritySig]::new('Quick Heal / Seqrite', 'Quick Heal|Seqrite', '^(QHActiveDefense|QHWatchdog|QHONLINE)', '^(QHActiveDefense|Quick Update)', $false, ''))
        $l.Add([SecuritySig]::new('CrowdStrike Falcon', 'CrowdStrike', '^CSFalcon', '^CSFalconService$', $false, 'Managed endpoint protection: only the PC owner or IT team can pause it.'))
        $l.Add([SecuritySig]::new('SentinelOne', 'Sentinel Agent', '^Sentinel(Agent|ServiceHost|StaticEngine)', '^SentinelAgent$', $false, 'Managed endpoint protection: only the PC owner or IT team can pause it.'))
        $l.Add([SecuritySig]::new('Carbon Black', 'Carbon Black', '^(RepMgr|CbDefense)$', '^CbDefense$', $false, 'Managed endpoint protection: only the PC owner or IT team can pause it.'))
        $l.Add([SecuritySig]::new('Cortex XDR', 'Cortex XDR', '^(cyserver|cytray|cyveraservice)', '^(cyserver|CyveraService)$', $false, 'Managed endpoint protection: only the PC owner or IT team can pause it.'))
        return $l.ToArray()
    }
}

class SecurityProduct {
    [string] $Name = ''
    [bool] $Registered = $false
    [bool] $Active = $false
    [bool] $Running = $false
    [bool] $SelfProtected = $false
    [bool] $Unwanted = $false
    [bool] $Microsoft = $false
    [bool] $Generic = $false
    [string] $SignaturesNote = ''
    [string[]] $Processes = @()
    [string[]] $Services = @()
    [string] $Note = ''

    [string] Describe() {
        $bits = [System.Collections.Generic.List[string]]::new()
        if ($this.Running) { $bits.Add('running') } else { $bits.Add('not running') }
        if ($this.Registered) { $bits.Add('listed in Windows Security Center') } else { $bits.Add('NOT listed in Windows Security Center') }
        if ($this.SelfProtected) { $bits.Add('cannot be stopped even as administrator') }
        if ($this.Unwanted) { $bits.Add('known as potentially unwanted software') }
        return $this.Name + ' - ' + ($bits.ToArray() -join ', ')
    }
}

class SecurityScan {
    [Ctx] $Ctx

    SecurityScan([Ctx]$ctx) { $this.Ctx = $ctx }

    hidden [string[]] ProgramNames() {
        $names = [System.Collections.Generic.List[string]]::new()
        foreach ($view in @('64', '32')) {
            $base = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall'
            foreach ($sub in [RegUtil]::SubKeyNames('HKLM', $view, $base)) {
                $n = [RegUtil]::GetString('HKLM', $view, ($base + '\' + $sub), 'DisplayName')
                if ($n.Length -gt 0) { $names.Add($n) }
            }
        }
        return $names.ToArray()
    }

    [SecurityProduct[]] Run() {
        $products = [System.Collections.Generic.List[SecurityProduct]]::new()
        $registered = @{}
        foreach ($av in [CimUtil]::Query('AntiVirusProduct', 'root\SecurityCenter2')) {
            $p = [SecurityProduct]::new()
            $p.Name = [string]$av.displayName
            $p.Registered = $true
            $st = [int64]$av.productState
            $p.Active = (($st -band 0xF000) -eq 0x1000)
            if (($st -band 0xF0) -ne 0) { $p.SignaturesNote = 'signatures out of date' }
            $products.Add($p)
            $registered[$p.Name] = $p
        }

        $procNames = [System.Collections.Generic.List[string]]::new()
        $procIds = @{}
        foreach ($q in @(Get-Process -ErrorAction SilentlyContinue)) {
            $procNames.Add([string]$q.ProcessName)
            if (-not $procIds.ContainsKey([string]$q.ProcessName)) { $procIds[[string]$q.ProcessName] = [int]$q.Id }
        }
        $services = [CimUtil]::Query('Win32_Service')
        $programs = $this.ProgramNames()
        $claimedServices = @{}

        foreach ($sig in [SecurityCatalog]::All()) {
            $hitProcs = [System.Collections.Generic.List[string]]::new()
            foreach ($n in $procNames) {
                if (($n -match $sig.Proc) -and -not $hitProcs.Contains($n)) { $hitProcs.Add($n) }
            }
            $hitSvcs = [System.Collections.Generic.List[string]]::new()
            $svcRunning = $false
            foreach ($s in $services) {
                if (([string]$s.Name -match $sig.Svc) -or ([string]$s.DisplayName -match $sig.Match)) {
                    if (-not $hitSvcs.Contains([string]$s.Name)) { $hitSvcs.Add([string]$s.Name) }
                    $claimedServices[[string]$s.Name] = $true
                    if ([string]$s.State -eq 'Running') { $svcRunning = $true }
                }
            }
            $installed = $false
            foreach ($pn in $programs) { if ($pn -match $sig.Match) { $installed = $true; break } }
            $reg = $null
            foreach ($k in $registered.Keys) { if ($k -match $sig.Match) { $reg = $registered[$k]; break } }

            if ($hitProcs.Count -eq 0 -and $hitSvcs.Count -eq 0 -and -not $installed -and $null -eq $reg) { continue }

            $p = $reg
            if ($null -eq $p) {
                $p = [SecurityProduct]::new()
                $p.Name = $sig.Name
                $products.Add($p)
            }
            $p.Unwanted = $sig.Unwanted
            $p.Microsoft = $sig.Microsoft
            $p.Note = $sig.Note
            $p.Processes = $hitProcs.ToArray()
            $p.Services = $hitSvcs.ToArray()
            $p.Running = ($hitProcs.Count -gt 0 -or $svcRunning)
            if (-not $p.Registered) { $p.Active = $p.Running }
        }

        $generic = '(?i)anti-?virus|anti-?malware|endpoint (security|protection)|internet security|total security|real-?time protection'
        foreach ($s in $services) {
            $n = [string]$s.Name
            if ($claimedServices.ContainsKey($n)) { continue }
            $disp = [string]$s.DisplayName
            $path = [string]$s.PathName
            if ($disp -notmatch $generic) { continue }
            if ($path -match '(?i)\\Windows\\|\\Windows Defender\\|\\Microsoft ') { continue }
            $p = [SecurityProduct]::new()
            $p.Name = $disp
            $p.Generic = $true
            $p.Services = [string[]]@($n)
            $p.Running = ([string]$s.State -eq 'Running')
            $p.Active = $p.Running
            $p.Note = 'Not in the built-in list; found because its service name looks like security software.'
            $products.Add($p)
        }

        foreach ($p in $products) {
            if ($p.Microsoft -or -not $p.Running) { continue }
            foreach ($svc in $p.Services) {
                if ([NativeProbe]::ServiceStopAccess($svc) -eq 5) { $p.SelfProtected = $true }
            }
            if (-not $p.SelfProtected) {
                foreach ($pn in $p.Processes) {
                    if ($procIds.ContainsKey($pn) -and [NativeProbe]::ProcessTerminateAccess([int]$procIds[$pn]) -eq 5) { $p.SelfProtected = $true }
                }
            }
        }
        return $products.ToArray()
    }
}

# What Windows logged since this run started. Disk, file system and hardware events that appear WHILE
# the install runs are far stronger evidence than the 30-day history.
# Which disk a disk event is about. A USB stick or a memory card pulled out without "Eject" fills the System
# log with the same events as a failing drive, so they only count against the drive Windows is on.
class DiskEvents {
    static [int] $SystemCache = -2

    # The disk number an event names: "\Device\Harddisk1\DR1" in its data (any language) or "Disk 1" in its
    # English text. -1 when it names none.
    static [int] DiskOf([string[]]$data, [string]$message) {
        foreach ($d in $data) {
            $m = [regex]::Match([string]$d, '(?i)\\Device\\Harddisk(\d+)\\')
            if ($m.Success) { return [int]$m.Groups[1].Value }
        }
        $m2 = [regex]::Match([string]$message, '(?i)\\Device\\Harddisk(\d+)\\')
        if ($m2.Success) { return [int]$m2.Groups[1].Value }
        $m3 = [regex]::Match([string]$message, '(?i)\bDisk (\d+)\b')
        if ($m3.Success) { return [int]$m3.Groups[1].Value }
        return -1
    }

    # The text of every data field of an event record.
    static [string[]] DataOf([object]$record) {
        $out = [System.Collections.Generic.List[string]]::new()
        try { foreach ($p in $record.Properties) { $out.Add([string]$p.Value) } } catch { }
        return $out.ToArray()
    }

    # Number of the disk that holds a drive letter, -1 when it cannot be told.
    static [int] DiskOfDrive([string]$letter) {
        $l = ([string]$letter).Trim().TrimEnd([char]':', [char]'\')
        if ($l.Length -ne 1) { return -1 }
        $part = [CimUtil]::First('MSFT_Partition', 'root\Microsoft\Windows\Storage', ("DriveLetter='" + $l + "'"))
        if ($null -eq $part) { return -1 }
        return [int]$part.DiskNumber
    }

    static [int] SystemDisk() {
        if ([DiskEvents]::SystemCache -lt -1) {
            [DiskEvents]::SystemCache = [DiskEvents]::DiskOfDrive([EnvUtil]::Get('SystemDrive'))
        }
        return [DiskEvents]::SystemCache
    }

    # An event counts when it is about the system disk, or when either side is unknown (better a warning too many).
    static [bool] Counts([int]$disk, [int]$systemDisk) {
        if ($disk -lt 0 -or $systemDisk -lt 0) { return $true }
        return ($disk -eq $systemDisk)
    }
}

class WatchEvent {
    [string] $Kind = ''
    [int] $EventId = 0
    [string] $Provider = ''
    [int] $Disk = -1
    [datetime] $Time = [datetime]::MinValue
    [string] $Text = ''

    [string] Line() { return $this.Time.ToString('HH:mm:ss') + '  ' + $this.Provider + ' ' + [string]$this.EventId + ': ' + $this.Text }
}

class RunWatch {
    [datetime] $Since
    [Ctx] $Ctx

    RunWatch([Ctx]$ctx) {
        $this.Ctx = $ctx
        $this.Since = [datetime]::Now
    }

    static [string] KindOf([string]$provider, [int]$id) {
        if ($provider -eq 'disk' -and (@(7, 11, 15, 51, 52, 153) -contains $id)) { return 'Disk' }
        if ($provider -eq 'Ntfs' -and (@(55, 98, 130, 137, 140, 141) -contains $id)) { return 'FileSystem' }
        if ($provider -eq 'volmgr') { return 'Disk' }
        if ($provider -match '(?i)^(storahci|stornvme|iaStor.*|nvme|storport|stornvme)$' -and $id -eq 129) { return 'Disk' }
        if ($provider -eq 'Microsoft-Windows-WHEA-Logger') { return 'Hardware' }
        if ($provider -eq 'Microsoft-Windows-Kernel-Power' -and $id -eq 41) { return 'PowerLoss' }
        if ($provider -eq 'Service Control Manager' -and (@(7031, 7034) -contains $id)) { return 'Service' }
        return ''
    }

    [WatchEvent[]] Events() {
        $out = [System.Collections.Generic.List[WatchEvent]]::new()
        try {
            $rows = @(Get-WinEvent -FilterHashtable @{ LogName = 'System'; StartTime = $this.Since } -MaxEvents 400 -ErrorAction SilentlyContinue)
            foreach ($e in $rows) {
                $kind = [RunWatch]::KindOf([string]$e.ProviderName, [int]$e.Id)
                if ($kind.Length -eq 0) { continue }
                if ($kind -eq 'Service' -and ([string]$e.Message -notmatch '(?i)click-?to-?run|office')) { continue }
                $w = [WatchEvent]::new()
                $w.Kind = $kind
                $w.EventId = [int]$e.Id
                $w.Provider = [string]$e.ProviderName
                if ($kind -eq 'Disk') { $w.Disk = [DiskEvents]::DiskOf([DiskEvents]::DataOf($e), [string]$e.Message) }
                $w.Time = [datetime]$e.TimeCreated
                $first = ([string]$e.Message -split "`r?`n")[0]
                $w.Text = [Fmt]::Trunc($first, 160)
                $out.Add($w)
            }
        }
        catch { $this.Ctx.Log.Warn('RunWatch: ' + $_.Exception.Message) }
        try {
            $apps = @(Get-WinEvent -FilterHashtable @{ LogName = 'Application'; ProviderName = 'Application Error'; Id = 1000; StartTime = $this.Since } -MaxEvents 50 -ErrorAction SilentlyContinue)
            foreach ($e in $apps) {
                if ([string]$e.Message -notmatch '(?i)setup\.exe|officeclicktorun|integratedoffice|msiexec') { continue }
                $w = [WatchEvent]::new()
                $w.Kind = 'Crash'
                $w.EventId = 1000
                $w.Provider = 'Application Error'
                $w.Time = [datetime]$e.TimeCreated
                $first = ([string]$e.Message -split "`r?`n")[0]
                $w.Text = [Fmt]::Trunc($first, 160)
                $out.Add($w)
            }
        }
        catch { }
        return $out.ToArray()
    }
}

class SetupIssue {
    [string] $Code = ''
    [string] $Text = ''
    [string] $Line = ''
}

# Finds the Click-to-Run / ODT log of this run and turns its error lines into plain explanations.
# The real file lives in %TEMP% (or %WINDIR%\Temp), named <COMPUTERNAME>-<date>-<time>.log, not in the
# folder given in the XML, so every candidate folder is searched.
class SetupLog {
    static [string[]] Dirs([string]$extra) {
        $l = [System.Collections.Generic.List[string]]::new()
        if ($extra) { $l.Add($extra) }
        $t = [EnvUtil]::Get('TEMP')
        if ($t) { $l.Add($t) }
        $w = [EnvUtil]::Get('SystemRoot')
        if ($w) { $l.Add([EnvUtil]::Join($w, 'Temp')) }
        return $l.ToArray()
    }

    static [bool] LooksLikeSetupLog([string]$name) {
        return [bool]($name -match '(?i)-\d{8}-\d{4,6}\.log$|OfficeClickToRun|ClickToRun|SaRA|OfficeScrub|^setup')
    }

    static [string] Newest([string[]]$dirs, [datetime]$since, [string]$own) {
        $best = ''
        $bestTicks = [long]0
        $cut = $since.ToUniversalTime()
        foreach ($d in $dirs) {
            if ([string]::IsNullOrEmpty($d) -or -not [System.IO.Directory]::Exists($d)) { continue }
            $n = 0
            try {
                foreach ($f in [System.IO.Directory]::EnumerateFiles($d, '*.log')) {
                    $n++
                    if ($n -gt 4000) { break }
                    try {
                        $fi = [System.IO.FileInfo]::new($f)
                        if ($fi.LastWriteTimeUtc -lt $cut) { continue }
                        if ($d -ne $own -and -not [SetupLog]::LooksLikeSetupLog($fi.Name)) { continue }
                        $tk = $fi.LastWriteTimeUtc.Ticks
                        if ($tk -gt $bestTicks) { $bestTicks = $tk; $best = $f }
                    }
                    catch { }
                }
            }
            catch { }
        }
        return $best
    }

    # Distinct error codes with a plain-language explanation, newest last.
    static [SetupIssue[]] Issues([string]$path, [int]$maxIssues) {
        $out = [System.Collections.Generic.List[SetupIssue]]::new()
        if ([string]::IsNullOrEmpty($path)) { return $out.ToArray() }
        $seen = @{}
        foreach ($line in [FsUtil]::Tail($path, 800, 600000)) {
            if ($line -notmatch '(?i)unexpected|\berror\b|exception|\bfailed\b|failure|0x8[0-9a-f]{7}|\b[1-9]\d{4}-\d{1,4}\b') { continue }
            $codes = [System.Collections.Generic.List[string]]::new()
            foreach ($m in [regex]::Matches($line, '\b[1-9]\d{4}-\d{1,4}\s*\(\d{1,10}\)|0x[0-9A-Fa-f]{8}|\b[1-9]\d{4}-\d{1,4}\b')) { $codes.Add($m.Value) }
            foreach ($code in $codes) {
                if ($seen.ContainsKey($code)) { continue }
                $text = [Hresult]::Describe($code)
                if ([string]::IsNullOrEmpty($text) -or $text -match 'not in the local table') { continue }
                $seen[$code] = $true
                $i = [SetupIssue]::new()
                $i.Code = $code
                $i.Text = $text
                $i.Line = [Fmt]::Trunc($line.Trim(), 220)
                $out.Add($i)
            }
        }
        $keep = $out.ToArray()
        if ($keep.Length -gt $maxIssues) { $keep = $keep[($keep.Length - $maxIssues)..($keep.Length - 1)] }
        return $keep
    }

    # The last few raw error-looking lines, for the report.
    static [string[]] ErrorLines([string]$path, [int]$count) {
        $res = [System.Collections.Generic.List[string]]::new()
        if ([string]::IsNullOrEmpty($path)) { return $res.ToArray() }
        foreach ($line in [FsUtil]::Tail($path, 800, 600000)) {
            if ($line -match '(?i)unexpected|\berror\b|exception|\bfailed\b|failure') { $res.Add([Fmt]::Trunc($line.Trim(), 240)) }
        }
        $a = $res.ToArray()
        if ($a.Length -gt $count) { $a = $a[($a.Length - $count)..($a.Length - 1)] }
        return $a
    }
}

class DiskSpeed {
    # Writes up to $mb megabytes through the cache and returns MB/s, or -1 when it cannot be measured.
    static [double] Measure([string]$dir, [int]$mb) {
        $speed = [double]-1
        if (-not [System.IO.Directory]::Exists($dir)) { return $speed }
        $path = [System.IO.Path]::Combine($dir, 'speedtest-' + [Guid]::NewGuid().ToString('N') + '.tmp')
        $fs = $null
        try {
            $buf = New-Object byte[] 1048576
            $fs = [System.IO.FileStream]::new($path, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None, 1048576, [System.IO.FileOptions]::WriteThrough)
            $sw = [System.Diagnostics.Stopwatch]::StartNew()
            $written = 0
            while ($written -lt $mb -and $sw.Elapsed.TotalSeconds -lt 8) {
                $fs.Write($buf, 0, $buf.Length)
                $written++
            }
            $fs.Flush($true)
            $sw.Stop()
            if ($sw.Elapsed.TotalSeconds -gt 0 -and $written -gt 0) { $speed = [Math]::Round($written / $sw.Elapsed.TotalSeconds, 1) }
        }
        catch { $speed = [double]-1 }
        finally {
            if ($null -ne $fs) { $fs.Dispose() }
            try { [System.IO.File]::Delete($path) } catch { }
        }
        return $speed
    }
}

class OfficeApp {
    [string] $Key
    [string] $Label
    [string[]] $OdtIds
    [string] $Exe
    [string] $Group
    [string] $Note

    OfficeApp([string]$key, [string]$label, [string[]]$odtIds, [string]$exe, [string]$group, [string]$note) {
        $this.Key = $key
        $this.Label = $label
        $this.OdtIds = $odtIds
        $this.Exe = $exe
        $this.Group = $group
        $this.Note = $note
    }
}

# Every app a person can ask for. OdtIds are the ExcludeApp ids of Microsoft's Office Deployment Tool
# (learn.microsoft.com, "Configuration options for the Office Deployment Tool"); Exe is what the final check looks for.
class AppCatalog {
    static [object] $Cache = $null

    static [OfficeApp[]] All() {
        if ($null -eq [AppCatalog]::Cache) {
            $l = [System.Collections.Generic.List[OfficeApp]]::new()
            $l.Add([OfficeApp]::new('Word', 'Word', [string[]]@('Word'), 'WINWORD.EXE', 'Core', ''))
            $l.Add([OfficeApp]::new('Excel', 'Excel', [string[]]@('Excel'), 'EXCEL.EXE', 'Core', ''))
            $l.Add([OfficeApp]::new('PowerPoint', 'PowerPoint', [string[]]@('PowerPoint'), 'POWERPNT.EXE', 'Core', ''))
            $l.Add([OfficeApp]::new('Outlook', 'Outlook (classic)', [string[]]@('Outlook'), 'OUTLOOK.EXE', 'More', ''))
            $l.Add([OfficeApp]::new('OneNote', 'OneNote', [string[]]@('OneNote'), 'ONENOTE.EXE', 'More', ''))
            $l.Add([OfficeApp]::new('Access', 'Access', [string[]]@('Access'), 'MSACCESS.EXE', 'More', 'Windows only.'))
            $l.Add([OfficeApp]::new('Publisher', 'Publisher', [string[]]@('Publisher'), 'MSPUB.EXE', 'More', 'Microsoft ended support for Publisher in October 2026; newer builds may no longer include it.'))
            $l.Add([OfficeApp]::new('OneDrive', 'OneDrive sync', [string[]]@('OneDrive', 'Groove'), '', 'Extras', 'The OneDrive sync client of the Office package.'))
            $l.Add([OfficeApp]::new('Teams', 'Teams', [string[]]@('Teams'), '', 'Extras', ''))
            $l.Add([OfficeApp]::new('Lync', 'Skype for Business', [string[]]@('Lync'), 'lync.exe', 'Extras', 'Only needed by some employers.'))
            [AppCatalog]::Cache = $l
        }
        return [OfficeApp[]]([AppCatalog]::Cache.ToArray())
    }

    static [OfficeApp] Find([string]$text) {
        $t = $text.Trim()
        if ($t -ieq 'Skype' -or $t -ieq 'SkypeForBusiness' -or $t -ieq 'Skype for Business') { $t = 'Lync' }
        foreach ($a in [AppCatalog]::All()) {
            if ($a.Key -ieq $t -or $a.Label -ieq $t) { return $a }
            foreach ($id in $a.OdtIds) { if ($id -ieq $t) { return $a } }
        }
        return $null
    }

    # Executables whose presence proves an app is installed (used by the state reader and the final check).
    static [string[]] Executables() {
        $l = [System.Collections.Generic.List[string]]::new()
        foreach ($a in [AppCatalog]::All()) { if ($a.Exe) { $l.Add($a.Exe) } }
        foreach ($x in @('VISIO.EXE', 'WINPROJ.EXE')) { $l.Add($x) }
        return $l.ToArray()
    }

    static [string] ExeOf([string]$key) {
        if ($key -ieq 'Visio') { return 'VISIO.EXE' }
        if ($key -ieq 'Project') { return 'WINPROJ.EXE' }
        $a = [AppCatalog]::Find($key)
        if ($null -eq $a) { return '' }
        return $a.Exe
    }
}

class OfficeProduct {
    [string] $Key
    [string] $ProductId
    [string] $Label
    [string] $Family       # '365' | '2024' | '2021' | '2019'  (Excel feature level of the product)
    [string] $Licensing    # Subscription | Retail | Volume
    [string] $Channel
    [bool] $Verified
    [string] $Note
    [string] $Group = ''
    [string[]] $Includes = @()   # apps known to be in the product; empty = not known, so nothing is assumed
    [bool] $Standalone = $false  # a single app (Word 2024 alone, for example)

    OfficeProduct([string]$key, [string]$productId, [string]$label, [string]$family, [string]$licensing, [string]$channel, [bool]$verified, [string]$note) {
        $this.Key = $key
        $this.ProductId = $productId
        $this.Label = $label
        $this.Family = $family
        $this.Licensing = $licensing
        $this.Channel = $channel
        $this.Verified = $verified
        $this.Note = $note
    }

    # 1 = in the product, 0 = not in it, -1 = not known
    [int] Has([string]$app) {
        if ($this.Includes.Length -eq 0) { return -1 }
        foreach ($i in $this.Includes) { if ($i -ieq $app) { return 1 } }
        return 0
    }
}

class Catalog {
    static [object] $Cache = $null

    # Excel feature levels, oldest to newest.
    static [int] LevelRank([string]$level) {
        switch ($level) {
            '2007' { return 0 }
            '2010' { return 1 }
            '2013' { return 2 }
            '2016' { return 3 }
            '2019' { return 4 }
            '2021' { return 5 }
            '2024' { return 6 }
            '365' { return 7 }
        }
        return 0
    }

    hidden static [OfficeProduct] Make([string]$key, [string]$id, [string]$label, [string]$family, [string]$lic, [string]$group, [bool]$verified, [string]$note, [string[]]$includes) {
        $channel = 'Current'
        if ($lic -eq 'Volume') { $channel = 'PerpetualVL' + $family }
        $p = [OfficeProduct]::new($key, $id, $label, $family, $lic, $channel, $verified, $note)
        $p.Group = $group
        $p.Includes = $includes
        return $p
    }

    static [OfficeProduct[]] All() {
        if ($null -eq [Catalog]::Cache) {
            $c = [System.Collections.Generic.List[OfficeProduct]]::new()
            $none = [string[]]@()
            $home3 = [string[]]@('Word', 'Excel', 'PowerPoint', 'OneNote')
            $homeBiz = [string[]]@('Word', 'Excel', 'PowerPoint', 'OneNote', 'Outlook')
            $c.Add([Catalog]::Make('M365-Home', 'O365HomePremRetail', 'Microsoft 365 Family / Personal (subscription)', '365', 'Subscription', 'Microsoft 365 (subscription)', $true, 'Windows 10 and 11. Every Excel function.', $none))
            $c.Add([Catalog]::Make('M365-Business', 'O365BusinessRetail', 'Microsoft 365 Apps for business (subscription)', '365', 'Subscription', 'Microsoft 365 (subscription)', $true, '', $none))
            $c.Add([Catalog]::Make('M365-Enterprise', 'O365ProPlusRetail', 'Microsoft 365 Apps for enterprise (subscription)', '365', 'Subscription', 'Microsoft 365 (subscription)', $true, '', $none))
            $c.Add([Catalog]::Make('M365-Business-NoTeams-EEA', 'O365BusinessEEANoTeamsRetail', 'Microsoft 365 Apps for business, without Teams (EEA)', '365', 'Subscription', 'Microsoft 365 (subscription)', $true, 'For the European Economic Area, where Teams is sold separately.', $none))
            $c.Add([Catalog]::Make('M365-Enterprise-NoTeams-EEA', 'O365ProPlusEEANoTeamsRetail', 'Microsoft 365 Apps for enterprise, without Teams (EEA)', '365', 'Subscription', 'Microsoft 365 (subscription)', $true, 'For the European Economic Area, where Teams is sold separately.', $none))

            $c.Add([Catalog]::Make('2024-Home', 'Home2024Retail', 'Office Home 2024', '2024', 'Retail', 'Office 2024 (one-time purchase)', $true, '', $home3))
            $c.Add([Catalog]::Make('2024-HomeBusiness', 'HomeBusiness2024Retail', 'Office Home & Business 2024', '2024', 'Retail', 'Office 2024 (one-time purchase)', $true, '', $homeBiz))
            $c.Add([Catalog]::Make('2024-Pro', 'Professional2024Retail', 'Office Professional 2024', '2024', 'Retail', 'Office 2024 (one-time purchase)', $true, '', $none))
            $c.Add([Catalog]::Make('2024-ProPlus', 'ProPlus2024Retail', 'Office Professional Plus 2024 (retail)', '2024', 'Retail', 'Office 2024 (one-time purchase)', $true, '', $none))
            foreach ($app in @('Word', 'Excel', 'PowerPoint', 'Outlook', 'Access')) {
                $one = [Catalog]::Make(('2024-' + $app), ($app + '2024Retail'), ($app + ' 2024 (single app)'), '2024', 'Retail', 'Single apps 2024', $true, '', [string[]]@($app))
                $one.Standalone = $true
                $c.Add($one)
            }
            $c.Add([Catalog]::Make('2024-LTSC-ProPlus', 'ProPlus2024Volume', 'Office LTSC Professional Plus 2024 (volume)', '2024', 'Volume', 'Office LTSC 2024 (volume licence)', $true, 'Volume licensing product.', $none))
            $c.Add([Catalog]::Make('2024-LTSC-Standard', 'Standard2024Volume', 'Office LTSC Standard 2024 (volume)', '2024', 'Volume', 'Office LTSC 2024 (volume licence)', $true, 'Volume licensing product.', $none))

            $c.Add([Catalog]::Make('2021-Home', 'HomeStudent2021Retail', 'Office Home & Student 2021', '2021', 'Retail', 'Office 2021 (one-time purchase)', $true, '', $home3))
            $c.Add([Catalog]::Make('2021-HomeBusiness', 'HomeBusiness2021Retail', 'Office Home & Business 2021', '2021', 'Retail', 'Office 2021 (one-time purchase)', $true, '', $homeBiz))
            $c.Add([Catalog]::Make('2021-Pro', 'Professional2021Retail', 'Office Professional 2021', '2021', 'Retail', 'Office 2021 (one-time purchase)', $true, '', $none))
            $c.Add([Catalog]::Make('2021-ProPlus', 'ProPlus2021Retail', 'Office Professional Plus 2021 (retail)', '2021', 'Retail', 'Office 2021 (one-time purchase)', $true, '', $none))
            $c.Add([Catalog]::Make('2021-Personal', 'Personal2021Retail', 'Office Personal 2021', '2021', 'Retail', 'Office 2021 (one-time purchase)', $true, '', $none))
            foreach ($app in @('Word', 'Excel', 'PowerPoint', 'Outlook', 'Access', 'Publisher')) {
                $one = [Catalog]::Make(('2021-' + $app), ($app + '2021Retail'), ($app + ' 2021 (single app)'), '2021', 'Retail', 'Single apps 2021', $true, '', [string[]]@($app))
                $one.Standalone = $true
                $c.Add($one)
            }
            $c.Add([Catalog]::Make('2021-LTSC-ProPlus', 'ProPlus2021Volume', 'Office LTSC Professional Plus 2021 (volume)', '2021', 'Volume', 'Office LTSC 2021 (volume licence)', $true, 'Volume licensing product.', $none))
            $c.Add([Catalog]::Make('2021-LTSC-Standard', 'Standard2021Volume', 'Office LTSC Standard 2021 (volume)', '2021', 'Volume', 'Office LTSC 2021 (volume licence)', $true, 'Volume licensing product.', $none))

            $old = 'Not recommended: no XLOOKUP / dynamic arrays, and support ended on 14 Oct 2025.'
            $c.Add([Catalog]::Make('2019-HomeBusiness', 'HomeBusiness2019Retail', 'Office Home & Business 2019', '2019', 'Retail', 'Office 2019 (not recommended)', $false, $old, $none))
            $c.Add([Catalog]::Make('2019-Pro', 'Professional2019Retail', 'Office Professional 2019', '2019', 'Retail', 'Office 2019 (not recommended)', $false, $old, $none))
            $c.Add([Catalog]::Make('2019-LTSC-ProPlus', 'ProPlus2019Volume', 'Office Professional Plus 2019 (volume)', '2019', 'Volume', 'Office 2019 (not recommended)', $false, $old, $none))
            [Catalog]::Cache = $c
        }
        return [OfficeProduct[]]([Catalog]::Cache.ToArray())
    }

    # Finds by catalog key or ODT product id. Unknown ids that look like ODT ids are accepted (unverified).
    static [OfficeProduct] Find([string]$keyOrId) {
        if ([string]::IsNullOrWhiteSpace($keyOrId)) { return $null }
        $q = $keyOrId.Trim()
        foreach ($p in [Catalog]::All()) {
            if ($p.Key -ieq $q -or $p.ProductId -ieq $q) { return $p }
        }
        if ($q -match '^[A-Za-z0-9]+(Retail|Volume)$') {
            $family = '365'
            $channel = 'Current'
            $m = [regex]::Match($q, '(2019|2021|2024)')
            if ($m.Success) { $family = $m.Groups[1].Value }
            if ($q -match 'Volume$' -and $m.Success) { $channel = 'PerpetualVL' + $m.Groups[1].Value }
            $lic = 'Retail'
            if ($q -match 'Volume$') { $lic = 'Volume' }
            return [OfficeProduct]::new($q, $q, 'Custom product id ' + $q, $family, $lic, $channel, $false, 'Product id typed by the user; not checked against the catalog.')
        }
        return $null
    }

    # The catalog key of the product someone owns, from Click-to-Run product ids such as
    # 'HomeStudent2021Retail,VisioPro2021Retail,LanguagePack'. Suites count before single apps; add-ons,
    # language packs and ids that are not in the catalog are skipped. '' when nothing fits.
    static [string] Owned([string[]]$ids) {
        if ($null -eq $ids) { return '' }
        foreach ($pass in @('suite', 'single')) {
            foreach ($raw in $ids) {
                $id = ([string]$raw).Trim()
                if ($id.Length -eq 0) { continue }
                foreach ($p in [Catalog]::All()) {
                    if ($p.ProductId -ine $id) { continue }
                    if ($pass -eq 'suite' -and $p.Standalone) { continue }
                    if ($pass -eq 'single' -and -not $p.Standalone) { continue }
                    return $p.Key
                }
            }
        }
        return ''
    }

    # Visio and Project are separate products with their own licence; their ids follow the main product.
    static [string] AddOnId([OfficeProduct]$main, [string]$addOn) {
        if ($null -eq $main) { return '' }
        $name = ''
        if ($addOn -ieq 'Visio') { $name = 'VisioPro' }
        elseif ($addOn -ieq 'Project') { $name = 'ProjectPro' }
        else { return '' }
        if ($main.Family -eq '365') { return $name + 'Retail' }
        if ($main.Family -eq '2019') { return '' }
        if ($main.Licensing -eq 'Volume') { return $name + $main.Family + 'Volume' }
        return $name + $main.Family + 'Retail'
    }
}

class OfficePlan {
    [OfficeProduct] $Product
    [string] $Edition = '64'
    [string] $Channel = 'Current'
    [string] $Language = 'MatchOS'
    [string[]] $KeepApps = @('Word', 'Excel', 'PowerPoint')
    [string[]] $AddOns = @()
    [string] $SourcePath = ''
    [string] $LogPath = ''
    [bool] $UpdatesEnabled = $true
    [bool] $Silent = $false
    [bool] $RemoveMsi = $false
    [int] $OdtBuild = 99999

    # The ExcludeApp ids of the ODT.
    static [string[]] KnownApps() {
        return [string[]]@('Access', 'Excel', 'Groove', 'Lync', 'OneDrive', 'OneNote', 'Outlook', 'PowerPoint', 'Publisher', 'Teams', 'Word')
    }

    static [string[]] CoreApps() { return [string[]]@('Word', 'Excel', 'PowerPoint') }

    # Parses "Word, excel ,OneDrive" into ODT ids. Understands the app names of AppCatalog, 'All' and
    # 'Essentials'; unknown names are dropped.
    static [string[]] ParseApps([string]$text) {
        $keep = [System.Collections.Generic.List[string]]::new()
        if ($null -eq $text) { return $keep.ToArray() }
        foreach ($raw in $text.Split(',')) {
            $t = $raw.Trim()
            if (-not $t) { continue }
            if ($t -ieq 'All') {
                foreach ($k in [OfficePlan]::KnownApps()) { if (-not $keep.Contains($k)) { $keep.Add($k) } }
                continue
            }
            if ($t -ieq 'Essentials') {
                foreach ($k in [OfficePlan]::CoreApps()) { if (-not $keep.Contains($k)) { $keep.Add($k) } }
                continue
            }
            $app = [AppCatalog]::Find($t)
            if ($null -eq $app) { continue }
            foreach ($id in $app.OdtIds) { if (-not $keep.Contains($id)) { $keep.Add($id) } }
        }
        return $keep.ToArray()
    }

    static [string[]] ParseAddOns([string]$text) {
        $l = [System.Collections.Generic.List[string]]::new()
        if ($null -eq $text) { return $l.ToArray() }
        foreach ($raw in $text.Split(',')) {
            $t = $raw.Trim()
            if ($t -ieq 'Visio' -and -not $l.Contains('Visio')) { $l.Add('Visio') }
            if ($t -ieq 'Project' -and -not $l.Contains('Project')) { $l.Add('Project') }
        }
        return $l.ToArray()
    }

    # Friendly names of the apps that will be installed (OneDrive/Groove count once).
    [string[]] AppLabels() {
        $l = [System.Collections.Generic.List[string]]::new()
        foreach ($a in [AppCatalog]::All()) {
            $has = $false
            foreach ($id in $a.OdtIds) { if ($this.KeepApps -contains $id) { $has = $true } }
            if ($has) { $l.Add($a.Label) }
        }
        foreach ($x in $this.AddOns) { $l.Add($x) }
        return $l.ToArray()
    }

    [string[]] ExcludedApps() {
        $list = [System.Collections.Generic.List[string]]::new()
        if ($null -ne $this.Product -and $this.Product.Standalone) { return $list.ToArray() }
        foreach ($a in [OfficePlan]::KnownApps()) {
            if (-not ($this.KeepApps -contains $a)) { $list.Add($a) }
        }
        if ($this.OdtBuild -ge 17000) {
            foreach ($a in @('OutlookForWindows', 'Bing')) {
                if (-not ($this.KeepApps -contains $a)) { $list.Add($a) }
            }
        }
        return $list.ToArray()
    }

    static [bool] IsLanguageId([string]$t) { return ($t -match '^(MatchOS|[A-Za-z]{2,3}(-[A-Za-z0-9]{2,8}){0,2})$') }

    [string[]] Languages() {
        $l = [System.Collections.Generic.List[string]]::new()
        foreach ($raw in $this.Language.Split(',')) {
            $t = $raw.Trim()
            if ([OfficePlan]::IsLanguageId($t) -and -not $l.Contains($t)) { $l.Add($t) }
        }
        if ($l.Count -eq 0) { $l.Add('MatchOS') }
        return $l.ToArray()
    }

    # What was typed but is not a language id (it is left out, so say so instead of silently using another).
    [string[]] IgnoredLanguages() {
        $l = [System.Collections.Generic.List[string]]::new()
        foreach ($raw in $this.Language.Split(',')) {
            $t = $raw.Trim()
            if ($t.Length -gt 0 -and -not [OfficePlan]::IsLanguageId($t)) { $l.Add($t) }
        }
        return $l.ToArray()
    }

    hidden static [System.Xml.XmlElement] El([System.Xml.XmlDocument]$doc, [System.Xml.XmlNode]$parent, [string]$name, [string[]]$attrs) {
        $e = $doc.CreateElement($name)
        for ($i = 0; ($i + 1) -lt $attrs.Length; $i += 2) { $e.SetAttribute($attrs[$i], $attrs[$i + 1]) }
        [void]$parent.AppendChild($e)
        return $e
    }

    hidden static [string] ToXml([System.Xml.XmlDocument]$doc) {
        $sw = [System.IO.StringWriter]::new()
        $settings = [System.Xml.XmlWriterSettings]::new()
        $settings.Indent = $true
        $settings.OmitXmlDeclaration = $true
        $xw = [System.Xml.XmlWriter]::Create($sw, $settings)
        try { $doc.Save($xw) } finally { $xw.Close() }
        return $sw.ToString()
    }

    hidden [void] AddLanguages([System.Xml.XmlDocument]$doc, [System.Xml.XmlNode]$prod) {
        foreach ($lang in $this.Languages()) {
            if ($lang -eq 'MatchOS') { [void][OfficePlan]::El($doc, $prod, 'Language', [string[]]@('ID', 'MatchOS', 'Fallback', 'en-us')) }
            else { [void][OfficePlan]::El($doc, $prod, 'Language', [string[]]@('ID', $lang)) }
        }
    }

    [string] BuildInstallXml() {
        $doc = [System.Xml.XmlDocument]::new()
        $cfg = $doc.CreateElement('Configuration')
        [void]$doc.AppendChild($cfg)
        $addAttrs = [System.Collections.Generic.List[string]]::new()
        foreach ($x in @('OfficeClientEdition', $this.Edition, 'Channel', $this.Channel)) { $addAttrs.Add($x) }
        if ($this.SourcePath) { $addAttrs.Add('SourcePath'); $addAttrs.Add($this.SourcePath) }
        $add = [OfficePlan]::El($doc, $cfg, 'Add', $addAttrs.ToArray())
        $prod = [OfficePlan]::El($doc, $add, 'Product', [string[]]@('ID', $this.Product.ProductId))
        $this.AddLanguages($doc, $prod)
        foreach ($app in $this.ExcludedApps()) { [void][OfficePlan]::El($doc, $prod, 'ExcludeApp', [string[]]@('ID', $app)) }
        foreach ($extra in $this.AddOns) {
            $id = [Catalog]::AddOnId($this.Product, $extra)
            if ($id.Length -eq 0) { continue }
            $ep = [OfficePlan]::El($doc, $add, 'Product', [string[]]@('ID', $id))
            $this.AddLanguages($doc, $ep)
        }
        if ($this.RemoveMsi) { [void][OfficePlan]::El($doc, $cfg, 'RemoveMSI', [string[]]@()) }
        $upd = 'FALSE'
        if ($this.UpdatesEnabled) { $upd = 'TRUE' }
        [void][OfficePlan]::El($doc, $cfg, 'Updates', [string[]]@('Enabled', $upd))
        $level = 'Full'
        if ($this.Silent) { $level = 'None' }
        [void][OfficePlan]::El($doc, $cfg, 'Display', [string[]]@('Level', $level, 'AcceptEULA', 'TRUE'))
        [void][OfficePlan]::El($doc, $cfg, 'Property', [string[]]@('Name', 'FORCEAPPSHUTDOWN', 'Value', 'FALSE'))
        [void][OfficePlan]::El($doc, $cfg, 'Property', [string[]]@('Name', 'PinIconsToTaskbar', 'Value', 'FALSE'))
        if ($this.LogPath) { [void][OfficePlan]::El($doc, $cfg, 'Logging', [string[]]@('Level', 'Standard', 'Path', $this.LogPath)) }
        return [OfficePlan]::ToXml($doc)
    }

    static [string] BuildRemoveXml([string]$logPath) {
        $doc = [System.Xml.XmlDocument]::new()
        $cfg = $doc.CreateElement('Configuration')
        [void]$doc.AppendChild($cfg)
        [void][OfficePlan]::El($doc, $cfg, 'Remove', [string[]]@('All', 'TRUE'))
        [void][OfficePlan]::El($doc, $cfg, 'Display', [string[]]@('Level', 'None', 'AcceptEULA', 'TRUE'))
        [void][OfficePlan]::El($doc, $cfg, 'Property', [string[]]@('Name', 'FORCEAPPSHUTDOWN', 'Value', 'TRUE'))
        if ($logPath) { [void][OfficePlan]::El($doc, $cfg, 'Logging', [string[]]@('Level', 'Standard', 'Path', $logPath)) }
        return [OfficePlan]::ToXml($doc)
    }
}

# Everything we can learn about Office on this machine, read-only.
class OfficeState {
    [Ctx] $Ctx
    [bool] $C2RPresent = $false
    [string[]] $C2RProducts = @()
    [string] $C2RVersion = ''
    [string] $C2RPlatform = ''
    [string] $C2RCulture = ''
    [string] $C2RChannelUrl = ''
    [string] $C2RInstallPath = ''
    [string] $C2RUpdateUrl = ''
    [string] $LastScenario = ''
    [string] $LastScenarioResult = ''
    [string[]] $ScenarioKeys = @()
    [object] $Arp
    [object] $Msi
    [object] $Apps
    [object] $Folders
    [object] $Tasks
    [object] $AppX
    [string[]] $OldVersions = @()
    [bool] $SvcExists = $false
    [string] $SvcStart = ''
    [string] $SvcState = ''
    [bool] $ClientExeExists = $false
    [object] $Errors

    OfficeState([Ctx]$ctx) {
        $this.Ctx = $ctx
        $this.Reset()
    }

    hidden [void] Reset() {
        $this.C2RPresent = $false
        $this.C2RProducts = [string[]]@()
        $this.C2RVersion = ''
        $this.Arp = [System.Collections.Generic.List[object]]::new()
        $this.Msi = [System.Collections.Generic.List[object]]::new()
        $this.Apps = [ordered]@{}
        $this.Folders = [System.Collections.Generic.List[string]]::new()
        $this.Tasks = [System.Collections.Generic.List[string]]::new()
        $this.AppX = [System.Collections.Generic.List[string]]::new()
        $this.Errors = [System.Collections.Generic.List[string]]::new()
    }

    [void] Refresh() {
        $this.Reset()
        try { $this.ReadC2R() } catch { $this.Errors.Add('c2r: ' + $_.Exception.Message) }
        try { $this.ReadArp() } catch { $this.Errors.Add('arp: ' + $_.Exception.Message) }
        try { $this.ReadMsi() } catch { $this.Errors.Add('msi: ' + $_.Exception.Message) }
        try { $this.ReadFiles() } catch { $this.Errors.Add('files: ' + $_.Exception.Message) }
        try { $this.ReadService() } catch { $this.Errors.Add('service: ' + $_.Exception.Message) }
        try { $this.ReadTasks() } catch { $this.Errors.Add('tasks: ' + $_.Exception.Message) }
        try { $this.ReadAppx() } catch { $this.Errors.Add('appx: ' + $_.Exception.Message) }
        try { $this.ReadOld() } catch { $this.Errors.Add('old: ' + $_.Exception.Message) }
    }

    hidden [void] ReadC2R() {
        $root = 'SOFTWARE\Microsoft\Office\ClickToRun'
        $cfg = $root + '\Configuration'
        $this.C2RPresent = [RegUtil]::KeyExists('HKLM', '64', $root)
        $ids = [RegUtil]::GetString('HKLM', '64', $cfg, 'ProductReleaseIds')
        $list = [System.Collections.Generic.List[string]]::new()
        foreach ($i in $ids.Split(',')) { if ($i.Trim().Length -gt 0) { $list.Add($i.Trim()) } }
        $this.C2RProducts = $list.ToArray()
        $v = [RegUtil]::GetString('HKLM', '64', $cfg, 'VersionToReport')
        if (-not $v) { $v = [RegUtil]::GetString('HKLM', '64', $cfg, 'ClientVersionToReport') }
        $this.C2RVersion = $v
        $this.C2RPlatform = [RegUtil]::GetString('HKLM', '64', $cfg, 'Platform')
        $this.C2RCulture = [RegUtil]::GetString('HKLM', '64', $cfg, 'ClientCulture')
        $this.C2RChannelUrl = [RegUtil]::GetString('HKLM', '64', $cfg, 'CDNBaseUrl')
        $this.C2RUpdateUrl = [RegUtil]::GetString('HKLM', '64', $cfg, 'UpdateUrl')
        $this.C2RInstallPath = [RegUtil]::GetString('HKLM', '64', $cfg, 'InstallationPath')
        $this.LastScenario = [RegUtil]::GetString('HKLM', '64', $cfg, 'LastScenario')
        $this.LastScenarioResult = [RegUtil]::GetString('HKLM', '64', $cfg, 'LastScenarioResult')
        $this.ScenarioKeys = [RegUtil]::SubKeyNames('HKLM', '64', $root + '\Scenario')
    }

    hidden [void] ReadArp() {
        foreach ($view in @('64', '32')) {
            $root = [RegUtil]::Open('HKLM', $view, 'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall')
            if ($null -eq $root) { continue }
            try {
                foreach ($name in $root.GetSubKeyNames()) {
                    $k = $null
                    try { $k = $root.OpenSubKey($name) } catch { $k = $null }
                    if ($null -eq $k) { continue }
                    try {
                        $display = [string]$k.GetValue('DisplayName', '')
                        $uninst = [string]$k.GetValue('UninstallString', '')
                        $isOffice = ($uninst -match 'OfficeClickToRun') -or ($name -match '0000000FF1CE\}?$') -or ($display -match '^(Microsoft (Office|365)|Office 16 Click)')
                        if (-not $isOffice) { continue }
                        $exe = ''
                        $em = [regex]::Match($uninst, '^\s*"([^"]+\.exe)"')
                        if (-not $em.Success) { $em = [regex]::Match($uninst, '^\s*([^\s"]+\.exe)') }
                        if ($em.Success) { $exe = $em.Groups[1].Value }
                        $isMsiexec = ($exe -match '(?i)msiexec')
                        $exeKnown = ($exe.Length -gt 0 -and -not $isMsiexec)
                        $exeExists = $false
                        if ($exeKnown) { $exeExists = [System.IO.File]::Exists($exe) }
                        $this.Arp.Add(@{
                                Key = $name; Name = $display; Version = [string]$k.GetValue('DisplayVersion', ''); View = $view
                                IsC2R = ($uninst -match 'OfficeClickToRun'); ExePath = $exe; ExeKnown = $exeKnown; ExeExists = $exeExists
                            })
                    }
                    finally { $k.Dispose() }
                }
            }
            finally { $root.Dispose() }
        }
    }

    hidden [void] ReadMsi() {
        $prodRoot = [RegUtil]::Open('HKLM', '64', 'SOFTWARE\Classes\Installer\Products')
        if ($null -eq $prodRoot) { return }
        try {
            foreach ($packed in $prodRoot.GetSubKeyNames()) {
                if ($packed -notmatch '^[0-9A-Fa-f]{32}$') { continue }
                if (-not $packed.ToUpper().EndsWith('F01FEC')) { continue }
                $pk = $null
                try { $pk = $prodRoot.OpenSubKey($packed) } catch { $pk = $null }
                if ($null -eq $pk) { continue }
                $name = ''
                try { $name = [string]$pk.GetValue('ProductName', '') } finally { $pk.Dispose() }
                $ip = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UserData\S-1-5-18\Products\' + $packed + '\InstallProperties'
                $lp = [RegUtil]::GetString('HKLM', '64', $ip, 'LocalPackage')
                $hasLp = ($lp.Length -gt 0)
                $lpExists = $false
                if ($hasLp) { $lpExists = [System.IO.File]::Exists($lp) }
                $this.Msi.Add(@{
                        Packed = $packed; Guid = [PackedGuid]::Unpack($packed); Name = $name
                        Version = [RegUtil]::GetString('HKLM', '64', $ip, 'DisplayVersion')
                        HasInstallProps = [RegUtil]::KeyExists('HKLM', '64', $ip)
                        LocalPackage = $lp; LocalPackageExists = $lpExists
                        IsC2RSupport = ($name -match 'Click-to-Run')
                    })
            }
        }
        finally { $prodRoot.Dispose() }
    }

    # The folders Office apps live in: Click-to-Run and Windows Installer Office, 64 and 32-bit.
    static [string[]] AppRoots() {
        $roots = [System.Collections.Generic.List[string]]::new()
        foreach ($base in @([EnvUtil]::Get('ProgramFiles'), [EnvUtil]::Get('ProgramFiles(x86)'))) {
            if (-not $base) { continue }
            foreach ($rel in @('Microsoft Office\root\Office16', 'Microsoft Office\Office16', 'Microsoft Office\Office15', 'Microsoft Office\Office14')) {
                $roots.Add([System.IO.Path]::Combine($base, $rel))
            }
        }
        return $roots.ToArray()
    }

    # The Office apps on the disk, by program file (WINWORD.EXE ...): a quick look for the start page.
    static [string[]] AppsOnDisk() {
        $found = [System.Collections.Generic.List[string]]::new()
        $roots = [OfficeState]::AppRoots()
        foreach ($exe in [AppCatalog]::Executables()) {
            foreach ($r in $roots) {
                if ([System.IO.File]::Exists([System.IO.Path]::Combine($r, $exe))) { $found.Add($exe); break }
            }
        }
        return $found.ToArray()
    }

    hidden [void] ReadFiles() {
        $pf = [EnvUtil]::Get('ProgramFiles')
        $pf86 = [EnvUtil]::Get('ProgramFiles(x86)')
        $pd = [EnvUtil]::Get('ProgramData')
        $cf = [EnvUtil]::Get('CommonProgramFiles')
        $roots = [OfficeState]::AppRoots()
        foreach ($exe in [AppCatalog]::Executables()) {
            foreach ($r in $roots) {
                $path = [System.IO.Path]::Combine($r, $exe)
                if ([System.IO.File]::Exists($path)) {
                    $ver = ''
                    try { $ver = [System.Diagnostics.FileVersionInfo]::GetVersionInfo($path).FileVersion } catch { }
                    $this.Apps[$exe] = @{ Path = $path; Version = [string]$ver }
                    break
                }
            }
        }
        $dirs = @(
            [EnvUtil]::Join($pf, 'Microsoft Office'),
            [EnvUtil]::Join($pf86, 'Microsoft Office'),
            [EnvUtil]::Join($cf, 'Microsoft Shared\ClickToRun'),
            [EnvUtil]::Join($pd, 'Microsoft\ClickToRun'),
            [EnvUtil]::Join($pd, 'Microsoft\Office'),
            [EnvUtil]::Join($cf, 'Microsoft Shared\OFFICE16')
        )
        foreach ($d in $dirs) { if ($d -and [System.IO.Directory]::Exists($d)) { $this.Folders.Add($d) } }
        $this.ClientExeExists = [System.IO.File]::Exists([EnvUtil]::Join($cf, 'Microsoft Shared\ClickToRun\OfficeClickToRun.exe'))
    }

    hidden [void] ReadService() {
        $svc = [CimUtil]::First('Win32_Service', '', "Name='ClickToRunSvc'")
        if ($null -ne $svc) {
            $this.SvcExists = $true
            $this.SvcStart = [string]$svc.StartMode
            $this.SvcState = [string]$svc.State
        }
    }

    hidden [void] ReadTasks() {
        if (-not (Get-Command -Name Get-ScheduledTask -ErrorAction SilentlyContinue)) { return }
        $found = @(Get-ScheduledTask -TaskPath '\Microsoft\Office\*' -ErrorAction SilentlyContinue)
        foreach ($t in $found) { $this.Tasks.Add([string]$t.TaskName) }
    }

    hidden [void] ReadAppx() {
        if (-not (Get-Command -Name Get-AppxPackage -ErrorAction SilentlyContinue)) { return }
        $pkgs = @()
        if ($this.Ctx.IsAdmin) { $pkgs = @(Get-AppxPackage -AllUsers -ErrorAction SilentlyContinue) }
        else { $pkgs = @(Get-AppxPackage -ErrorAction SilentlyContinue) }
        foreach ($p in $pkgs) {
            if ($p.Name -match '^Microsoft\.(Office\.Desktop|MicrosoftOfficeHub|Office\.(Excel|Word|PowerPoint|OneNote|Outlook))') {
                $this.AppX.Add([string]$p.Name + ' ' + [string]$p.Version)
            }
        }
    }

    hidden [void] ReadOld() {
        $found = [System.Collections.Generic.List[string]]::new()
        foreach ($v in @('14.0', '15.0')) {
            foreach ($view in @('64', '32')) {
                if ([RegUtil]::KeyExists('HKLM', $view, 'SOFTWARE\Microsoft\Office\' + $v + '\Common\InstallRoot')) { $found.Add($v + ' (' + $view + '-bit view)') }
            }
        }
        $this.OldVersions = $found.ToArray()
    }

    # derived facts
    [bool] IsInstalled() { return ($this.Apps.Count -gt 0) }

    [bool] HasOffice() {
        if ($this.C2RPresent -or $this.C2RProducts.Count -gt 0) { return $true }
        if ($this.Arp.Count -gt 0 -or $this.Msi.Count -gt 0) { return $true }
        if ($this.Apps.Count -gt 0) { return $true }
        if ($this.SvcExists -or $this.Tasks.Count -gt 0) { return $true }
        return $false
    }

    [bool] HasMsiOffice() {
        foreach ($m in $this.Msi) { if (-not $m.IsC2RSupport) { return $true } }
        return $false
    }

    [bool] HasApp([string]$exe) { return $this.Apps.Contains($exe) }

    [object[]] BrokenUninstalls() {
        $b = [System.Collections.Generic.List[object]]::new()
        foreach ($a in $this.Arp) { if ($a.IsC2R -and $a.ExeKnown -and (-not $a.ExeExists)) { $b.Add($a) } }
        return $b.ToArray()
    }

    [object[]] OrphanMsi() {
        $b = [System.Collections.Generic.List[object]]::new()
        foreach ($m in $this.Msi) { if ((-not $m.HasInstallProps) -or ($m.LocalPackage -and -not $m.LocalPackageExists)) { $b.Add($m) } }
        return $b.ToArray()
    }

    [bool] HasC2RArp() {
        foreach ($a in $this.Arp) { if ($a.IsC2R) { return $true } }
        return $false
    }

    [string[]] Describe() {
        $l = [System.Collections.Generic.List[string]]::new()
        if ($this.C2RProducts.Count -gt 0) { $l.Add('Click-to-Run products: ' + ($this.C2RProducts -join ', ') + '  version ' + $this.C2RVersion + '  ' + $this.C2RPlatform) }
        elseif ($this.C2RPresent) { $l.Add('Click-to-Run registry key present but no product registered (leftover).') }
        foreach ($a in $this.Arp) { $l.Add('Uninstall entry: ' + $a.Name + ' ' + $a.Version) }
        foreach ($m in $this.Msi) { $l.Add('Windows Installer product: ' + $m.Name + ' ' + $m.Guid) }
        foreach ($k in $this.Apps.Keys) { $l.Add('App file: ' + $k + ' ' + $this.Apps[$k].Version) }
        foreach ($f in $this.Folders) { $l.Add('Folder: ' + $f) }
        if ($this.SvcExists) { $l.Add('Service ClickToRunSvc: ' + $this.SvcState + ' / ' + $this.SvcStart) }
        foreach ($t in $this.Tasks) { $l.Add('Scheduled task: ' + $t) }
        foreach ($p in $this.AppX) { $l.Add('Store package: ' + $p) }
        return $l.ToArray()
    }
}

# Which Office this PC has, or had before OfficeRescue removed it (a restart can come in between), so that
# "Choose for me" installs the product the person already owns instead of a subscription they may not have.
class OwnedOffice {
    [string[]] $Installed = @()
    [string[]] $Removed = @()

    static [string] FileName() { return 'removed-office.txt' }

    # Product ids from a comma or line separated list; anything that is not a plain id is dropped.
    static [string[]] Parse([string]$text) {
        $l = [System.Collections.Generic.List[string]]::new()
        if ([string]::IsNullOrEmpty($text)) { return $l.ToArray() }
        foreach ($t in ($text -split '[,\r\n]+')) {
            $s = $t.Trim()
            if ($s -match '^[A-Za-z0-9]{2,64}$' -and -not $l.Contains($s)) { $l.Add($s) }
        }
        return $l.ToArray()
    }

    static [OwnedOffice] Read([string]$workDir) {
        $o = [OwnedOffice]::new()
        try { $o.Installed = [OwnedOffice]::Parse([RegUtil]::GetString('HKLM', '64', 'SOFTWARE\Microsoft\Office\ClickToRun\Configuration', 'ProductReleaseIds')) } catch { }
        try {
            if (-not [string]::IsNullOrEmpty($workDir)) {
                $f = [System.IO.Path]::Combine($workDir, [OwnedOffice]::FileName())
                if ([System.IO.File]::Exists($f)) { $o.Removed = [OwnedOffice]::Parse([System.IO.File]::ReadAllText($f)) }
            }
        }
        catch { }
        return $o
    }

    # Written just before Office is removed, in the work folder that only administrators can change.
    static [void] Remember([string]$workDir, [string[]]$ids) {
        if ([string]::IsNullOrEmpty($workDir) -or $null -eq $ids -or $ids.Length -eq 0) { return }
        try {
            $lines = [System.Collections.Generic.List[string]]::new()
            $lines.Add('# Office products that OfficeRescue removed on ' + [Fmt]::Iso([datetime]::Now))
            foreach ($id in [OwnedOffice]::Parse(($ids -join ','))) { $lines.Add($id) }
            $text = ($lines.ToArray() -join [Environment]::NewLine) + [Environment]::NewLine
            [System.IO.File]::WriteAllText([System.IO.Path]::Combine($workDir, [OwnedOffice]::FileName()), $text, [System.Text.UTF8Encoding]::new($false))
        }
        catch { }
    }

    # Catalog key to install when the person lets OfficeRescue choose.
    [string] Choice() {
        $k = [Catalog]::Owned($this.Installed)
        if ($k) { return $k }
        $k = [Catalog]::Owned($this.Removed)
        if ($k) { return $k }
        return 'M365-Home'
    }

    # 'installed', 'removed', or '' when nothing is known and the default product is used.
    [string] ChoiceSource() {
        if ([Catalog]::Owned($this.Installed)) { return 'installed' }
        if ([Catalog]::Owned($this.Removed)) { return 'removed' }
        return ''
    }

    # Visio and Project among the installed products (they are removed with the rest of Office).
    [string[]] InstalledAddOns() {
        $l = [System.Collections.Generic.List[string]]::new()
        foreach ($id in $this.Installed) {
            if ($id -match '^(?i)Visio' -and -not $l.Contains('Visio')) { $l.Add('Visio') }
            if ($id -match '^(?i)Project' -and -not $l.Contains('Project')) { $l.Add('Project') }
        }
        return $l.ToArray()
    }
}

# What to install and how: builds the ODT configuration documents.

class DiagCheck {
    [string] $Name = 'check'
    [string] $Title = 'Check'
    [string] $Category = 'General'
    [bool] $RequiresAdmin = $false
    [bool] $Quick = $false     # also part of the install preflight
    [Ctx] $Ctx

    # Wrapper: skips politely without admin rights, times the check, and turns any exception
    # into a finding so one broken probe can never stop the report.
    [void] Execute() {
        $c = $this.Ctx
        if ($this.RequiresAdmin -and -not $c.IsAdmin) {
            [Ui]::Warn('Skipped (needs administrator): ' + $this.Title)
            [void]$c.Report.Add('LIMITED.' + $this.Name.ToUpper(), $this.Category, [Severity]::Info, 'Skipped: ' + $this.Title, 'Run as administrator to include this check.', '')
            return
        }
        [Ui]::Step($this.Title)
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        try { $this.Run() }
        catch {
            $msg = $_.Exception.Message
            $c.Log.Error('check ' + $this.Name + ' failed: ' + $msg)
            [void]$c.Report.Add('CHECK.ERROR.' + $this.Name.ToUpper(), $this.Category, [Severity]::Info, 'Check could not complete: ' + $this.Title, $msg, '')
        }
        $sw.Stop()
        $c.Report.AddFact('Timing (s)', $this.Name, [Math]::Round($sw.Elapsed.TotalSeconds, 1))
    }

    [void] Run() { }

    [void] Fact([string]$key, [object]$value) { $this.Ctx.Report.AddFact($this.Category, $key, $value) }
    [void] Text([string]$key, [object]$value) { $this.Ctx.Report.AddText($this.Category, $key, $value) }
    [void] Note([string]$id, [Severity]$sev, [string]$title, [string]$detail, [string]$remedy, [bool]$blocking) {
        [void]$this.Ctx.Report.Add($id, $this.Category, $sev, $title, $detail, $remedy, $blocking)
    }
    [void] Note([string]$id, [Severity]$sev, [string]$title, [string]$detail, [string]$remedy) {
        $this.Note($id, $sev, $title, $detail, $remedy, $false)
    }
    [void] Pass([string]$id, [string]$title) { $this.Note($id, [Severity]::Pass, $title, '', '', $false) }
}

class EnvCheck : DiagCheck {
    EnvCheck([Ctx]$ctx) {
        $this.Ctx = $ctx; $this.Name = 'env'; $this.Title = 'Tool environment'; $this.Category = 'Tool'; $this.Quick = $true
    }
    [void] Run() {
        $c = $this.Ctx
        $this.Fact('Version', $c.Version)
        $this.Fact('Mode', $c.Mode)
        $this.Fact('PowerShell', $c.PSVer + ' (' + $c.PSEdition + ')')
        $this.Fact('Process is 64-bit', [Environment]::Is64BitProcess)
        $this.Fact('OS is 64-bit', [Environment]::Is64BitOperatingSystem)
        $this.Fact('Elevated', $c.IsAdmin)
        $this.Fact('Deep mode', $c.Deep)
        $this.Fact('UI language', [System.Globalization.CultureInfo]::CurrentUICulture.Name)
        $this.Fact('Regional format', [System.Globalization.CultureInfo]::CurrentCulture.Name)
        if (-not $c.IsAdmin) {
            $this.Note('ENV.NOTADMIN', [Severity]::Warn, 'Not running as administrator', 'Event logs, SMART, Store packages of all users, DISM and some registry areas are skipped or incomplete.', 'Re-run and accept the UAC prompt.')
        }
        if ([Environment]::Is64BitOperatingSystem -and -not [Environment]::Is64BitProcess) {
            $this.Note('ENV.32BIT', [Severity]::Warn, 'Running in a 32-bit PowerShell on 64-bit Windows', 'Registry and file-system redirection can hide Office entries.', 'Start the 64-bit Windows PowerShell.')
        }
        if ($c.ScriptDir -match '(?i)\\Temp\\Temp\d+_[^\\]*\.zip(\\|$)|\.zip\\') {
            $this.Note('ENV.ZIPPATH', [Severity]::Fail, 'OfficeRescue is running from inside a ZIP file', 'Windows only unpacks the file you double-clicked into a temporary folder, so parts of the tool are missing and the result can be wrong.', 'Close this, right-click the ZIP file, choose Extract All, and start OfficeRescue from the extracted folder.', $true)
        }
        if ($c.WorkDir -match '(?i)\\(OneDrive|Dropbox|Google Drive|iCloudDrive|Box)(\\|$)') {
            $this.Note('ENV.SYNCPATH', [Severity]::Warn, 'The work folder is inside a cloud-sync folder', 'Sync programs lock and re-upload files while they are written, which slows or breaks a multi-gigabyte download.', 'Choose a work folder outside OneDrive / Dropbox (the default is fine).')
        }
        $open = [ProcUtil]::Running([ProcUtil]::AppNames())
        if ($open.Length -gt 0) {
            $this.Note('OFFICE.APPS.OPEN', [Severity]::Info, ('Office programs are open: ' + ([ProcUtil]::Friendly($open) -join ', ')), 'They are closed automatically before Office is removed, so anything unsaved in them would be lost.', 'Save and close your Office files first.')
        }
        $cs = [CimUtil]::First('Win32_ComputerSystem')
        if ($null -ne $cs -and $cs.UserName) {
            $me = [Environment]::UserDomainName + '\' + [Environment]::UserName
            $same = ([string]$cs.UserName -ieq $me)
            $this.Fact('Running as the logged-on user', $same)
            if (-not $same) {
                $this.Note('ENV.OTHERUSER', [Severity]::Info, 'Elevated under a different account than the logged-on user', 'Per-user data (HKCU, %TEMP%, Store apps) belongs to the admin account, not to the person who normally uses this PC.', '')
            }
        }
    }
}

class OsCheck : DiagCheck {
    OsCheck([Ctx]$ctx) {
        $this.Ctx = $ctx; $this.Name = 'os'; $this.Title = 'Windows version, edition and policy'; $this.Category = 'Windows'; $this.Quick = $true
    }
    [void] Run() {
        $os = [CimUtil]::First('Win32_OperatingSystem')
        $cs = [CimUtil]::First('Win32_ComputerSystem')
        $cv = 'SOFTWARE\Microsoft\Windows NT\CurrentVersion'
        $build = 0
        if ($null -ne $os) { $build = [int]$os.BuildNumber }
        $ubr = [RegUtil]::GetInt('HKLM', '64', $cv, 'UBR', 0)
        $display = [RegUtil]::GetString('HKLM', '64', $cv, 'DisplayVersion')
        if (-not $display) { $display = [RegUtil]::GetString('HKLM', '64', $cv, 'ReleaseId') }
        $edition = [RegUtil]::GetString('HKLM', '64', $cv, 'EditionID')
        $itype = [RegUtil]::GetString('HKLM', '64', $cv, 'InstallationType')
        if ($null -ne $os) {
            $this.Text('Caption', [string]$os.Caption)
            $this.Fact('Version', [string]$os.Version)
            $this.Fact('Architecture', [string]$os.OSArchitecture)
            if ($os.LastBootUpTime) {
                $this.Fact('Uptime (hours)', [Math]::Round(([datetime]::Now - [datetime]$os.LastBootUpTime).TotalHours, 1))
            }
        }
        $this.Fact('Build', ([string]$build + '.' + [string]$ubr))
        $this.Fact('Feature update', $display)
        $this.Fact('Edition', $edition)
        $this.Fact('Installation type', $itype)
        $this.Fact('Fast Startup (HiberbootEnabled)', [RegUtil]::GetInt('HKLM', '64', 'SYSTEM\CurrentControlSet\Control\Session Manager\Power', 'HiberbootEnabled', -1))
        if ($null -ne $cs) {
            $this.Text('Manufacturer', [string]$cs.Manufacturer)
            $this.Text('Model', [string]$cs.Model)
            $this.Fact('Domain joined', [bool]$cs.PartOfDomain)
            if ($cs.PartOfDomain) {
                $this.Note('OS.DOMAIN', [Severity]::Info, 'Computer is joined to a domain', 'Group Policy may restrict installers, proxies or Office update sources.', 'Check the Policies section of this report before changing anything.')
            }
        }

        if ($build -gt 0 -and $build -lt 17763) {
            $this.Note('OS.TOOOLD', [Severity]::Critical, ('Windows build ' + $build + ' is too old for current Office installers'), 'Current Click-to-Run builds need Windows 10 1809 (17763) or newer.', 'Update Windows first (or use an older Office that supports this build).', $true)
        }
        elseif ($build -ge 17763 -and $build -lt 22000) {
            $this.Note('OS.WIN10', [Severity]::Warn, 'Windows 10 is past its mainstream support date (14 Oct 2025)', 'Microsoft states that Microsoft 365 Apps keep receiving security updates on Windows 10 until 10 Oct 2028. The published requirements for Office 2021/2024 list Windows 11 (some retail pages still say Windows 10 or 11), so those editions are less certain on Windows 10 even though they normally install.', 'Prefer Microsoft 365 Apps on Windows 10, or move the PC to Windows 11 if it is eligible.')
        }
        elseif ($build -ge 22000) {
            $this.Pass('OS.WIN11', 'Windows 11 (supported by every current Office edition)')
        }
        $arch = ''
        if ($null -ne $os) { $arch = [string]$os.OSArchitecture }
        if ($arch -match 'ARM') {
            if ($build -gt 0 -and $build -lt 22000) {
                $this.Note('OS.ARM10', [Severity]::Warn, 'Windows 10 on an Arm-based PC', 'Microsoft states that the 64-bit edition of Microsoft 365 Apps for Arm-based PCs needs Windows 11, and that the 32-bit edition is out of support on Arm (security updates end in December 2026).', 'Upgrade the PC to Windows 11 if it offers it, then run OfficeRescue again.')
            }
            else {
                $this.Note('OS.ARM', [Severity]::Info, 'Arm-based PC', 'The installer chooses the 64-bit edition, which includes the Arm-optimised parts. A 32-bit choice is not supported on Arm: Microsoft ended it.', '')
            }
        }
        if ($itype -eq 'Server') {
            $this.Note('OS.SERVER', [Severity]::Info, 'Windows Server detected', 'Office on Server needs product-specific support (check the Office edition and Remote Desktop licensing).', '')
        }
        if ($edition -match 'LTSC|EnterpriseS') {
            $this.Note('OS.LTSC', [Severity]::Info, 'Windows LTSC edition', 'Office LTSC 2021/2024 or Microsoft 365 Apps are the supported match for this edition.', '')
        }
        $sMode = [RegUtil]::GetInt('HKLM', '64', 'SYSTEM\CurrentControlSet\Control\CI\Policy', 'SkuPolicyRequired', 0)
        $this.Fact('Windows S mode', ($sMode -eq 1))
        if ($sMode -eq 1) {
            $this.Note('OS.SMODE', [Severity]::Critical, 'Windows is in S mode', 'S mode only runs Microsoft Store apps, so the Office Deployment Tool cannot install desktop Office.', 'Switch out of S mode in Settings > Activation (one-way, free), then retry.', $true)
        }
        $sac = [RegUtil]::GetInt('HKLM', '64', 'SYSTEM\CurrentControlSet\Control\CI\Policy', 'VerifiedAndReputablePolicyState', -1)
        $this.Fact('Smart App Control state (0 off, 1 on, 2 evaluation)', $sac)
        if ($sac -eq 1) {
            $this.Note('SEC.SAC', [Severity]::Info, 'Smart App Control is on', 'It can block installers it does not know. The ODT is Microsoft-signed, so this is usually fine.', 'If the installer is blocked, turn Smart App Control off (it cannot be re-enabled without a Windows reset).')
        }
    }
}

class HardwareCheck : DiagCheck {
    HardwareCheck([Ctx]$ctx) {
        $this.Ctx = $ctx; $this.Name = 'hardware'; $this.Title = 'Hardware: CPU, memory, disks, health'; $this.Category = 'Hardware'; $this.Quick = $true
    }

    hidden [string] MediaName([int]$t) {
        switch ($t) {
            3 { return 'HDD' }
            4 { return 'SSD' }
            5 { return 'SCM' }
        }
        return 'unspecified'
    }
    hidden [string] BusName([int]$t) {
        switch ($t) {
            3 { return 'ATA' }
            7 { return 'USB' }
            8 { return 'RAID' }
            11 { return 'SATA' }
            12 { return 'SD' }
            13 { return 'MMC' }
            16 { return 'Storage Spaces' }
            17 { return 'NVMe' }
        }
        return ('bus ' + [string]$t)
    }
    hidden [string] HealthName([int]$t) {
        switch ($t) {
            0 { return 'Healthy' }
            1 { return 'Warning' }
            2 { return 'Unhealthy' }
        }
        return 'Unknown'
    }

    [void] Run() {
        $c = $this.Ctx
        $cpu = [CimUtil]::First('Win32_Processor')
        if ($null -ne $cpu) {
            $this.Text('CPU', ([string]$cpu.Name).Trim())
            $this.Fact('CPU cores / threads', ([string]$cpu.NumberOfCores + ' / ' + [string]$cpu.NumberOfLogicalProcessors))
            $this.Fact('CPU max MHz', [int]$cpu.MaxClockSpeed)
        }

        $os = [CimUtil]::First('Win32_OperatingSystem')
        $totalGb = 0.0
        if ($null -ne $os) {
            $totalGb = [Math]::Round(([double]$os.TotalVisibleMemorySize) / 1048576.0, 2)
            $freeGb = [Math]::Round(([double]$os.FreePhysicalMemory) / 1048576.0, 2)
            $this.Fact('RAM total (GB)', $totalGb)
            $this.Fact('RAM free now (GB)', $freeGb)
        }
        if ($totalGb -gt 0 -and $totalGb -lt 2.0) {
            $this.Note('HW.RAM.LOW', [Severity]::Fail, ('Only ' + $totalGb + ' GB of RAM'), 'Below Microsoft''s 2 GB minimum for 32-bit Office; the system will swap constantly.', 'Add RAM, or install 32-bit Office and expect it to be slow.')
        }
        elseif ($totalGb -gt 0 -and $totalGb -lt 3.5) {
            $this.Note('HW.RAM.LOW', [Severity]::Warn, ('Low RAM: ' + $totalGb + ' GB'), 'Microsoft lists 4 GB as the minimum for 64-bit Office. Windows plus an installer on this much memory swaps heavily, which looks like a hang.', 'Close everything else during the install; consider more RAM.')
        }
        elseif ($totalGb -gt 0) { $this.Pass('HW.RAM.OK', ('RAM looks adequate (' + $totalGb + ' GB)')) }

        $cs = [CimUtil]::First('Win32_ComputerSystem')
        if ($null -ne $cs) { $this.Fact('Pagefile automatically managed', [bool]$cs.AutomaticManagedPagefile) }
        $pf = [CimUtil]::Query('Win32_PageFileUsage')
        $pfDesc = [System.Collections.Generic.List[string]]::new()
        foreach ($p in $pf) { $pfDesc.Add([string]$p.AllocatedBaseSize + ' MB allocated, ' + [string]$p.CurrentUsage + ' MB used, peak ' + [string]$p.PeakUsage + ' MB') }
        $this.Fact('Pagefile', $pfDesc.ToArray())
        if ($pf.Count -eq 0 -and $totalGb -gt 0 -and $totalGb -lt 8) {
            $this.Note('HW.PAGEFILE.NONE', [Severity]::Warn, 'No pagefile configured on a low-memory PC', 'Without a pagefile, installers can fail with out-of-memory errors.', 'Re-enable automatic pagefile management in System Properties > Advanced > Performance.')
        }

        # logical volumes
        $sysDrive = [EnvUtil]::Get('SystemDrive')
        foreach ($d in [CimUtil]::Query('Win32_LogicalDisk', '', 'DriveType=3')) {
            $size = [double]$d.Size
            $free = [double]$d.FreeSpace
            $tail = ''
            if ($d.Compressed) { $tail = ', COMPRESSED' }
            $this.Fact(('Volume ' + $d.DeviceID), ([Fmt]::Bytes($free) + ' free of ' + [Fmt]::Bytes($size) + ', ' + [string]$d.FileSystem + $tail))
            if ($d.Compressed) {
                $this.Note('HW.VOLUME.COMPRESSED', [Severity]::Warn, ('Volume ' + $d.DeviceID + ' uses NTFS compression'), 'Click-to-Run installs can fail or crawl on compressed volumes.', 'Clear "Compress this drive" in the drive properties (takes a while).')
            }
            if ($d.DeviceID -eq $sysDrive) {
                $freeGb = [Math]::Round($free / 1073741824.0, 1)
                if ($freeGb -lt 4) {
                    $this.Note('HW.DISK.LOW', [Severity]::Fail, ('System drive has only ' + $freeGb + ' GB free'), 'Office needs roughly 4 GB to install plus temporary space while it downloads.', 'Free at least 10 GB (Disk Cleanup, uninstall unused apps) before installing.', $true)
                }
                elseif ($freeGb -lt 10) {
                    $this.Note('HW.DISK.LOW', [Severity]::Warn, ('System drive has only ' + $freeGb + ' GB free'), 'Tight for a download-then-install flow.', 'Free more space, or point -WorkDir at another drive.')
                }
                else { $this.Pass('HW.DISK.SPACE', ('System drive free space is fine (' + $freeGb + ' GB)')) }
            }
        }
        $vol = [CimUtil]::First('Win32_Volume', '', ("DriveLetter='" + $sysDrive + "'"))
        if ($null -ne $vol) {
            $this.Fact('System volume dirty bit', [bool]$vol.DirtyBitSet)
            if ($vol.DirtyBitSet) {
                $this.Note('HW.VOLUME.DIRTY', [Severity]::Fail, 'System volume is flagged dirty', 'Windows believes the file system was not shut down cleanly; installers and updates can misbehave.', 'Run chkdsk /f on the system drive (it runs at next boot), then retry.')
            }
        }

        # physical disks
        $hasHdd = $false
        $hasSsd = $false
        foreach ($d in [CimUtil]::Query('MSFT_PhysicalDisk', 'root\Microsoft\Windows\Storage')) {
            $media = $this.MediaName([int]$d.MediaType)
            $health = $this.HealthName([int]$d.HealthStatus)
            if ($media -eq 'HDD') { $hasHdd = $true }
            if ($media -eq 'SSD') { $hasSsd = $true }
            $this.Text('Disk ' + [string]$d.DeviceId, ([string]$d.FriendlyName + ' | ' + $media + ' | ' + $this.BusName([int]$d.BusType) + ' | ' + [Fmt]::Bytes([double]$d.Size) + ' | health ' + $health))
            if ([int]$d.HealthStatus -ge 1 -and [int]$d.HealthStatus -le 2) {
                $this.Note('HW.DISK.HEALTH', [Severity]::Critical, ('Disk ' + [string]$d.DeviceId + ' reports health: ' + $health), 'Windows itself flags this drive. Freezes and installer hangs are expected.', 'Back up the data, then replace or repair the drive before installing anything.')
            }
        }
        if ($hasHdd -and -not $hasSsd) {
            $this.Note('HW.DISK.HDD', [Severity]::Warn, 'The PC runs from a mechanical hard disk', 'Office setup writes thousands of small files; on a slow HDD with little RAM it can take an hour or more and make Windows unresponsive.', 'Be patient, close all other programs, or move to an SSD.')
        }
        if ($c.IsAdmin) {
            foreach ($s in [CimUtil]::Query('MSStorageDriver_FailurePredictStatus', 'root\wmi')) {
                if ($s.PredictFailure) {
                    $this.Note('HW.DISK.SMART', [Severity]::Critical, 'A disk predicts imminent failure (SMART)', 'The drive firmware is warning of failure.', 'Back up immediately and replace the drive; software fixes cannot help.')
                }
            }
            $hot = 0.0
            foreach ($z in [CimUtil]::Query('MSAcpi_ThermalZoneTemperature', 'root\wmi')) {
                $t = ([double]$z.CurrentTemperature / 10.0) - 273.15
                if ($t -gt $hot) { $hot = $t }
            }
            if ($hot -gt 0) {
                $this.Fact('Hottest ACPI thermal zone (C)', [Math]::Round($hot, 0))
                if ($hot -ge 90) {
                    $this.Note('HW.TEMP.HIGH', [Severity]::Warn, ('Thermal zone reads ' + [Math]::Round($hot, 0) + ' C'), 'Overheating can slow the CPU and trigger sudden restarts.', 'Clean the fans/vents and re-check under load.')
                }
            }
        }
    }
}

class PerfCheck : DiagCheck {
    PerfCheck([Ctx]$ctx) {
        $this.Ctx = $ctx; $this.Name = 'perf'; $this.Title = 'Live load: CPU, disk, memory (6 s sample)'; $this.Category = 'Performance'
    }
    # Real memory pressure: almost all of the commit limit in use, or little memory left while Windows keeps
    # reading pages back from disk. Hard faults alone prove nothing: every program file read counts as one.
    static [bool] MemoryShort([double]$hardPerSec, [double]$availMb, [double]$totalMb, [double]$commitPct) {
        if ($commitPct -ge 90) { return $true }
        $floor = [Math]::Max(500.0, $totalMb * 0.08)
        return ($availMb -gt 0 -and $availMb -lt $floor -and $hardPerSec -gt 300)
    }

    [void] Run() {
        $cpu = [System.Collections.Generic.List[double]]::new()
        $disk = [System.Collections.Generic.List[double]]::new()
        $queue = [System.Collections.Generic.List[double]]::new()
        $hard = [System.Collections.Generic.List[double]]::new()
        $avail = [System.Collections.Generic.List[double]]::new()
        $commit = [System.Collections.Generic.List[double]]::new()
        for ($i = 0; $i -lt 6; $i++) {
            $p = [CimUtil]::First('Win32_PerfFormattedData_PerfOS_Processor', '', "Name='_Total'")
            if ($null -ne $p) { $cpu.Add([double]$p.PercentProcessorTime) }
            $d = [CimUtil]::First('Win32_PerfFormattedData_PerfDisk_PhysicalDisk', '', "Name='_Total'")
            if ($null -ne $d) { $disk.Add([double]$d.PercentDiskTime); $queue.Add([double]$d.CurrentDiskQueueLength) }
            $m = [CimUtil]::First('Win32_PerfFormattedData_PerfOS_Memory')
            if ($null -ne $m) {
                $hard.Add([double]$m.PagesInputPersec)
                $avail.Add([double]$m.AvailableMBytes)
                $commit.Add([double]$m.PercentCommittedBytesInUse)
            }
            Start-Sleep -Milliseconds 900
        }
        $avgCpu = $this.Avg($cpu)
        $avgDisk = $this.Avg($disk)
        $avgQueue = $this.Avg($queue)
        $avgHard = $this.Avg($hard)
        $avgAvail = $this.Avg($avail)
        $avgCommit = $this.Avg($commit)
        $totalMb = 0.0
        $os = [CimUtil]::First('Win32_OperatingSystem')
        if ($null -ne $os) { $totalMb = ([double]$os.TotalVisibleMemorySize) / 1024.0 }
        $this.Fact('CPU busy avg/max (%)', ([string][Math]::Round($avgCpu, 0) + ' / ' + [string]$this.Max($cpu)))
        $this.Fact('Disk busy avg/max (%)', ([string][Math]::Round($avgDisk, 0) + ' / ' + [string]$this.Max($disk)))
        $this.Fact('Disk queue length avg', [Math]::Round($avgQueue, 1))
        $this.Fact('Hard page faults avg (pages/s)', [Math]::Round($avgHard, 0))
        $this.Fact('Available memory avg (MB)', [Math]::Round($avgAvail, 0))
        $this.Fact('Committed memory in use avg (%)', [Math]::Round($avgCommit, 0))

        $top = [System.Collections.Generic.List[string]]::new()
        $procs = @(Get-Process -ErrorAction SilentlyContinue | Sort-Object -Property WorkingSet64 -Descending | Select-Object -First 8)
        foreach ($p in $procs) { $top.Add([string]$p.ProcessName + ' (' + [Fmt]::Bytes([double]$p.WorkingSet64) + ')') }
        $this.Fact('Top memory users', $top.ToArray())

        if ($avgCpu -gt 80) {
            $this.Note('PERF.CPU', [Severity]::Warn, ('CPU is saturated (' + [Math]::Round($avgCpu, 0) + '% average)'), 'Something is keeping the CPU busy (Windows Update, Defender scan, indexer, malware).', 'Wait for it to settle or identify the process in the top-users list.')
        }
        if ($avgDisk -gt 90 -and $avgQueue -gt 2) {
            $this.Note('PERF.DISK', [Severity]::Warn, ('Disk is saturated (' + [Math]::Round($avgDisk, 0) + '% busy, queue ' + [Math]::Round($avgQueue, 1) + ')'), 'A 100% busy disk is the classic cause of a "frozen" PC and of installers that seem stuck.', 'Let background work finish; check the disk health findings.')
        }
        $short = [PerfCheck]::MemoryShort($avgHard, $avgAvail, $totalMb, $avgCommit)
        $memWhy = 'Windows is short of memory right now, so it keeps moving data between memory and the disk. Installs become very slow.'
        $memFix = 'Close programs you do not need (a browser with many tabs uses the most), then try again. More memory (RAM) is the lasting fix.'
        if ($short -and $avgCommit -ge 90) {
            $this.Note('PERF.MEM', [Severity]::Warn, ('Memory is almost used up (' + [string][Math]::Round($avgCommit, 0) + '% of the limit in use)'), $memWhy, $memFix)
        }
        elseif ($short) {
            $this.Note('PERF.MEM', [Severity]::Warn, ('Memory is nearly full (' + [string][Math]::Round($avgAvail, 0) + ' MB free, ' + [string][Math]::Round($avgHard, 0) + ' pages read back from disk per second)'), $memWhy, $memFix)
        }
        if ($avgCpu -le 80 -and $avgDisk -le 90 -and (-not $short)) { $this.Pass('PERF.OK', 'No sustained CPU, disk or memory pressure during the sample') }
    }

    hidden [double] Avg([object]$list) {
        if ($list.Count -eq 0) { return 0.0 }
        $sum = 0.0
        foreach ($v in $list) { $sum += $v }
        return ($sum / $list.Count)
    }
    hidden [double] Max([object]$list) {
        $m = 0.0
        foreach ($v in $list) { if ($v -gt $m) { $m = $v } }
        return $m
    }
}

class PendingCheck : DiagCheck {
    PendingCheck([Ctx]$ctx) {
        $this.Ctx = $ctx; $this.Name = 'pending'; $this.Title = 'Pending reboot, Windows Installer and Windows Update activity'; $this.Category = 'InstallerState'; $this.Quick = $true
    }
    [void] Run() {
        $cbs = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\'
        $flags = [System.Collections.Generic.List[string]]::new()
        if ([RegUtil]::KeyExists('HKLM', '64', $cbs + 'RebootPending')) { $flags.Add('CBS RebootPending') }
        if ([RegUtil]::KeyExists('HKLM', '64', $cbs + 'RebootInProgress')) { $flags.Add('CBS RebootInProgress') }
        if ([RegUtil]::KeyExists('HKLM', '64', $cbs + 'PackagesPending')) { $flags.Add('CBS PackagesPending') }
        if ([RegUtil]::KeyExists('HKLM', '64', 'SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired')) { $flags.Add('Windows Update RebootRequired') }
        if ([RegUtil]::GetInt('HKLM', '64', 'SOFTWARE\Microsoft\Updates', 'UpdateExeVolatile', 0) -ne 0) { $flags.Add('UpdateExeVolatile') }
        $active = [RegUtil]::GetString('HKLM', '64', 'SYSTEM\CurrentControlSet\Control\ComputerName\ActiveComputerName', 'ComputerName')
        $configured = [RegUtil]::GetString('HKLM', '64', 'SYSTEM\CurrentControlSet\Control\ComputerName\ComputerName', 'ComputerName')
        if ($active -and $configured -and ($active -ine $configured)) { $flags.Add('Computer rename pending') }
        $this.Fact('Reboot-pending flags', $flags.ToArray())
        if ($flags.Count -gt 0) {
            $this.Note('PEND.REBOOT', [Severity]::Fail, 'Windows has a restart pending', ('Flags: ' + ($flags.ToArray() -join ', ') + '. Click-to-Run and Windows Installer refuse or mis-handle installs while a restart is pending.'), 'Restart the PC (a real restart, not Shut down + Fast Startup), then re-run.', $true)
        }
        else { $this.Pass('PEND.NONE', 'No pending-restart flags') }
        # On its own this key is often left behind and an install works with it set, so it never blocks.
        if ([RegUtil]::KeyExists('HKLM', '64', $cbs + 'SessionsPending')) {
            $this.Fact('CBS SessionsPending (weak signal, not blocking)', $true)
            if ($flags.Count -eq 0) {
                $this.Note('PEND.SESSIONS', [Severity]::Info, 'A servicing session is marked pending (weak signal)', 'This key alone is often left behind and does not stop an install.', 'If an install fails for no visible reason, restart once and retry.')
            }
        }

        $pfr = [RegUtil]::Get('HKLM', '64', 'SYSTEM\CurrentControlSet\Control\Session Manager', 'PendingFileRenameOperations')
        if ($null -ne $pfr) {
            $entries = @($pfr | Where-Object { $_ })
            $officeRelated = @($entries | Where-Object { ([string]$_) -match '(?i)office|clicktorun|microsoft shared' })
            $this.Fact('PendingFileRenameOperations entries', $entries.Count)
            if ($officeRelated.Count -gt 0) {
                $this.Note('PEND.FILERENAME', [Severity]::Fail, 'Office files are queued for rename/delete at next boot', 'A previous (un)install left file operations waiting for a restart.', 'Restart the PC before touching Office again.', $true)
            }
            elseif ($entries.Count -gt 0) {
                $this.Note('PEND.FILERENAME', [Severity]::Info, ([string]$entries.Count + ' file operations queued for next boot (none Office related)'), 'Usually harmless leftovers.', '')
            }
        }

        # Windows Installer busy? (Global\_MSIExecute exists only while an MSI transaction holds it)
        # Documented probe: open the mutex, try to take it without waiting. Timeout = an install holds it.
        $held = $false
        $mutex = $null
        try {
            $mutex = [System.Threading.Mutex]::OpenExisting('Global\_MSIExecute', [System.Security.AccessControl.MutexRights]::Synchronize)
            $got = $false
            try { $got = $mutex.WaitOne(0) }
            catch [System.Threading.AbandonedMutexException] { $got = $true }
            if ($got) { $mutex.ReleaseMutex() } else { $held = $true }
        }
        catch [System.Threading.WaitHandleCannotBeOpenedException] { }
        catch [System.UnauthorizedAccessException] { $held = $true }
        catch { }
        finally { if ($null -ne $mutex) { $mutex.Dispose() } }
        $this.Fact('Windows Installer busy (_MSIExecute held)', $held)
        if ($held) {
            $this.Note('PEND.MSIEXEC', [Severity]::Fail, 'Another Windows Installer transaction is running', 'This is exactly what produces the "another installation is already in progress" message.', 'Wait for it to finish; if nothing is installing, restart the PC.', $true)
        }

        $names = @('msiexec', 'TiWorker', 'TrustedInstaller', 'OfficeClickToRun', 'OfficeC2RClient', 'OfficeSetup', 'integratedoffice', 'AppVShNotify', 'MoUsoCoreWorker', 'UsoClient', 'wuauclt', 'setup')
        $rows = [System.Collections.Generic.List[string]]::new()
        $servicing = $false
        foreach ($p in @(Get-Process -Name $names -ErrorAction SilentlyContinue)) {
            $mins = -1.0
            $cpu = 0.0
            try { $mins = ([datetime]::Now - $p.StartTime).TotalMinutes } catch { }
            try { $cpu = $p.TotalProcessorTime.TotalSeconds } catch { }
            $rows.Add([string]$p.ProcessName + ' pid ' + [string]$p.Id + ', running ' + [string][Math]::Round($mins, 0) + ' min, cpu ' + [string][Math]::Round($cpu, 0) + ' s')
            if ($p.ProcessName -in @('TiWorker', 'TrustedInstaller')) { $servicing = $true }
        }
        $this.Fact('Installer / updater processes running', $rows.ToArray())
        if ($servicing) {
            $this.Note('PEND.SERVICING', [Severity]::Warn, 'Windows servicing (TiWorker/TrustedInstaller) is active right now', 'Windows is installing updates; this competes for disk and CPU and can make other installers appear to hang (a documented cause of Office installs stalling).', 'Let Windows Update finish and restart before installing Office.')
        }

        $msi = [System.IO.Path]::Combine([EnvUtil]::Get('SystemRoot'), 'System32\msiexec.exe')
        if ([System.IO.File]::Exists($msi)) { $this.Fact('msiexec version', [System.Diagnostics.FileVersionInfo]::GetVersionInfo($msi).FileVersion) }
        $hot = [CimUtil]::Query('Win32_QuickFixEngineering')
        $latest = [datetime]::MinValue
        foreach ($q in $hot) { try { if ($q.InstalledOn -and ([datetime]$q.InstalledOn) -gt $latest) { $latest = [datetime]$q.InstalledOn } } catch { } }
        $this.Fact('Installed hotfixes (count)', $hot.Count)
        if ($latest -gt [datetime]::MinValue) { $this.Fact('Most recent hotfix installed', $latest.ToString('yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)) }
    }
}

class ServicesCheck : DiagCheck {
    ServicesCheck([Ctx]$ctx) {
        $this.Ctx = $ctx; $this.Name = 'services'; $this.Title = 'Services Office and Windows Installer depend on'; $this.Category = 'Services'; $this.Quick = $true
    }
    [void] Run() {
        $all = [CimUtil]::Query('Win32_Service')
        $map = @{}
        foreach ($s in $all) { $map[([string]$s.Name).ToLower()] = $s }
        $this.Fact('Services enumerated', $all.Count)
        if ($all.Count -eq 0) {
            $this.Note('SVC.WMI', [Severity]::Fail, 'WMI/CIM returned no services', ('The WMI repository may be damaged. ' + [CimUtil]::LastError), 'Repair WMI (winmgmt /verifyrepository, winmgmt /salvagerepository).')
            return
        }
        $watch = @('msiserver', 'ClickToRunSvc', 'TrustedInstaller', 'wuauserv', 'bits', 'cryptsvc', 'Winmgmt', 'RpcSs', 'DcomLaunch', 'Schedule', 'EventLog', 'WinDefend', 'mpssvc', 'SecurityHealthService')
        foreach ($n in $watch) {
            $svc = $map[$n.ToLower()]
            if ($null -eq $svc) { $this.Fact($n, 'not present'); continue }
            $this.Fact($n, ([string]$svc.State + ' / start: ' + [string]$svc.StartMode))
        }
        $msi = $map['msiserver']
        if ($null -eq $msi) {
            $this.Note('SVC.MSI.MISSING', [Severity]::Critical, 'Windows Installer service is missing', 'MSI-based installers (including Office components) cannot run.', 'Repair Windows (DISM /Online /Cleanup-Image /RestoreHealth, sfc /scannow) or re-register msiexec.', $true)
        }
        elseif ([string]$msi.StartMode -eq 'Disabled') {
            $this.Note('SVC.MSI.DISABLED', [Severity]::Critical, 'Windows Installer service is disabled', 'Office setup needs it.', 'Set the "Windows Installer" service start type to Manual.', $true)
        }
        else { $this.Pass('SVC.MSI.OK', 'Windows Installer service is available') }
        $crypt = $map['cryptsvc']
        if ($null -ne $crypt -and [string]$crypt.StartMode -eq 'Disabled') {
            $this.Note('SVC.CRYPT.DISABLED', [Severity]::Fail, 'Cryptographic Services is disabled', 'Signature verification of the downloaded Office files will fail.', 'Set Cryptographic Services to Automatic.', $true)
        }
        $c2r = $map['clicktorunsvc']
        if ($null -ne $c2r -and [string]$c2r.StartMode -eq 'Disabled') {
            $this.Note('OFFICE.C2R.SVC', [Severity]::Fail, 'Click-to-Run service is disabled', 'Uninstalling or repairing an existing Click-to-Run Office from Settings does nothing when this service cannot start - the symptom you described.', 'Run -Mode Clean (it re-enables or removes the service as part of the removal).')
        }
        $wmi = $map['winmgmt']
        if ($null -ne $wmi -and [string]$wmi.StartMode -eq 'Disabled') {
            $this.Note('SVC.WMI.DISABLED', [Severity]::Warn, 'WMI service is disabled', 'Many diagnostics (including this one) depend on it.', 'Set Windows Management Instrumentation to Automatic.')
        }
        $sched = $map['schedule']
        if ($null -ne $sched -and [string]$sched.StartMode -eq 'Disabled') {
            $this.Note('SVC.SCHEDULE', [Severity]::Warn, 'Task Scheduler is disabled', 'Office registers update tasks with it.', 'Set Task Scheduler to Automatic.')
        }
    }
}

class SecurityCheck : DiagCheck {
    SecurityCheck([Ctx]$ctx) {
        $this.Ctx = $ctx; $this.Name = 'security'; $this.Title = 'Security software and install policies'; $this.Category = 'Security'; $this.Quick = $true
    }
    [void] Run() {
        $products = [SecurityScan]::new($this.Ctx).Run()
        $rows = [System.Collections.Generic.List[string]]::new()
        $anyActive = $false
        foreach ($p in $products) {
            $rows.Add($p.Describe())
            if ($p.Active -or $p.Running) { $anyActive = $true }
        }
        $this.Fact('Security software found', $rows.ToArray())

        foreach ($p in $products) {
            if ($p.Microsoft) { continue }
            if ($p.Unwanted -and $p.Running) {
                $this.Note('SEC.AV.UNWANTED', [Severity]::Fail, ($p.Name + ' is installed and will most likely block the install'), ($p.Name + ' is running. ' + $p.Note), ('Uninstall ' + $p.Name + ' with its own uninstaller (not just Task Manager), restart Windows, then try again.'), $true)
                continue
            }
            if ($p.Running -and $p.SelfProtected) {
                $this.Note('SEC.AV.SELFPROTECT', [Severity]::Warn, ($p.Name + ' cannot be stopped, even as administrator'), 'The program protects itself from being switched off. If the install stops with error 32 (sharing violation) or hangs while files are copied, it is the first suspect.', 'Pause it from its own settings, or uninstall it with its own uninstaller if you do not need it. If your employer manages it, ask IT.')
            }
            if ($p.Running -and -not $p.Registered -and -not $p.Generic) {
                $this.Note('SEC.AV.UNREGISTERED', [Severity]::Warn, ($p.Name + ' is running but Windows does not list it as an antivirus'), 'Windows Security Center only shows security software that registers itself, so tools that rely on it report "no antivirus" while this program still scans and locks files.', 'Treat it as active security software: pause or remove it before installing.')
            }
            elseif ($p.Running -and $p.Generic) {
                $this.Note('SEC.AV.UNREGISTERED', [Severity]::Info, ('A service that looks like security software is running: ' + $p.Name), 'It is not in the built-in list, so nothing is known about it.', 'If the install gets stuck, pause or remove it first.')
            }
            elseif ($p.Running -and $p.Registered -and $p.Active) {
                $this.Note('SEC.AV.THIRDPARTY', [Severity]::Warn, ('Third-party security software is active: ' + $p.Name), 'Security suites and some "cleaner" tools are a documented cause of Click-to-Run failures such as 30015-25, and can scan every file the installer writes.', 'Pause real-time protection during the install (or exclude the work folder and the Office folders), then turn it back on.')
            }
        }
        if (-not $anyActive) {
            $this.Note('SEC.AV.NONE', [Severity]::Info, 'No active antivirus was found', 'Either none is installed, it is switched off, or it does not register with Windows. This does not stop an install, but the PC is not protected.', '')
        }
        if (Get-Command -Name Get-MpComputerStatus -ErrorAction SilentlyContinue) {
            try {
                $mp = Get-MpComputerStatus -ErrorAction Stop
                $this.Fact('Defender service enabled', [bool]$mp.AMServiceEnabled)
                $this.Fact('Defender real-time protection', [bool]$mp.RealTimeProtectionEnabled)
                $this.Fact('Defender signature age (days)', [int]$mp.AntivirusSignatureAge)
                $this.Fact('Defender tamper protection', [bool]$mp.IsTamperProtected)
            }
            catch { $this.Fact('Defender status', 'unavailable: ' + $_.Exception.Message) }
        }

        $pol = 'SOFTWARE\Policies\Microsoft\Windows\Installer'
        $dm = [RegUtil]::GetInt('HKLM', '64', $pol, 'DisableMSI', 0)
        $this.Fact('Policy DisableMSI (0 never, 1 managed only, 2 always)', $dm)
        $this.Fact('Policy DisableUserInstalls', [RegUtil]::GetInt('HKLM', '64', $pol, 'DisableUserInstalls', 0))
        $this.Fact('Policy AlwaysInstallElevated', [RegUtil]::GetInt('HKLM', '64', $pol, 'AlwaysInstallElevated', 0))
        if ($dm -ge 1) {
            $this.Note('SEC.POLICY.DISABLEMSI', [Severity]::Critical, 'Windows Installer is restricted by policy', 'A policy (DisableMSI) blocks installs; Office components cannot register.', 'Remove or relax the policy (local policy editor / registry) and restart.', $true)
        }
        $srp = [RegUtil]::SubKeyNames('HKLM', '64', 'SOFTWARE\Policies\Microsoft\Windows\SrpV2')
        $safer = [RegUtil]::KeyExists('HKLM', '64', 'SOFTWARE\Policies\Microsoft\Windows\Safer\CodeIdentifiers')
        $this.Fact('AppLocker rule collections', $srp.Count)
        $this.Fact('Software Restriction Policies present', $safer)
        if ($srp.Count -gt 0 -or $safer) {
            $this.Note('SEC.APPLOCKER', [Severity]::Info, 'Application control policy (AppLocker / SRP) is configured', 'It can block setup.exe or Office executables depending on the rules.', 'If installers are blocked, review the policy.')
        }
    }
}

class PowerCheck : DiagCheck {
    PowerCheck([Ctx]$ctx) {
        $this.Ctx = $ctx; $this.Name = 'power'; $this.Title = 'Power: battery'; $this.Category = 'Hardware'; $this.Quick = $true
    }
    [void] Run() {
        $bat = [CimUtil]::Query('Win32_Battery')
        if ($bat.Count -eq 0) {
            $this.Fact('Battery', 'none reported (desktop PC)')
            return
        }
        $b = $bat[0]
        $pct = 100
        try { $pct = [int]$b.EstimatedChargeRemaining } catch { }
        $status = 0
        try { $status = [int]$b.BatteryStatus } catch { }
        $onBattery = ($status -eq 1 -or $status -eq 4 -or $status -eq 5)
        $this.Fact('Battery charge (%)', $pct)
        $this.Fact('Running on battery', $onBattery)
        if ($onBattery -and $pct -lt 25) {
            $this.Note('HW.POWER.BATTERY', [Severity]::Fail, ('On battery with only ' + [string]$pct + '% left'), 'Office installs take a long time. If the battery runs out in the middle, Office can be left half-installed.', 'Plug in the charger before you start.', $true)
        }
        elseif ($onBattery -and $pct -lt 60) {
            $this.Note('HW.POWER.BATTERY', [Severity]::Warn, ('On battery at ' + [string]$pct + '%'), 'The install can take an hour or more. A battery that runs out half-way can leave Office half-installed.', 'Plug in the charger and keep the lid open.')
        }
        elseif ($onBattery) {
            $this.Note('HW.POWER.BATTERY', [Severity]::Info, 'Running on battery', 'Keep the charger connected during the install.', '')
        }
    }
}

class DiskSpeedCheck : DiagCheck {
    DiskSpeedCheck([Ctx]$ctx) {
        $this.Ctx = $ctx; $this.Name = 'diskspeed'; $this.Title = 'Disk write speed (short test)'; $this.Category = 'Hardware'; $this.Quick = $false
    }
    [void] Run() {
        $dir = $this.Ctx.WorkDir
        if ([string]::IsNullOrEmpty($dir) -or $this.Ctx.WorkProblem -or -not [System.IO.Directory]::Exists($dir)) { $dir = [System.IO.Path]::GetTempPath() }
        $mbps = [DiskSpeed]::Measure($dir, 32)
        if ($mbps -lt 0) {
            $this.Fact('Disk write speed', 'could not be measured')
            return
        }
        $this.Fact('Disk write speed (MB/s, 32 MB test)', $mbps)
        if ($mbps -lt 5) {
            $this.Note('HW.DISK.SPEED', [Severity]::Fail, ('The drive is extremely slow (' + [string]$mbps + ' MB/s)'), 'A healthy drive writes 50 MB/s or more. Office writes several gigabytes, so setup can look stuck for hours. A drive this slow is often failing.', 'Check the drive health (SMART) in this report and back up important files. Consider replacing the drive or choosing a work folder on a faster drive.')
        }
        elseif ($mbps -lt 20) {
            $this.Note('HW.DISK.SPEED', [Severity]::Warn, ('The drive is slow (' + [string]$mbps + ' MB/s)'), 'The install will take much longer than usual.', 'Close other programs, and be patient.')
        }
    }
}

# Lines of the Windows hosts file that point Microsoft names somewhere else. Privacy "blocker" tools add
# them. Only the names Office setup, sign-in and Windows repair need are a problem; blocked telemetry is not,
# so the repair leaves those lines alone.
class HostsFile {
    static [string] Path() {
        return [EnvUtil]::Join([EnvUtil]::Join([EnvUtil]::Get('SystemRoot'), 'System32\drivers\etc'), 'hosts')
    }

    static [bool] Needed([string]$name) {
        $n = ([string]$name).Trim().TrimEnd([char]'.').ToLowerInvariant()
        if ($n -match '(^|\.)officecdn\.microsoft\.com(\.edgesuite\.net)?$') { return $true }
        if ($n -match '(^|\.)officeapps\.live\.com$') { return $true }
        if ($n -match '(^|\.)(config\.office\.com|office\.com|officeclient\.microsoft\.com|officeredir\.microsoft\.com)$') { return $true }
        if ($n -match '^(go\.microsoft\.com|download\.microsoft\.com|aka\.ms)$') { return $true }
        if ($n -match '(^|\.)(login\.microsoftonline\.com|login\.live\.com|account\.live\.com)$') { return $true }
        if ($n -match '(^|\.)(windowsupdate\.com|update\.microsoft\.com|delivery\.mp\.microsoft\.com)$') { return $true }
        return $false
    }

    # The address and the names of a line; empty when the line is blank or a comment.
    static [string[]] Tokens([string]$line) {
        $t = ([string]$line).Trim()
        if ($t.Length -eq 0 -or $t.StartsWith('#')) { return [string[]]@() }
        $hash = $t.IndexOf('#')
        if ($hash -ge 0) { $t = $t.Substring(0, $hash).Trim() }
        return [string[]]$t.Split([char[]]@(' ', [char]9), [System.StringSplitOptions]::RemoveEmptyEntries)
    }

    static [bool] IsNullAddress([string]$address) {
        return [bool]($address -match '^(0\.0\.0\.0|127\.\d+\.\d+\.\d+|::1|::)$')
    }

    # 'office' (blocks a name Office needs), 'block' (blocks another Microsoft name), 'map' (sends a Microsoft
    # name to another address) or '' for every other line.
    static [string] Kind([string]$line) {
        $tokens = [HostsFile]::Tokens($line)
        if ($tokens.Length -lt 2) { return '' }
        $names = $tokens[1..($tokens.Length - 1)]
        if ((($names -join ' ')) -notmatch '(?i)microsoft|office|live\.com|windowsupdate|msedge|azureedge|msft|msocdn|sharepoint|onedrive|akamai|aka\.ms') { return '' }
        if (-not [HostsFile]::IsNullAddress($tokens[0])) { return 'map' }
        foreach ($n in $names) { if ([HostsFile]::Needed($n)) { return 'office' } }
        return 'block'
    }

    static [string] Names([string]$line) {
        $tokens = [HostsFile]::Tokens($line)
        if ($tokens.Length -lt 2) { return '' }
        return ($tokens[1..($tokens.Length - 1)] -join ' ')
    }

    # The file with every line that blocks a name Office needs turned into a comment. Other names on the same
    # line stay blocked on a new line of their own, so a privacy choice is kept.
    static [string[]] Unblock([string[]]$lines, [string]$note) {
        $out = [System.Collections.Generic.List[string]]::new()
        foreach ($l in $lines) {
            if ([HostsFile]::Kind($l) -ne 'office') { $out.Add($l); continue }
            $tokens = [HostsFile]::Tokens($l)
            $keep = [System.Collections.Generic.List[string]]::new()
            foreach ($n in $tokens[1..($tokens.Length - 1)]) { if (-not [HostsFile]::Needed($n)) { $keep.Add($n) } }
            $out.Add('# ' + $note + ': ' + $l.Trim())
            if ($keep.Count -gt 0) { $out.Add($tokens[0] + ' ' + ($keep.ToArray() -join ' ')) }
        }
        return $out.ToArray()
    }
}

class NetCheck : DiagCheck {
    NetCheck([Ctx]$ctx) {
        $this.Ctx = $ctx; $this.Name = 'net'; $this.Title = 'Network, proxy, TLS and clock'; $this.Category = 'Network'; $this.Quick = $true
    }

    # First host:port inside a proxy string such as "host:8080" or "http=host:80;https=host:443".
    hidden [hashtable] ParseProxy([string]$text) {
        $r = @{ HostName = ''; Port = 0 }
        if (-not [string]::IsNullOrEmpty($text)) {
            $m = [regex]::Match($text, '(?i)(?:^|[;=\s])(?:https?=)?([a-z0-9][a-z0-9\.\-_]*):(\d{1,5})')
            if ($m.Success) { $r.HostName = $m.Groups[1].Value; $r.Port = [int]$m.Groups[2].Value }
        }
        return $r
    }

    hidden [string] Summarize([hashtable]$tcp, [hashtable]$http) {
        if (-not $tcp.Resolved) { return ('DNS failed: ' + [Fmt]::Trunc([string]$tcp.Error, 80)) }
        if (-not $tcp.Connected) { return ('DNS ok, TCP 443 failed: ' + [Fmt]::Trunc([string]$tcp.Error, 80)) }
        $s = 'DNS ok, TCP ok (' + [string]$tcp.Ms + ' ms)'
        if ($http.Answered) {
            $s = $s + ', HTTPS answered ' + [string]$http.Status
            if ($http.ViaProxy) { $s = $s + ' via proxy' }
        }
        else { $s = $s + ', HTTPS failed: ' + [Fmt]::Trunc([string]$http.Error, 90) }
        return $s
    }

    hidden [double] SkewMinutes([string]$dateHeader) { return [NetUtil]::SkewMinutes($dateHeader) }

    [void] Run() {
        $ie = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Internet Settings'

        # connected adapters (names only, never addresses)
        $up = [System.Collections.Generic.List[string]]::new()
        $vpn = [System.Collections.Generic.List[string]]::new()
        foreach ($a in [CimUtil]::Query('Win32_NetworkAdapter', '', 'NetConnectionStatus=2')) {
            $n = [string]$a.Name
            $up.Add($n)
            if ($n -match '(?i)\bvpn\b|tap-windows|wintun|wireguard|openvpn|anyconnect|fortinet|globalprotect|pulse secure|nordlynx|nordvpn|protonvpn|expressvpn|zerotier|tailscale|hamachi|sophos ssl|check point') { $vpn.Add($n) }
        }
        $this.Text('Connected adapters', $up.ToArray())
        if ($up.Count -eq 0) {
            $this.Note('NET.NOLINK', [Severity]::Warn, 'Windows lists no connected network adapter', 'Either the PC is offline or the adapter query failed; the reachability probes below decide which.', 'Connect to Wi-Fi or a cable.')
        }
        if ($vpn.Count -gt 0) {
            $this.Note('NET.VPN', [Severity]::Warn, ('VPN or tunnel adapter is connected: ' + ($vpn.ToArray() -join ', ')), 'VPN and split-tunnel clients can reroute or block the Office CDN and are a known trigger of Click-to-Run stalls.', 'Disconnect the VPN while installing.')
        }

        # reachability of the hosts Office setup really uses
        $targets = @(
            @('officecdn.microsoft.com', 'cdn'),
            @('c2rsetup.officeapps.live.com', 'aux'),
            @('go.microsoft.com', 'aux'),
            @('download.microsoft.com', 'aux')
        )
        $okCount = 0
        $skew = [double]::NaN
        foreach ($t in $targets) {
            $h = [string]$t[0]
            $isCdn = ([string]$t[1] -eq 'cdn')
            $tcp = [NetUtil]::TcpProbe($h, 443, 6000)
            $http = @{ Answered = $false; Status = 0; Ms = -1; Date = ''; Error = ''; ViaProxy = $false }
            if ($tcp.Connected) { $http = [NetUtil]::HttpProbe(('https://' + $h + '/'), 8000) }
            $this.Fact(('Reach ' + $h), $this.Summarize($tcp, $http))
            if ($tcp.Connected -and $http.Answered) {
                $okCount++
                if ([double]::IsNaN($skew) -and $http.Date) { $skew = $this.SkewMinutes([string]$http.Date) }
            }
            elseif (-not $tcp.Resolved) {
                $this.Note('NET.DNS', [Severity]::Fail, ('Cannot resolve ' + $h), [Fmt]::Trunc([string]$tcp.Error, 120), 'Check DNS (try 1.1.1.1 or 8.8.8.8), the hosts file and VPN software.', $isCdn)
            }
            elseif (-not $tcp.Connected) {
                $this.Note('NET.TCP', [Severity]::Fail, ('Cannot open a connection to ' + $h + ':443'), [Fmt]::Trunc([string]$tcp.Error, 120), 'A firewall, proxy or filter is blocking HTTPS to Microsoft.', $isCdn)
            }
            else {
                $this.Note('NET.TLS', [Severity]::Fail, ('Connected to ' + $h + ' but the HTTPS request failed'), [Fmt]::Trunc([string]$http.Error, 140), 'Usually TLS inspection, a broken proxy or a wrong system clock.', $isCdn)
            }
        }
        if ($okCount -eq 0) {
            $this.Note('NET.NOINTERNET', [Severity]::Fail, 'No Microsoft download host is reachable over HTTPS', 'Setup has nothing to download from.', 'Fix the connection first (see the findings above).', $true)
        }
        elseif ($okCount -eq $targets.Count) { $this.Pass('NET.OK', 'All Microsoft download hosts are reachable over HTTPS') }

        # clock (taken from the HTTP Date header of the first answered probe)
        if (-not [double]::IsNaN($skew)) {
            $this.Fact('Clock difference vs. Microsoft servers (minutes)', [Math]::Round($skew, 1))
            $abs = [Math]::Abs($skew)
            if ($abs -gt 1440) {
                $this.Note('NET.CLOCK', [Severity]::Fail, 'The system clock is more than a day off', 'Certificates and signatures are validated against the clock; setup fails with secure-channel / certificate errors.', 'Set the correct date, time and time zone (Settings > Time & language), then re-run.', $true)
            }
            elseif ($abs -gt 5) {
                $this.Note('NET.CLOCK', [Severity]::Warn, ('The system clock is off by about ' + [Math]::Round($abs, 0) + ' minutes'), 'Small drifts are usually tolerated, large ones break TLS validation.', 'Sync the clock (Settings > Time & language > Sync now).')
            }
            else { $this.Pass('NET.CLOCK.OK', 'System clock agrees with Microsoft servers') }
        }

        # proxies
        $userOn = ([RegUtil]::GetInt('HKCU', '64', $ie, 'ProxyEnable', 0) -eq 1)
        $userProxy = $this.ParseProxy([RegUtil]::GetString('HKCU', '64', $ie, 'ProxyServer'))
        $pac = ([RegUtil]::GetString('HKCU', '64', $ie, 'AutoConfigURL').Length -gt 0)
        $this.Fact('Browser (WinINET) proxy enabled for this user', $userOn)
        if ($userOn -and $userProxy.Port -gt 0) { $this.Fact('Browser proxy port', $userProxy.Port) }
        $this.Fact('Proxy auto-config (PAC) script configured', $pac)

        $blob = [RegUtil]::Get('HKLM', '64', ($ie + '\Connections'), 'WinHttpSettings')
        $winhttp = 'direct'
        $whProxy = @{ HostName = ''; Port = 0 }
        $whExplicit = $false
        if ($blob -is [byte[]] -and $blob.Length -gt 12) {
            $fl = [int]$blob[8]
            $parts = [System.Collections.Generic.List[string]]::new()
            if (($fl -band 2) -ne 0) { $parts.Add('proxy server'); $whExplicit = $true }
            if (($fl -band 4) -ne 0) { $parts.Add('PAC script') }
            if (($fl -band 8) -ne 0) { $parts.Add('auto-detect') }
            if ($parts.Count -gt 0) { $winhttp = ($parts.ToArray() -join ' + ') }
            if ($whExplicit) {
                $len = [BitConverter]::ToInt32($blob, 12)
                if ($len -gt 0 -and $blob.Length -ge (16 + $len)) {
                    $whProxy = $this.ParseProxy([System.Text.Encoding]::ASCII.GetString($blob, 16, $len))
                }
            }
        }
        $this.Fact('System (WinHTTP) proxy - what the Click-to-Run service, which runs as SYSTEM, can use', $winhttp)
        if ($whExplicit -and $whProxy.Port -gt 0) {
            $this.Fact('System proxy port', $whProxy.Port)
            $pt = [NetUtil]::TcpProbe([string]$whProxy.HostName, [int]$whProxy.Port, 4000)
            $this.Fact('System proxy reachable', [bool]$pt.Connected)
            if (-not $pt.Connected) {
                $this.Note('NET.PROXY.DEAD', [Severity]::Fail, 'A system-wide proxy is configured but not reachable', 'If the Click-to-Run service is forced through a dead proxy, downloads stall or fail (the classic hang at about 10%).', 'If this PC is not on that network, clear it: netsh winhttp reset proxy')
            }
            else {
                $this.Note('NET.PROXY.WINHTTP', [Severity]::Info, 'A system-wide proxy is configured and reachable', 'Setup will go through it. If the proxy needs a login, downloads can fail with 407.', '')
            }
        }
        elseif ($userOn -and -not $whExplicit) {
            $this.Note('NET.PROXY.MISMATCH', [Severity]::Info, 'A browser proxy is set but the system (WinHTTP) setting is direct', 'The browser and the Click-to-Run service may take different routes.', 'If downloads fail only in setup, run: netsh winhttp import proxy source=ie')
        }
        $envProxies = [System.Collections.Generic.List[string]]::new()
        foreach ($n in @('HTTP_PROXY', 'HTTPS_PROXY', 'ALL_PROXY')) { if ([EnvUtil]::Get($n).Length -gt 0) { $envProxies.Add($n) } }
        $this.Fact('Proxy environment variables set', $envProxies.ToArray())

        # hosts file: privacy "blockers" often null-route Microsoft domains
        $hostsPath = [HostsFile]::Path()
        $needed = [System.Collections.Generic.List[string]]::new()
        $blocked = [System.Collections.Generic.List[string]]::new()
        $mapped = [System.Collections.Generic.List[string]]::new()
        if ([System.IO.File]::Exists($hostsPath)) {
            foreach ($line in [System.IO.File]::ReadAllLines($hostsPath)) {
                switch ([HostsFile]::Kind($line)) {
                    'office' { $needed.Add([HostsFile]::Names($line)) }
                    'block' { $blocked.Add([HostsFile]::Names($line)) }
                    'map' { $mapped.Add([HostsFile]::Names($line)) }
                }
            }
        }
        $this.Fact('hosts-file entries that null-route names Office needs', $needed.Count)
        $this.Fact('hosts-file entries that null-route other Microsoft names', $blocked.Count)
        $this.Fact('hosts-file entries that redirect Microsoft/Office names', $mapped.Count)
        if ($needed.Count -gt 0 -or $blocked.Count -gt 0) {
            $shown = [System.Collections.Generic.List[string]]::new()
            foreach ($b in $needed) { if ($shown.Count -lt 15) { $shown.Add('blocked, needed by Office: ' + $b) } }
            foreach ($b in $blocked) { if ($shown.Count -lt 15) { $shown.Add('blocked: ' + $b) } }
            $this.Ctx.Report.AddExcerpt('hosts file (Microsoft-related entries, addresses removed)', $shown.ToArray())
        }
        if ($needed.Count -gt 0) {
            $this.Note('NET.HOSTS.BLOCK', [Severity]::Fail, ([string]$needed.Count + ' hosts-file entries block servers Office needs'), 'Privacy or "blocker" tools write these lines. They stop Office from downloading its files, signing in, or Windows from getting repair files.', 'Let OfficeRescue turn those lines off (it keeps a copy of the file and leaves your other blocks alone), or remove them from the hosts file yourself.')
        }
        elseif ($mapped.Count -gt 0) {
            $this.Note('NET.HOSTS.MAP', [Severity]::Warn, ([string]$mapped.Count + ' hosts-file entries redirect Microsoft/Office names'), 'Unexpected redirects can send downloads to the wrong server.', 'Review the hosts file.')
        }
        if ($blocked.Count -gt 0) {
            $this.Note('NET.HOSTS.PRIVACY', [Severity]::Info, ([string]$blocked.Count + ' hosts-file entries block other Microsoft services (usually telemetry)'), 'A privacy tool added them. They do not affect installing or repairing Office.', '')
        }

        # TLS 1.2 must not be switched off for the client side
        $tls = 'SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.2\Client'
        $tlsEnabled = [RegUtil]::GetInt('HKLM', '64', $tls, 'Enabled', -99)
        $this.Fact('TLS 1.2 client Enabled value (-99 = not set)', $tlsEnabled)
        if ($tlsEnabled -eq 0) {
            $this.Note('NET.TLS12', [Severity]::Fail, 'TLS 1.2 is disabled for client connections', 'Microsoft download servers require TLS 1.2 or newer, so every download fails.', 'Remove the SCHANNEL override (or set Enabled to 1), then restart.', $true)
        }
    }
}

class TempCheck : DiagCheck {
    TempCheck([Ctx]$ctx) {
        $this.Ctx = $ctx; $this.Name = 'temp'; $this.Title = 'Temp folder, long paths and file-system basics'; $this.Category = 'Filesystem'; $this.Quick = $true
    }
    [void] Run() {
        $tmp = [EnvUtil]::Get('TEMP')
        $exists = [System.IO.Directory]::Exists($tmp)
        $writable = $false
        if ($exists) { $writable = ([FsUtil]::FirstWritable([string[]]@($tmp)).Length -gt 0) }
        $this.Fact('TEMP folder exists', $exists)
        $this.Fact('TEMP folder writable', $writable)
        $this.Fact('TEMP path length', $tmp.Length)
        if (-not $writable) {
            $this.Note('FS.TEMP', [Severity]::Fail, 'The TEMP folder is missing or not writable', 'Setup extracts and logs into TEMP and cannot continue without it.', 'Recreate the folder or fix its permissions (also check TEMP/TMP environment variables).', $true)
        }
        else { $this.Pass('FS.TEMP.OK', 'TEMP folder is writable') }
        if ($tmp -cmatch '[^\u0000-\u007F]') {
            $this.Note('FS.TEMP.NONASCII', [Severity]::Warn, 'The TEMP path contains non-ASCII characters', 'Some installers mishandle such paths (the profile folder name is the usual source).', 'Point -WorkDir at a plain ASCII folder such as C:\OfficeRescue.')
        }
        try {
            $root = [System.IO.Path]::GetPathRoot($tmp)
            if ($root -and $root.Length -ge 2 -and $root[1] -eq [char]':') {
                $di = [System.IO.DriveInfo]::new($root)
                $this.Fact('TEMP drive free', [Fmt]::Bytes([double]$di.AvailableFreeSpace))
                if ($di.AvailableFreeSpace -lt 2147483648) {
                    $this.Note('FS.TEMP.SPACE', [Severity]::Warn, 'Less than 2 GB free on the drive holding TEMP', 'Setup unpacks its engine and logs there.', 'Free space or move TEMP.')
                }
            }
        }
        catch { }
        $this.Fact('Win32 long paths enabled', ([RegUtil]::GetInt('HKLM', '64', 'SYSTEM\CurrentControlSet\Control\FileSystem', 'LongPathsEnabled', 0) -eq 1))
        $sysTemp = [EnvUtil]::Join([EnvUtil]::Get('SystemRoot'), 'Temp')
        $this.Fact('Windows\Temp exists', [System.IO.Directory]::Exists($sysTemp))
        # what "Free up disk space" would free; only for a full check, it reads a few folders for some seconds
        if ($this.Ctx.Mode -eq 'Diagnose' -and $this.Ctx.IsAdmin) {
            $this.Ctx.Freeable = [TempSweep]::Freeable()
            $this.Fact('Temporary files OfficeRescue can clear', [Fmt]::Bytes([double]$this.Ctx.Freeable))
            if (-not $this.Ctx.Report.Has('ENV.OTHERUSER')) {
                $this.Ctx.Recycle = [TempSweep]::RecycleBytes()
                if ($this.Ctx.Recycle -ge 0) { $this.Fact('Recycle Bin', [Fmt]::Bytes([double]$this.Ctx.Recycle)) }
            }
        }
    }
}

class OfficeCheck : DiagCheck {
    [OfficeState] $State

    OfficeCheck([Ctx]$ctx, [OfficeState]$state) {
        $this.Ctx = $ctx; $this.State = $state
        $this.Name = 'office'; $this.Title = 'Installed Office, leftovers and Click-to-Run health'; $this.Category = 'Office'; $this.Quick = $true
    }

    hidden [string] ChannelName([string]$url) {
        if ([string]::IsNullOrEmpty($url)) { return '' }
        $map = @{
            '492350f6-3a01-4f97-b9c0-c7c6ddf67d60' = 'Current Channel'
            '55336b82-a18d-4dd6-b5f6-9e5095c314a6' = 'Monthly Enterprise Channel'
            '7ffbc6bf-bc32-4f92-8982-f9dd17fd3114' = 'Semi-Annual Enterprise Channel'
            'f2e724c1-748f-4b47-8fb8-8e0d210e9208' = 'Office 2019 volume (PerpetualVL2019)'
            '5030841d-c919-4594-8d2d-84ae4f96e58e' = 'Office 2021 volume (PerpetualVL2021)'
            '7983bac0-e531-40cf-be00-fd24fe66619c' = 'Office 2024 volume (PerpetualVL2024)'
        }
        $low = $url.ToLower()
        foreach ($k in $map.Keys) { if ($low.Contains($k)) { return [string]$map[$k] } }
        return 'other / unrecognised channel'
    }

    # True when the value is a local drive path (we never probe UNC paths: SMB timeouts can hang for minutes).
    hidden [bool] IsLocalPath([string]$p) {
        if ([string]::IsNullOrEmpty($p)) { return $false }
        return [bool]($p -match '^[A-Za-z]:\\')
    }

    [void] Run() {
        $s = $this.State
        $s.Refresh()
        $svcText = 'not registered'
        if ($s.SvcExists) { $svcText = $s.SvcState + ' / start: ' + $s.SvcStart }
        $this.Fact('Probe warnings', $s.Errors.ToArray())
        $this.Fact('Any Office trace found', $s.HasOffice())
        $this.Fact('Office apps on disk', ($s.Apps.Keys | ForEach-Object { [string]$_ + ' ' + [string]$s.Apps[$_].Version }))
        $this.Fact('Click-to-Run registry key present', $s.C2RPresent)
        $this.Fact('Click-to-Run products registered', $s.C2RProducts)
        $this.Fact('Click-to-Run version', $s.C2RVersion)
        $this.Fact('Click-to-Run platform', $s.C2RPlatform)
        $this.Fact('Click-to-Run language', $s.C2RCulture)
        $this.Fact('Update channel', $this.ChannelName($s.C2RChannelUrl))
        $this.Fact('Last Click-to-Run operation', ($s.LastScenario + ' -> ' + $s.LastScenarioResult))
        $this.Fact('Click-to-Run scenario keys', $s.ScenarioKeys)
        $this.Fact('OfficeClickToRun.exe present', $s.ClientExeExists)
        $this.Fact('Click-to-Run service', $svcText)
        $this.Fact('Office scheduled tasks', $s.Tasks.ToArray())
        $this.Fact('Store / Desktop Bridge Office packages', $s.AppX.ToArray())
        $this.Fact('Old Office registry roots (2010/2013)', $s.OldVersions)
        $this.Fact('Office folders present', $s.Folders.ToArray())

        $arpRows = [System.Collections.Generic.List[string]]::new()
        foreach ($a in $s.Arp) {
            $flags = ''
            if ($a.IsC2R) { $flags = $flags + ' [Click-to-Run]' }
            if ($a.IsC2R -and $a.ExeKnown -and -not $a.ExeExists) { $flags = $flags + ' [UNINSTALLER FILE MISSING]' }
            $arpRows.Add([string]$a.Name + ' ' + [string]$a.Version + $flags)
        }
        $this.Fact('Programs-and-Features entries', $arpRows.ToArray())
        $msiRows = [System.Collections.Generic.List[string]]::new()
        $orphans = $s.OrphanMsi()
        foreach ($m in $s.Msi) {
            $flag = ''
            if ((-not $m.HasInstallProps) -or ($m.LocalPackage -and -not $m.LocalPackageExists)) { $flag = ' [ORPHANED: cached package missing]' }
            $msiRows.Add([string]$m.Name + ' ' + [string]$m.Guid + $flag)
        }
        $this.Fact('Windows Installer Office registrations', $msiRows.ToArray())

        if (-not $s.HasOffice()) {
            $this.Pass('OFFICE.CLEAN', 'No Office traces found (clean slate)')
            return
        }
        $this.Note('OFFICE.PRESENT', [Severity]::Info, ('Office traces: ' + [string]$s.Apps.Count + ' app file(s), ' + [string]$s.Arp.Count + ' uninstall entr(ies), ' + [string]$s.Msi.Count + ' Windows Installer registration(s), ' + [string]$s.Folders.Count + ' folder(s)'), '', '')

        foreach ($b in $s.BrokenUninstalls()) {
            $this.Note('OFFICE.ARP.BROKEN', [Severity]::Fail, ('Uninstall entry points to a missing file: ' + [string]$b.Name), 'The entry calls OfficeClickToRun.exe, which is gone, so Settings / Control Panel "Uninstall" appears to do nothing.', 'Run -Mode Clean: it removes the registration with Microsoft''s own cleanup instead of the broken uninstaller.')
        }
        if ($s.HasC2RArp() -and -not $s.ClientExeExists) {
            $this.Note('OFFICE.C2R.CLIENT.MISSING', [Severity]::Fail, 'OfficeClickToRun.exe is missing but Click-to-Run Office is still registered', 'Repair, update and uninstall all go through that file. This is the typical cause of an uninstall that does nothing.', 'Run -Mode Clean.')
        }
        if (($s.HasC2RArp() -or $s.C2RProducts.Count -gt 0) -and -not $s.SvcExists) {
            $this.Note('OFFICE.C2R.SVC.MISSING', [Severity]::Fail, 'Click-to-Run Office is registered but its service is not', 'Without ClickToRunSvc nothing can modify or remove the installation.', 'Run -Mode Clean.')
        }
        if ($orphans.Count -gt 0) {
            $this.Note('OFFICE.MSI.ORPHAN', [Severity]::Warn, ([string]$orphans.Count + ' orphaned Windows Installer Office registration(s)'), 'The registration exists but its cached .msi is gone; Windows Installer cannot repair or remove it, and a new install can trip over it.', 'Run -Mode Clean (uses Microsoft''s Support and Recovery Assistant scrubber for these).')
        }
        if ($s.HasMsiOffice() -and ($s.C2RProducts.Count -gt 0 -or $s.HasC2RArp())) {
            $this.Note('OFFICE.MIXED', [Severity]::Warn, 'Both Windows Installer (MSI) and Click-to-Run Office registrations exist', 'Click-to-Run setup refuses or misbehaves when an MSI-based Office is still present.', 'Run -Mode Clean, then install.')
        }
        if ($s.LastScenarioResult -and ($s.LastScenarioResult -notmatch '(?i)^(success|succeeded|ok)$')) {
            $this.Note('OFFICE.C2R.LASTFAIL', [Severity]::Warn, ('The last Click-to-Run operation did not succeed: ' + $s.LastScenario + ' / ' + $s.LastScenarioResult), 'Recorded by the Click-to-Run client itself.', 'Run -Mode Clean before trying again.')
        }
        if ($s.AppX.Count -gt 0) {
            $hasDesktop = $false
            foreach ($p in $s.AppX) { if ($p -match '^Microsoft\.Office\.Desktop') { $hasDesktop = $true } }
            if ($hasDesktop) {
                $this.Note('OFFICE.APPX', [Severity]::Warn, 'A Microsoft Store (Desktop Bridge) Office is installed', 'It can conflict with a Click-to-Run install.', 'Run -Mode Clean (removes the package for all users when run as administrator).')
            }
        }
        if ($s.OldVersions.Count -gt 0) {
            $this.Note('OFFICE.OLDVER', [Severity]::Info, 'Registry roots of Office 2010/2013 exist', 'Normally harmless leftovers.', '')
        }
        if ($s.C2RUpdateUrl -and $this.IsLocalPath($s.C2RUpdateUrl) -and -not [System.IO.Directory]::Exists($s.C2RUpdateUrl)) {
            $this.Note('OFFICE.UPDATEURL', [Severity]::Warn, 'The Click-to-Run update source is a local folder that no longer exists', 'Updates and repairs would look for their files there and fail.', 'The Verify step can clear it after a fresh install (-Mode Verify).')
        }

        # Office update policy (read-only)
        $pol = 'SOFTWARE\Policies\Microsoft\Office\16.0\Common\OfficeUpdate'
        $upath = [RegUtil]::GetString('HKLM', '64', $pol, 'UpdatePath')
        $ubranch = [RegUtil]::GetString('HKLM', '64', $pol, 'UpdateBranch')
        $uauto = [RegUtil]::GetInt('HKLM', '64', $pol, 'EnableAutomaticUpdates', -1)
        $this.Fact('Policy: update path set', ($upath.Length -gt 0))
        $this.Fact('Policy: update branch', $ubranch)
        $this.Fact('Policy: automatic updates (-1 = not set)', $uauto)
        if ($upath.Length -gt 0) {
            $isUnc = $upath.StartsWith('\\')
            if ($this.IsLocalPath($upath) -and -not [System.IO.Directory]::Exists($upath)) {
                $this.Note('OFFICE.POLICY.UPDATEPATH', [Severity]::Warn, 'An Office update-path policy points to a folder that does not exist', 'Setup and updates may try that source first.', 'Remove or fix the policy value.')
            }
            elseif ($isUnc) {
                $this.Note('OFFICE.POLICY.UPDATEPATH', [Severity]::Info, 'An Office update-path policy points to a network share (not probed)', 'Setup and updates will try that share.', '')
            }
        }
    }
}

class BugCheckInfo {
    static [string] Describe([string]$hex) {
        switch ($hex.ToUpper()) {
            '0X0000000A' { return 'IRQL_NOT_LESS_OR_EQUAL: a driver or faulty RAM' }
            '0X0000001A' { return 'MEMORY_MANAGEMENT: faulty RAM or a driver' }
            '0X0000001E' { return 'KMODE_EXCEPTION_NOT_HANDLED: a driver' }
            '0X0000003B' { return 'SYSTEM_SERVICE_EXCEPTION: a driver' }
            '0X00000050' { return 'PAGE_FAULT_IN_NONPAGED_AREA: faulty RAM or a driver' }
            '0X0000007A' { return 'KERNEL_DATA_INPAGE_ERROR: disk, cable, storage controller or RAM' }
            '0X0000007B' { return 'INACCESSIBLE_BOOT_DEVICE: storage driver or failing disk' }
            '0X0000007E' { return 'SYSTEM_THREAD_EXCEPTION_NOT_HANDLED: a driver' }
            '0X0000009F' { return 'DRIVER_POWER_STATE_FAILURE: a driver or power management' }
            '0X000000C2' { return 'BAD_POOL_CALLER: a driver' }
            '0X000000D1' { return 'DRIVER_IRQL_NOT_LESS_OR_EQUAL: a driver' }
            '0X000000F4' { return 'CRITICAL_OBJECT_TERMINATION: a critical process died, often the disk' }
            '0X00000124' { return 'WHEA_UNCORRECTABLE_ERROR: hardware fault (CPU, RAM, board) or overheating' }
            '0X00000133' { return 'DPC_WATCHDOG_VIOLATION: a driver or SSD firmware' }
            '0X00000139' { return 'KERNEL_SECURITY_CHECK_FAILURE: a driver or faulty RAM' }
            '0X00000154' { return 'UNEXPECTED_STORE_EXCEPTION: the storage stack failed (SSD or disk driver, or a failing drive)' }
            '0X000000EF' { return 'CRITICAL_PROCESS_DIED: a critical Windows process ended, often because of the disk or a driver' }
        }
        return ''
    }
}

class OfficeLogCheck : DiagCheck {
    OfficeLogCheck([Ctx]$ctx) {
        $this.Ctx = $ctx; $this.Name = 'officelogs'; $this.Title = 'Recent Office setup logs (error codes and error lines only)'; $this.Category = 'Office'
    }

    hidden [object[]] FindLogs() {
        $dirs = [System.Collections.Generic.List[string]]::new()
        foreach ($d in @([EnvUtil]::Get('TEMP'), [EnvUtil]::Join([EnvUtil]::Get('SystemRoot'), 'Temp'))) {
            if ($d -and [System.IO.Directory]::Exists($d) -and -not $dirs.Contains($d)) { $dirs.Add($d) }
        }
        $comp = [EnvUtil]::Get('COMPUTERNAME')
        $patterns = [System.Collections.Generic.List[string]]::new()
        if ($comp) { $patterns.Add($comp + '-*.log') }
        foreach ($p in @('SetupExe*.log', 'OfficeSetup*.log', 'Microsoft Office*Setup*.txt')) { $patterns.Add($p) }
        $cutoff = [datetime]::Now.AddDays(-60)
        $found = [System.Collections.Generic.List[object]]::new()
        foreach ($d in $dirs) {
            foreach ($p in $patterns) {
                try {
                    foreach ($f in [System.IO.Directory]::EnumerateFiles($d, $p)) {
                        $fi = [System.IO.FileInfo]::new($f)
                        if ($fi.LastWriteTime -ge $cutoff -and $fi.Length -gt 0) { $found.Add($fi) }
                    }
                }
                catch { }
            }
        }
        $sorted = @($found | Sort-Object -Property LastWriteTime -Descending)
        return $sorted
    }

    hidden [void] Count([hashtable]$counts, [string]$key) {
        if ($counts.ContainsKey($key)) { $counts[$key] = [int]$counts[$key] + 1 } else { $counts[$key] = 1 }
    }

    [void] Run() {
        $files = $this.FindLogs()
        $this.Fact('Recent Office setup logs found (last 60 days)', $files.Count)
        if ($files.Count -eq 0) { return }
        $counts = @{}
        $shown = 0
        foreach ($fi in $files) {
            if ($shown -ge 3) { break }
            $lines = [FsUtil]::Tail($fi.FullName, 800, 600000)
            $relevant = $false
            foreach ($l in $lines) { if ($l -match '(?i)office|click-?to-?run|c2r|setup') { $relevant = $true; break } }
            if (-not $relevant) { continue }
            $shown++
            $errLines = [System.Collections.Generic.List[string]]::new()
            foreach ($l in $lines) {
                foreach ($m in [regex]::Matches($l, '0x[0-9A-Fa-f]{8}')) {
                    $this.Count($counts, ('0x' + ([Convert]::ToUInt32($m.Value.Substring(2), 16)).ToString('X8')))
                }
                foreach ($m in [regex]::Matches($l, '\b[1-9]\d{4}-\d{1,2}\b')) { $this.Count($counts, $m.Value) }
                if ($l -match '(?i)\b(error|exception|failed|failure)\b|0x[0-9A-Fa-f]{8}|\b[1-9]\d{4}-\d{1,2}\b') { $errLines.Add($l) }
            }
            $keep = [System.Collections.Generic.List[string]]::new()
            $from = [Math]::Max(0, $errLines.Count - 10)
            for ($i = $from; $i -lt $errLines.Count; $i++) { $keep.Add($errLines[$i]) }
            $name = 'Setup log ' + [string]$shown + ' (modified ' + $fi.LastWriteTime.ToString('yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture) + ')'
            if ($keep.Count -gt 0) { $this.Ctx.Report.AddExcerpt($name, $keep.ToArray()) }
        }
        $this.Fact('Logs analysed', $shown)
        if ($counts.Count -eq 0) { return }

        $rows = [System.Collections.Generic.List[string]]::new()
        $ordered = @($counts.GetEnumerator() | Sort-Object -Property Value -Descending)
        $noted = 0
        foreach ($e in $ordered) {
            $code = [string]$e.Key
            $n = [int]$e.Value
            $desc = [Hresult]::Describe($code)
            if ($desc -match 'not in the local table') { $desc = '' }
            $row = $code + ' x' + [string]$n
            if ($desc) { $row = $row + '  ' + $desc }
            $rows.Add($row)
            if ($noted -ge 6) { continue }
            if ($code -match '^0x[0-9A-Fa-f]{8}$' -and $code -ne '0x80004005' -and $desc) {
                $noted++
                $this.Note(('LOG.HR.' + $code.Substring(2)), [Severity]::Warn, ('Setup log contains ' + $code + ' (' + [string]$n + ' times)'), $desc, '')
            }
            elseif ($code -match '^\d{5}-\d{1,2}$') {
                $noted++
                $this.Note(('LOG.C2R.' + $code), [Severity]::Info, ('Setup log contains Office error ' + $code), [Hresult]::Describe($code), '')
            }
        }
        $this.Text('Error codes seen in setup logs (most frequent first)', $rows.ToArray())
    }
}

class EventCheck : DiagCheck {
    EventCheck([Ctx]$ctx) {
        $this.Ctx = $ctx; $this.Name = 'events'; $this.Title = 'Crash, power, disk and installer events (counts only)'; $this.Category = 'Events'
    }

    hidden [object[]] Fetch([string]$log, [string[]]$providers, [int[]]$ids, [int[]]$levels, [datetime]$since) {
        $out = @()
        try {
            $f = @{ LogName = $log; StartTime = $since }
            if ($providers.Length -gt 0) { $f['ProviderName'] = $providers }
            if ($ids.Length -gt 0) { $f['Id'] = $ids }
            if ($levels.Length -gt 0) { $f['Level'] = $levels }
            $out = @(Get-WinEvent -FilterHashtable $f -MaxEvents 400 -ErrorAction SilentlyContinue)
        }
        catch { $out = @() }
        return $out
    }

    hidden [string] Latest([object[]]$events) {
        $max = [datetime]::MinValue
        foreach ($e in $events) { if ($e.TimeCreated -gt $max) { $max = $e.TimeCreated } }
        if ($max -eq [datetime]::MinValue) { return 'n/a' }
        return $max.ToString('yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture)
    }

    hidden [object[]] MessageMatch([object[]]$events, [string]$pattern) {
        $hits = [System.Collections.Generic.List[object]]::new()
        foreach ($e in $events) {
            $msg = ''
            try { $msg = [string]$e.Message } catch { $msg = '' }
            if ($msg -match $pattern) { $hits.Add($e) }
        }
        return $hits.ToArray()
    }

    hidden [string] Summ([object[]]$events) {
        return ([string]$events.Count + ' (latest ' + $this.Latest($events) + ')')
    }

    # Disk events split by disk: @{ <disk number> = @{ Errors; Retries } }. Event 153 is a read or write that
    # Windows had to retry (and that then worked); 7, 11, 15 and 51 are real errors. -1 collects the unknown.
    static [hashtable] TallyDisks([int[]]$ids, [int[]]$disks) {
        $t = @{}
        for ($i = 0; $i -lt $ids.Length; $i++) {
            $d = -1
            if ($i -lt $disks.Length) { $d = [int]$disks[$i] }
            if (-not $t.ContainsKey($d)) { $t[$d] = @{ Errors = 0; Retries = 0 } }
            if ([int]$ids[$i] -eq 153) { $t[$d].Retries = [int]$t[$d].Retries + 1 }
            else { $t[$d].Errors = [int]$t[$d].Errors + 1 }
        }
        return $t
    }

    # "Disk 1 (USB, SanDisk Ultra)" from the physical disks Windows lists now.
    hidden [hashtable] DiskLabels() {
        $labels = @{}
        foreach ($d in [CimUtil]::Query('MSFT_PhysicalDisk', 'root\Microsoft\Windows\Storage')) {
            $bus = ''
            switch ([int]$d.BusType) {
                7 { $bus = 'USB' }
                12 { $bus = 'SD card' }
                13 { $bus = 'memory card' }
                17 { $bus = 'NVMe' }
                11 { $bus = 'SATA' }
            }
            $name = ([string]$d.FriendlyName).Trim()
            if ($bus.Length -gt 0) { $name = $bus + ', ' + $name }
            $labels[[int]$d.DeviceId] = $name
        }
        return $labels
    }

    hidden [void] DiskFindings([object[]]$disk) {
        $ids = [System.Collections.Generic.List[int]]::new()
        $nums = [System.Collections.Generic.List[int]]::new()
        foreach ($e in $disk) {
            $ids.Add([int]$e.Id)
            $nums.Add([DiskEvents]::DiskOf([DiskEvents]::DataOf($e), [string]$e.Message))
        }
        $tally = [EventCheck]::TallyDisks($ids.ToArray(), $nums.ToArray())
        $sys = [DiskEvents]::SystemDisk()
        $labels = $this.DiskLabels()
        $sysErrors = 0
        $sysRetries = 0
        $otherCount = 0
        $other = [System.Collections.Generic.List[string]]::new()
        $parts = [System.Collections.Generic.List[string]]::new()
        foreach ($k in @($tally.Keys | Sort-Object)) {
            $n = [int]$k
            $label = 'unknown disk'
            if ($n -ge 0) {
                $label = 'Disk ' + [string]$n
                if ($labels.ContainsKey($n)) { $label = $label + ' (' + [string]$labels[$n] + ')' } else { $label = $label + ' (not connected now)' }
                if ($n -eq $sys) { $label = $label + ' [Windows]' }
            }
            $parts.Add($label + ': ' + [string]$tally[$k].Errors + ' error(s), ' + [string]$tally[$k].Retries + ' retry(ies)')
            if ([DiskEvents]::Counts($n, $sys)) {
                $sysErrors += [int]$tally[$k].Errors
                $sysRetries += [int]$tally[$k].Retries
            }
            else {
                $otherCount += ([int]$tally[$k].Errors + [int]$tally[$k].Retries)
                $other.Add($label)
            }
        }
        if ($parts.Count -gt 0) { $this.Text('disk events by disk', $parts.ToArray()) }
        if ($sysErrors -gt 0) {
            $this.Note('EVT.DISKIO', [Severity]::Fail, ([string]$sysErrors + ' disk error event(s) on the drive Windows is on'), 'Windows had trouble reading or writing that drive (bad blocks, controller timeouts, paging errors). Freezes and installers that hang near the start are typical.', 'Back up your important files, then let OfficeRescue check the drive for errors. If errors keep coming, the drive (or its cable) needs replacing.')
        }
        elseif ($sysRetries -ge 10) {
            $this.Note('EVT.DISKRETRY', [Severity]::Warn, ('Windows had to retry ' + [string]$sysRetries + ' reads or writes on the drive Windows is on'), 'Each retry worked, so nothing was lost. Many retries come from a drive or cable that is starting to fail, or from power saving on some fast (NVMe) drives. Look at the drive health in the facts below: "Healthy" makes a failing drive less likely.', 'Back up your important files. If the number keeps growing from one report to the next, check the drive for errors and with its maker''s tool.')
        }
        elseif ($sysRetries -gt 0) {
            $this.Note('EVT.DISKRETRY', [Severity]::Info, ('Windows retried ' + [string]$sysRetries + ' read(s) or write(s) on the drive Windows is on'), 'A few retries that then worked are normal now and then.', '')
        }
        if ($otherCount -gt 0) {
            $this.Note('EVT.DISKIO.OTHER', [Severity]::Info, ([string]$otherCount + ' disk event(s) on another drive: ' + ($other.ToArray() -join ', ')), 'They are about a USB stick, a memory card or a second drive, not the drive Windows and Office are on, so they do not affect Office. A stick pulled out without "Eject" causes these.', '')
        }
    }

    [void] Run() {
        $days = 30
        if ($this.Ctx.Deep) { $days = 90 }
        $since = [datetime]::Now.AddDays(-$days)
        $this.Fact('Window analysed (days)', $days)
        $bad = 0

        $kp = $this.Fetch('System', @('Microsoft-Windows-Kernel-Power'), @(41), @(), $since)
        $dirty = $this.Fetch('System', @('EventLog'), @(6008), @(), $since)
        $bug = $this.Fetch('System', @('Microsoft-Windows-WER-SystemErrorReporting'), @(1001), @(), $since)
        $whea = $this.Fetch('System', @('Microsoft-Windows-WHEA-Logger'), @(), @(), $since)
        $disk = $this.Fetch('System', @('disk'), @(7, 11, 15, 51, 153), @(), $since)
        $ntfs = $this.Fetch('System', @('Ntfs'), @(), @(1, 2), $since)
        $msi = $this.Fetch('Application', @('MsiInstaller'), @(), @(1, 2), $since)
        $crash = $this.Fetch('Application', @('Application Error', 'Application Hang'), @(1000, 1002), @(), $since)
        $scm = $this.Fetch('System', @('Service Control Manager'), @(7000, 7009, 7011, 7023, 7024, 7031, 7034), @(), $since)
        $officeCrash = $this.MessageMatch($crash, '(?i)excel\.exe|winword\.exe|powerpnt\.exe|officeclicktorun|officec2rclient|integrator\.exe|\bsetup\.exe')
        $c2rScm = $this.MessageMatch($scm, '(?i)click-?to-?run')

        $this.Fact('Kernel-Power 41 - restarted without clean shutdown', $this.Summ($kp))
        $this.Fact('EventLog 6008 - unexpected shutdown', $this.Summ($dirty))
        $this.Fact('BugCheck 1001 - blue screens', $this.Summ($bug))
        $this.Fact('WHEA-Logger - hardware error reports', $this.Summ($whea))
        $this.Fact('disk 7/11/15/51/153 - disk I/O errors and retries', $this.Summ($disk))
        $this.Fact('Ntfs critical/error events', $this.Summ($ntfs))
        $this.Fact('MsiInstaller error events', $this.Summ($msi))
        $this.Fact('Office/setup application crashes and hangs', $this.Summ($officeCrash))
        $this.Fact('Click-to-Run service control events', $this.Summ($c2rScm))

        if ($kp.Count -gt 0 -or $dirty.Count -gt 0) {
            $bad++
            $n = [Math]::Max($kp.Count, $dirty.Count)
            $sev = [Severity]::Warn
            if ($n -ge 3) { $sev = [Severity]::Fail }
            $both = [System.Collections.Generic.List[object]]::new()
            foreach ($e in $kp) { $both.Add($e) }
            foreach ($e in $dirty) { $both.Add($e) }
            $this.Note('EVT.KERNELPOWER', $sev, ([string]$n + ' unexpected restart(s) in the last ' + [string]$days + ' days'), ('Windows restarted without a clean shutdown (power loss, hard reset, overheating, a crash or a hardware fault). One such restart is logged twice (Kernel-Power 41 and EventLog 6008), so it is counted once. Latest: ' + $this.Latest($both.ToArray())), 'If this happens during installs, look at power and hardware first: battery and charger, RAM, SSD health, cooling.')
        }
        if ($bug.Count -gt 0) {
            $bad++
            $codes = @{}
            foreach ($e in $bug) {
                $msg = ''
                try { $msg = [string]$e.Message } catch { $msg = '' }
                $m = [regex]::Match($msg, '(?i)0x[0-9a-f]{1,8}')
                if ($m.Success) {
                    $hex = '0x' + ([Convert]::ToUInt32($m.Value.Substring(2), 16)).ToString('X8')
                    if ($codes.ContainsKey($hex)) { $codes[$hex] = [int]$codes[$hex] + 1 } else { $codes[$hex] = 1 }
                }
            }
            $rows = [System.Collections.Generic.List[string]]::new()
            foreach ($k in $codes.Keys) {
                $d = [BugCheckInfo]::Describe([string]$k)
                $row = [string]$k + ' x' + [string]$codes[$k]
                if ($d) { $row = $row + '  ' + $d }
                $rows.Add($row)
            }
            $this.Text('Blue-screen codes', $rows.ToArray())
            $this.Note('EVT.BUGCHECK', [Severity]::Fail, ([string]$bug.Count + ' blue screen(s) in the last ' + [string]$days + ' days'), ('Codes: ' + ($rows.ToArray() -join '; ')), 'A crashing PC makes any big install unreliable. Fix the cause (see the codes: RAM, disk or driver) before installing.')
        }
        if ($whea.Count -gt 0) {
            $bad++
            $fatal = 0
            foreach ($e in $whea) { if ([int]$e.Level -le 2) { $fatal++ } }
            $sev = [Severity]::Warn
            if ($fatal -gt 0) { $sev = [Severity]::Fail }
            $this.Note('EVT.WHEA', $sev, ([string]$whea.Count + ' hardware error report(s) (WHEA), ' + [string]$fatal + ' fatal'), 'The CPU, memory or PCIe bus reported errors to Windows. Corrected ones are warnings, fatal ones cause restarts.', 'Hardware problem: test RAM (Windows Memory Diagnostic), check cooling and drivers; software cannot fix it.')
        }
        if ($disk.Count -gt 0) {
            $bad++
            $this.DiskFindings($disk)
        }
        if ($ntfs.Count -gt 0) {
            $bad++
            $this.Note('EVT.NTFS', [Severity]::Warn, ([string]$ntfs.Count + ' NTFS error event(s)'), 'The file system reported problems.', 'Run chkdsk /f on the system drive (it runs at next boot).')
        }
        if ($msi.Count -gt 0) {
            $this.Note('EVT.MSI', [Severity]::Info, ([string]$msi.Count + ' Windows Installer error event(s)'), 'Failed MSI transactions, including Office components. Latest: ' + $this.Latest($msi), '')
        }
        if ($officeCrash.Count -gt 0) {
            $this.Note('EVT.OFFICECRASH', [Severity]::Info, ([string]$officeCrash.Count + ' crash/hang event(s) involving Office or setup programs'), 'Latest: ' + $this.Latest($officeCrash), '')
        }
        if ($c2rScm.Count -gt 0) {
            $this.Note('EVT.C2RSVC', [Severity]::Warn, ([string]$c2rScm.Count + ' Click-to-Run service failure event(s)'), 'The service failed to start or terminated unexpectedly. Latest: ' + $this.Latest($c2rScm), 'Run -Mode Clean to remove the damaged service registration.')
        }
        if ($bad -eq 0) { $this.Pass('EVT.OK', ('No crash, power-loss or disk-error events in the last ' + [string]$days + ' days')) }
    }
}

class IntegrityCheck : DiagCheck {
    IntegrityCheck([Ctx]$ctx) {
        $this.Ctx = $ctx; $this.Name = 'integrity'; $this.Title = 'WMI repository and Windows component store health (read-only)'; $this.Category = 'Integrity'; $this.RequiresAdmin = $true
    }

    [void] Run() {
        $wm = [NativeProc]::Run([NativeProc]::Sys32('wbem\winmgmt.exe'), @('/verifyrepository'), 120)
        $wt = [Fmt]::Trunc($wm.Combined(), 160)
        $this.Fact('WMI repository check', $wt)
        if ($wm.TimedOut) { $this.Fact('WMI repository check', 'timed out') }
        elseif ($wt -match '(?i)inconsistent|not consistent') {
            $this.Note('INT.WMI', [Severity]::Fail, 'The WMI repository is inconsistent', 'Hardware, service and software queries (and Office detection) become unreliable.', 'From an elevated prompt: winmgmt /salvagerepository, then restart.')
        }
        elseif ($wt -match '(?i)consistent') { $this.Pass('INT.WMI.OK', 'WMI repository is consistent') }

        $dism = [NativeProc]::Run([NativeProc]::Sys32('dism.exe'), @('/Online', '/Cleanup-Image', '/CheckHealth'), 300)
        $dt = $dism.Combined()
        $this.Fact('DISM /CheckHealth exit code', $dism.ExitCode)
        if ($dism.TimedOut) { $this.Fact('DISM /CheckHealth', 'timed out') }
        elseif ($dt -match '(?i)no component store corruption detected') { $this.Pass('INT.DISM.OK', 'Windows component store reports no corruption') }
        elseif ($dt -match '(?i)repairable|corruption was detected') {
            $this.Note('INT.DISM', [Severity]::Fail, 'The Windows component store is damaged (repairable)', 'Windows servicing, and with it Windows Installer based setups, can fail.', 'Run: DISM /Online /Cleanup-Image /RestoreHealth, then sfc /scannow, then restart.')
        }
        elseif ($dism.ExitCode -ne 0) {
            $this.Note('INT.DISM', [Severity]::Info, ('DISM /CheckHealth returned exit code ' + [string]$dism.ExitCode), [Fmt]::Trunc($dt, 160), '')
        }

        if ($this.Ctx.Deep) {
            $sfc = [NativeProc]::Run([NativeProc]::Sys32('sfc.exe'), @('/verifyonly'), 1800)
            $st = $sfc.Combined().Replace([string][char]0, '')
            $this.Fact('sfc /verifyonly exit code', $sfc.ExitCode)
            if ($sfc.TimedOut) { $this.Fact('sfc /verifyonly', 'timed out after 30 minutes') }
            elseif ($st -match '(?i)did not find any integrity violations') { $this.Pass('INT.SFC.OK', 'System File Checker found no integrity violations') }
            elseif ($st -match '(?i)found integrity violations') {
                $this.Note('INT.SFC', [Severity]::Fail, 'System File Checker found damaged system files', 'Damaged system files can break installers.', 'Run: sfc /scannow (after DISM /RestoreHealth), then restart.')
            }
        }
        else { $this.Fact('sfc /verifyonly', 'skipped (add -Deep; it can take 10+ minutes on a slow PC)') }
    }
}

class Hypothesis {
    [string] $Id = ''
    [string] $Title = ''
    [int] $Score = 0
    [string[]] $Evidence = @()
    [string] $Plan = ''

    # The score only orders the list. People get words, because a sum of weights is not a probability.
    [string] Strength() {
        if ($this.Score -ge 60) { return 'strong evidence' }
        if ($this.Score -ge 40) { return 'likely' }
        return 'possible'
    }
}

# A hypothesis is a named bundle of "finding-id prefix = weight" rules.
class HypothesisRule {
    [string] $Id
    [string] $Title
    [string] $Plan
    [string[]] $Rules

    HypothesisRule([string]$id, [string]$title, [string]$plan, [string[]]$rules) {
        $this.Id = $id
        $this.Title = $title
        $this.Plan = $plan
        $this.Rules = $rules
    }
}

class Diagnoser {
    [Ctx] $Ctx
    [OfficeState] $State

    Diagnoser([Ctx]$ctx, [OfficeState]$state) {
        $this.Ctx = $ctx
        $this.State = $state
    }

    # Order matters: cheap and decisive checks first, slow ones last.
    [object[]] Build([bool]$quickOnly) {
        $c = $this.Ctx
        $all = [System.Collections.Generic.List[object]]::new()
        $all.Add([EnvCheck]::new($c))
        $all.Add([OsCheck]::new($c))
        $all.Add([HardwareCheck]::new($c))
        $all.Add([PendingCheck]::new($c))
        $all.Add([ServicesCheck]::new($c))
        $all.Add([SecurityCheck]::new($c))
        $all.Add([PowerCheck]::new($c))
        $all.Add([TempCheck]::new($c))
        $all.Add([NetCheck]::new($c))
        $all.Add([OfficeCheck]::new($c, $this.State))
        $all.Add([OfficeLogCheck]::new($c))
        $all.Add([EventCheck]::new($c))
        $all.Add([PerfCheck]::new($c))
        $all.Add([IntegrityCheck]::new($c))
        $all.Add([DiskSpeedCheck]::new($c))
        $picked = [System.Collections.Generic.List[object]]::new()
        foreach ($k in $all) {
            if ((-not $quickOnly) -or $k.Quick) { $picked.Add($k) }
        }
        return $picked.ToArray()
    }

    [void] Run([bool]$quickOnly) {
        $list = $this.Build($quickOnly)
        $i = 0
        foreach ($k in $list) {
            [EventBus]::Emit('progress', @{ text = ('Checking: ' + $k.Title); done = $i; total = $list.Length })
            $i++
            $k.Execute()
        }
        [EventBus]::Emit('progress', @{ text = 'All checks are done'; done = $list.Length; total = $list.Length })
    }

    hidden [object[]] Rules() {
        $r = [System.Collections.Generic.List[object]]::new()
        $r.Add([HypothesisRule]::new('H-REMNANTS',
                'Broken or leftover Office registrations (explains a dead uninstall and many 30015-xx failures)',
                'Run -Mode Clean (official Office Deployment Tool removal, then Microsoft''s Support and Recovery Assistant scrubber if anything is left), restart, then -Mode Install.',
                [string[]]@('OFFICE.ARP.BROKEN=40', 'OFFICE.C2R.CLIENT.MISSING=40', 'OFFICE.C2R.SVC=35', 'OFFICE.MIXED=30', 'OFFICE.MSI.ORPHAN=25', 'OFFICE.C2R.LASTFAIL=20', 'EVT.C2RSVC=15', 'OFFICE.UPDATEURL=15', 'OFFICE.APPX=10')))
        $r.Add([HypothesisRule]::new('H-HARDWARE',
                'Possible hardware or resource trouble (disk, memory, heat, a slow drive). Old events in the log are only a hint, not proof that this is why the install fails.',
                'Back up important files first if any disk, SMART, WHEA or blue-screen finding is present. Software cannot fix hardware faults: test RAM, check the drive, clean the fans. For a merely slow PC run the install with -Silent, close everything else and allow a few hours.',
                [string[]]@('HW.DISK.HEALTH=50', 'HW.DISK.SMART=50', 'HW.DISK.SPEED=40', 'EVT.WHEA=30', 'EVT.DISKIO=25', 'EVT.DISKRETRY=10', 'EVT.BUGCHECK=20', 'PERF.DISK=20', 'PERF.MEM=20', 'HW.RAM.LOW=25', 'HW.DISK.HDD=15', 'HW.TEMP.HIGH=15', 'HW.VOLUME.DIRTY=20', 'EVT.NTFS=20', 'EVT.KERNELPOWER=8', 'PERF.CPU=10')))
        $r.Add([HypothesisRule]::new('H-BUSY',
                'Windows Installer or Windows Update is busy, or a restart is pending',
                'Do a real restart (not Shut down with Fast Startup), let Windows Update finish, then re-run.',
                [string[]]@('PEND.REBOOT=50', 'PEND.MSIEXEC=45', 'PEND.FILERENAME=30', 'PEND.SERVICING=35', 'SVC.MSI=40', 'LOG.HR.80070652=35')))
        $r.Add([HypothesisRule]::new('H-NETWORK',
                'Network, proxy, DNS, TLS or clock problem while Office downloads its files',
                'Use -Mode Install: it downloads with the Office Deployment Tool first and installs from disk, so a weak connection or proxy cannot stall the configuring phase. Fix the clock, proxy, hosts file or VPN first if they are flagged.',
                [string[]]@('NET.NOINTERNET=50', 'NET.HOSTS.BLOCK=45', 'NET.TLS12=45', 'NET.CLOCK=40', 'NET.DNS=40', 'NET.TCP=40', 'NET.TLS=35', 'NET.PROXY.DEAD=35', 'LOG.HR.80072E=30', 'LOG.HR.800B01=30', 'NET.VPN=15', 'NET.HOSTS.MAP=15')))
        $r.Add([HypothesisRule]::new('H-SECURITY',
                'Security software or policy is interfering with setup',
                'Remove unwanted security software with its own uninstaller; pause a real antivirus (or exclude the work folder and the Office folders) for the duration of the install, then turn it back on. Remove or relax any Windows Installer or AppLocker policy that blocks setup.',
                [string[]]@('SEC.AV.UNWANTED=70', 'SEC.POLICY.DISABLEMSI=55', 'SEC.AV.SELFPROTECT=45', 'SEC.AV.UNREGISTERED=40', 'SEC.AV.THIRDPARTY=30', 'LOG.HR.80070005=25', 'LOG.HR.80070020=20', 'SEC.APPLOCKER=15', 'SEC.SAC=15')))
        $r.Add([HypothesisRule]::new('H-SPACE',
                'Not enough free disk space',
                'Free at least 10 GB on the system drive (or use -WorkDir on a roomier drive) and remove NTFS compression from the volume.',
                [string[]]@('HW.DISK.LOW=60', 'LOG.HR.80070070=40', 'HW.VOLUME.COMPRESSED=25', 'FS.TEMP.SPACE=20')))
        $r.Add([HypothesisRule]::new('H-PLATFORM',
                'Windows itself is unsuitable or damaged',
                'Fix the Windows side first: leave S mode, update Windows, repair WMI or the component store (the findings name the exact commands).',
                [string[]]@('OS.TOOOLD=60', 'OS.SMODE=60', 'INT.DISM=35', 'INT.WMI=30', 'INT.SFC=30', 'SVC.WMI=20', 'FS.TEMP=40', 'ENV.ZIPPATH=60')))
        return $r.ToArray()
    }

    [object[]] Hypotheses() {
        $out = [System.Collections.Generic.List[object]]::new()
        $findings = $this.Ctx.Report.Findings
        foreach ($rule in $this.Rules()) {
            $score = 0
            $ev = [System.Collections.Generic.List[string]]::new()
            foreach ($spec in $rule.Rules) {
                $eq = $spec.LastIndexOf('=')
                $prefix = $spec.Substring(0, $eq)
                $pts = [int]$spec.Substring($eq + 1)
                foreach ($f in $findings) {
                    if ([int]$f.Severity -ge 2 -and $f.Id.StartsWith($prefix, [System.StringComparison]::Ordinal)) {
                        $score += $pts
                        $ev.Add($f.Id + ': ' + $f.Title)
                        break
                    }
                }
            }
            if ($score -ge 15) {
                if ($score -gt 95) { $score = 95 }
                $h = [Hypothesis]::new()
                $h.Id = $rule.Id
                $h.Title = $rule.Title
                $h.Score = $score
                $h.Evidence = $ev.ToArray()
                $h.Plan = $rule.Plan
                $out.Add($h)
            }
        }
        $sorted = @($out | Sort-Object -Property Score -Descending)
        return $sorted
    }

    # 'healthy' (installed and nothing wrong with it that needs a reinstall), 'broken' (damaged or half
    # removed) or 'none' (no trace of Office at all). Problems a repair can fix without a reinstall, such as a
    # disabled service or an old update source, do not make an Office broken.
    static [string] Health([OfficeState]$s, [Report]$rep) {
        if (-not $s.HasOffice()) { return 'none' }
        $fatal = @('OFFICE.ARP.BROKEN', 'OFFICE.C2R.CLIENT.MISSING', 'OFFICE.C2R.SVC.MISSING', 'OFFICE.MSI.ORPHAN', 'OFFICE.MIXED')
        foreach ($f in $rep.Findings) {
            if ([int]$f.Severity -ge 2 -and ($fatal -contains $f.Id)) { return 'broken' }
        }
        if (-not $s.IsInstalled()) { return 'broken' }
        if ($s.C2RProducts.Count -gt 0 -and ((-not $s.ClientExeExists) -or (-not $s.SvcExists))) { return 'broken' }
        if ($s.C2RProducts.Count -eq 0 -and (-not $s.HasMsiOffice())) { return 'broken' }
        return 'healthy'
    }

    [string] OfficeHealth() { return [Diagnoser]::Health($this.State, $this.Ctx.Report) }

    # One plain sentence telling the person what to do next. $fixable: how many repairs OfficeRescue offers.
    [string] Recommend([object[]]$hyps, [int]$fixable) { return $this.Recommend($hyps, $fixable, 0) }

    # $fixable: repairs ticked because a problem asks for them; $optional: the unticked, optional ones.
    [string] Recommend([object[]]$hyps, [int]$fixable, [int]$optional) {
        $hw = 0
        foreach ($h in $hyps) { if ($h.Id -eq 'H-HARDWARE') { $hw = [int]$h.Score } }
        $tail = ''
        if ($hw -ge 40) { $tail = ' Disk or hardware warnings are present: back up important files before doing anything heavy.' }
        $offer = ''
        if ($fixable -gt 0) { $offer = ' OfficeRescue can fix ' + [string]$fixable + ' problem(s) for you: see "What OfficeRescue can fix" (in the window: tick them and press "Fix the ticked problems").' }
        elseif ($optional -gt 0) { $offer = ' Nothing needs fixing, but "What OfficeRescue can fix" lists ' + [string]$optional + ' optional fix(es), such as freeing disk space.' }
        $blockers = $this.Ctx.Report.Blockers()
        if ($blockers.Count -gt 0) {
            return ('Fix the ' + [string]$blockers.Count + ' problem(s) marked [blocks install] first, then check this PC again. Installing now would most likely fail the same way.' + $offer + $tail)
        }
        switch ($this.OfficeHealth()) {
            'healthy' {
                return ('Office is installed and looks healthy, so there is nothing to reinstall. If an Office app crashes or will not open, choose "Check and repair my Office" (or -Mode Verify).' + $offer + $tail)
            }
            'broken' {
                return ('Office on this PC is damaged or half removed. Choose "Fix Office for me" (or -Mode Auto): it removes it the official way, then installs the apps you choose.' + $offer + $tail)
            }
        }
        return ('No Office is installed. Choose "Fix Office for me" (or -Mode Auto) to install it.' + $offer + $tail)
    }

    [string] Recommend([object[]]$hyps) { return $this.Recommend($hyps, 0) }
}

class SleepGuard {
    static [object] $Api = $null
    static [bool] $Tried = $false

    static [void] Enable() {
        try {
            if (-not [SleepGuard]::Tried) {
                [SleepGuard]::Tried = $true
                $sig = '[DllImport("kernel32.dll")] public static extern uint SetThreadExecutionState(uint esFlags);'
                [SleepGuard]::Api = Add-Type -MemberDefinition $sig -Name 'SleepApi' -Namespace 'OfficeRescueNative' -PassThru -ErrorAction Stop
            }
            if ($null -ne [SleepGuard]::Api) {
                $native = [SleepGuard]::Api
                [void]$native::SetThreadExecutionState([uint32]2147483649)
            }
        }
        catch { }
    }

    static [void] Disable() {
        try {
            if ($null -ne [SleepGuard]::Api) {
                $native = [SleepGuard]::Api
                [void]$native::SetThreadExecutionState([uint32]2147483648)
            }
        }
        catch { }
    }
}

# Authenticode verification: only Microsoft-signed binaries are ever executed.
class SigCheck {
    # Returns '' when the file is valid and signed by Microsoft, otherwise the reason.
    static [string] Verify([string]$path, [Ctx]$ctx) {
        $err = ''
        try {
            $sig = Get-AuthenticodeSignature -FilePath $path -ErrorAction Stop
            $subject = ''
            if ($null -ne $sig.SignerCertificate) { $subject = [string]$sig.SignerCertificate.Subject }
            if ([string]$sig.Status -ne 'Valid') { $err = 'signature status is ' + [string]$sig.Status }
            elseif ($subject -notmatch '(?i)^CN="?Microsoft Corporation"?(,|$)') { $err = 'the signer is not Microsoft Corporation' }
        }
        catch { $err = $_.Exception.Message }
        if ($err.Length -gt 0 -and $ctx.SkipSig) {
            $ctx.Log.Warn('signature problem ignored because of -SkipSignatureCheck: ' + $err)
            [Ui]::Warn('Signature problem ignored (-SkipSignatureCheck): ' + $err)
            $err = ''
        }
        return $err
    }
}

class ZipUtil {
    # Late-bound so the script needs no parse-time assembly reference.
    static [object] ZipFileType() {
        $t = 'System.IO.Compression.ZipFile' -as [type]
        if ($null -eq $t) {
            try { Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction Stop } catch { }
            $t = 'System.IO.Compression.ZipFile' -as [type]
        }
        return $t
    }

    static [object] Open([string]$path) {
        $t = [ZipUtil]::ZipFileType()
        $archive = $t::OpenRead($path)
        return $archive
    }

    # Extracts entry by entry and refuses any path that would escape the target folder (zip-slip).
    static [bool] Extract([string]$zipPath, [string]$destDir) {
        $ok = $false
        $archive = $null
        try {
            $archive = [ZipUtil]::Open($zipPath)
            $root = [System.IO.Path]::GetFullPath($destDir).TrimEnd([char]'\') + '\'
            foreach ($e in $archive.Entries) {
                $target = [System.IO.Path]::GetFullPath([System.IO.Path]::Combine($destDir, $e.FullName))
                if (-not $target.StartsWith($root, [System.StringComparison]::OrdinalIgnoreCase)) { continue }
                if ($e.FullName.EndsWith('/')) { [void][System.IO.Directory]::CreateDirectory($target); continue }
                $parent = [System.IO.Path]::GetDirectoryName($target)
                if (-not [System.IO.Directory]::Exists($parent)) { [void][System.IO.Directory]::CreateDirectory($parent) }
                $inStream = $e.Open()
                try {
                    $outStream = [System.IO.File]::Create($target)
                    try { $inStream.CopyTo($outStream) } finally { $outStream.Dispose() }
                }
                finally { $inStream.Dispose() }
            }
            $ok = $true
        }
        catch { [NetUtil]::LastError = $_.Exception.Message }
        finally { if ($null -ne $archive) { $archive.Dispose() } }
        return $ok
    }
}

# Registry changes: every key must match an explicit allow-list, every change is logged, -DryRun changes nothing.
class RegEdit {
    # Two kinds of entries: "roots" (the key itself and everything below it may go) and
    # "containers" (only a named CHILD may go, never the container itself - an empty child
    # name must not be able to wipe e.g. the whole Uninstall key).
    static [bool] Allowed([string]$subKey) {
        if ([string]::IsNullOrWhiteSpace($subKey)) { return $false }
        $k = $subKey.Trim().TrimEnd([char]'\')
        if ($k.Contains('..') -or $k.Contains('/') -or $k.Contains('*')) { return $false }
        $ok = $false
        $roots = @(
            'SOFTWARE\Microsoft\Office\ClickToRun',
            'SOFTWARE\Microsoft\AppVISV'
        )
        $containers = @(
            'SOFTWARE\Classes\Installer\Products',
            'SOFTWARE\Classes\Installer\Features',
            'SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UserData\S-1-5-18\Products',
            'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall'
        )
        foreach ($r in $roots) {
            if ($k -ieq $r) { $ok = $true }
            if ($k.StartsWith($r + '\', [System.StringComparison]::OrdinalIgnoreCase)) { $ok = $true }
        }
        foreach ($c in $containers) {
            if ($k.StartsWith($c + '\', [System.StringComparison]::OrdinalIgnoreCase)) { $ok = $true }
        }
        return $ok
    }

    static [object] OpenBase([string]$view) {
        $v = [Microsoft.Win32.RegistryView]::Registry64
        if ($view -eq '32') { $v = [Microsoft.Win32.RegistryView]::Registry32 }
        return [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::LocalMachine, $v)
    }

    # Exports the key to a .reg file in the (access-restricted) work folder before it is deleted.
    static [bool] Backup([string]$view, [string]$subKey, [Ctx]$ctx) {
        $ok = $false
        try {
            $dir = [FsUtil]::EnsureDir([EnvUtil]::Join($ctx.WorkDir, ('backup-' + $ctx.Stamp)))
            $safe = [regex]::Replace($subKey, '[^A-Za-z0-9]+', '_')
            if ($safe.Length -gt 80) { $safe = $safe.Substring($safe.Length - 80) }
            $file = [EnvUtil]::Join($dir, ($view + '-' + $safe + '.reg'))
            $r = [NativeProc]::Run([NativeProc]::Sys32('reg.exe'), @('export', ('HKLM\' + $subKey), $file, '/y', ('/reg:' + $view)), 120)
            $ok = ($r.Ok() -and [System.IO.File]::Exists($file))
            if ($ok) { $ctx.Log.Info('backed up HKLM\' + $subKey + ' to ' + $file) }
            else { $ctx.Log.Warn('backup of HKLM\' + $subKey + ' failed: ' + $r.Combined()) }
        }
        catch { $ctx.Log.Warn('backup of HKLM\' + $subKey + ' failed: ' + $_.Exception.Message) }
        return $ok
    }

    static [bool] DeleteTree([string]$view, [string]$subKey, [Ctx]$ctx) {
        $done = $false
        if (-not [RegEdit]::Allowed($subKey)) {
            $ctx.Log.Warn('refused to touch a registry key outside the allow-list: ' + $subKey)
            return $false
        }
        if (-not [RegUtil]::KeyExists('HKLM', $view, $subKey)) { return $true }
        if ($ctx.DryRun) {
            [Ui]::Info('[dry-run] would back up, then delete HKLM\' + $subKey + '  (' + $view + '-bit view)')
            return $true
        }
        if (-not [RegEdit]::Backup($view, $subKey, $ctx)) {
            [Ui]::Warn('Not deleting HKLM\' + $subKey + ' because it could not be backed up first.')
            return $false
        }
        try {
            $base = [RegEdit]::OpenBase($view)
            try { $base.DeleteSubKeyTree($subKey, $false); $done = $true } finally { $base.Dispose() }
            $ctx.Log.Info('deleted registry key HKLM\' + $subKey + ' (' + $view + '-bit view)')
        }
        catch { $ctx.Log.Warn('could not delete HKLM\' + $subKey + ': ' + $_.Exception.Message) }
        return $done
    }

    static [bool] DeleteValue([string]$subKey, [string]$name, [Ctx]$ctx) {
        $done = $false
        if (-not [RegEdit]::Allowed($subKey)) { return $false }
        if ($ctx.DryRun) {
            [Ui]::Info('[dry-run] would delete value ' + $name + ' under HKLM\' + $subKey)
            return $true
        }
        try {
            $base = [RegEdit]::OpenBase('64')
            try {
                $k = $base.OpenSubKey($subKey, $true)
                if ($null -ne $k) {
                    try { $k.DeleteValue($name, $false); $done = $true } finally { $k.Dispose() }
                }
            }
            finally { $base.Dispose() }
            $ctx.Log.Info('deleted registry value ' + $name + ' under HKLM\' + $subKey)
        }
        catch { $ctx.Log.Warn('could not delete value ' + $name + ': ' + $_.Exception.Message) }
        return $done
    }
}

# Folder deletion with take-ownership fallback; never follows junctions; only paths on an allow-list.
class FsClean {
    static [bool] IsReparse([string]$path) {
        $r = $false
        try { $r = ((([System.IO.File]::GetAttributes($path)) -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) } catch { $r = $false }
        return $r
    }

    static [bool] Allowed([string]$path, [Ctx]$ctx) {
        $full = ''
        try { $full = [System.IO.Path]::GetFullPath($path).TrimEnd([char]'\') } catch { return $false }
        $roots = [System.Collections.Generic.List[string]]::new()
        $pf = [EnvUtil]::Get('ProgramFiles')
        $pf86 = [EnvUtil]::Get('ProgramFiles(x86)')
        $pd = [EnvUtil]::Get('ProgramData')
        $cf = [EnvUtil]::Get('CommonProgramFiles')
        foreach ($b in @($pf, $pf86)) {
            if ($b) {
                $roots.Add([EnvUtil]::Join($b, 'Microsoft Office'))
                $roots.Add([EnvUtil]::Join($b, 'Microsoft Office 15'))
            }
        }
        if ($cf) { $roots.Add([EnvUtil]::Join($cf, 'Microsoft Shared\ClickToRun')) }
        if ($pd) { $roots.Add([EnvUtil]::Join($pd, 'Microsoft\ClickToRun')) }
        # the work folder is only trusted when it is clearly the tool's own folder (never a drive root or a shared folder)
        if ($ctx.WorkDir) {
            $leaf = [System.IO.Path]::GetFileName($ctx.WorkDir.TrimEnd([char]'\'))
            if ($leaf -match '(?i)OfficeRescue') { $roots.Add($ctx.WorkDir) }
        }
        $ok = $false
        foreach ($r in $roots) {
            if ($r.Length -gt 0 -and $full -ieq $r.TrimEnd([char]'\')) { $ok = $true }
            if ($r.Length -gt 0 -and $full.StartsWith($r.TrimEnd([char]'\') + '\', [System.StringComparison]::OrdinalIgnoreCase)) { $ok = $true }
        }
        return $ok
    }

    # True when the folder is gone afterwards (or never existed).
    static [bool] DeleteDir([string]$path, [Ctx]$ctx) {
        if (-not [System.IO.Directory]::Exists($path)) { return $true }
        if (-not [FsClean]::Allowed($path, $ctx)) {
            $ctx.Log.Warn('refused to delete a folder outside the allow-list: ' + $path)
            return $false
        }
        if ([FsClean]::IsReparse($path)) {
            $ctx.Log.Warn('refused to delete a junction / symbolic link: ' + $path)
            return $false
        }
        if ($ctx.DryRun) {
            [Ui]::Info('[dry-run] would delete folder ' + $path)
            return $true
        }
        $gone = $false
        try { [System.IO.Directory]::Delete($path, $true); $gone = $true }
        catch { $ctx.Log.Warn('first delete attempt failed for ' + $path + ': ' + $_.Exception.Message) }
        if (-not $gone) {
            [void][NativeProc]::Run([NativeProc]::Sys32('icacls.exe'), @($path, '/setowner', '*S-1-5-32-544', '/t', '/c', '/q'), 300)
            [void][NativeProc]::Run([NativeProc]::Sys32('icacls.exe'), @($path, '/grant', '*S-1-5-32-544:(OI)(CI)F', '/t', '/c', '/q'), 300)
            try { [System.IO.Directory]::Delete($path, $true); $gone = $true }
            catch { $ctx.Log.Warn('second delete attempt failed for ' + $path + ': ' + $_.Exception.Message) }
        }
        if (-not $gone) {
            # last resort: move it out of the way so a fresh install is not blocked
            try {
                [System.IO.Directory]::Move($path, $path + '.old-' + [Fmt]::Stamp())
                $gone = $true
                $ctx.Log.Warn('could not delete, renamed instead: ' + $path)
            }
            catch { $ctx.Log.Warn('could not rename ' + $path + ': ' + $_.Exception.Message) }
        }
        if ($gone) { $ctx.Log.Info('removed folder ' + $path) }
        return $gone
    }
}

class ProcUtil {
    static [string[]] AppNames() {
        return [string[]]@('WINWORD', 'EXCEL', 'POWERPNT', 'OUTLOOK', 'ONENOTE', 'ONENOTEM', 'MSACCESS', 'MSPUB', 'VISIO', 'WINPROJ', 'lync', 'UcMapi', 'GROOVE')
    }

    # The names people know (Word, not WINWORD), each once, in the order given.
    static [string[]] Friendly([string[]]$processNames) {
        $map = @{ WINWORD = 'Word'; EXCEL = 'Excel'; POWERPNT = 'PowerPoint'; OUTLOOK = 'Outlook'; ONENOTE = 'OneNote'; ONENOTEM = 'OneNote'; MSACCESS = 'Access'; MSPUB = 'Publisher'; VISIO = 'Visio'; WINPROJ = 'Project'; LYNC = 'Skype for Business'; UCMAPI = 'Skype for Business'; GROOVE = 'OneDrive for Business' }
        $l = [System.Collections.Generic.List[string]]::new()
        if ($null -eq $processNames) { return $l.ToArray() }
        foreach ($n in $processNames) {
            $k = ([string]$n).ToUpperInvariant()
            $name = [string]$n
            if ($map.ContainsKey($k)) { $name = [string]$map[$k] }
            if (-not $l.Contains($name)) { $l.Add($name) }
        }
        return $l.ToArray()
    }

    static [string[]] ServiceNames() {
        return [string[]]@('OfficeClickToRun', 'OfficeC2RClient', 'IntegratedOffice', 'AppVShNotify')
    }

    static [string[]] Running([string[]]$names) {
        $l = [System.Collections.Generic.List[string]]::new()
        foreach ($p in @(Get-Process -Name $names -ErrorAction SilentlyContinue)) {
            if (-not $l.Contains([string]$p.ProcessName)) { $l.Add([string]$p.ProcessName) }
        }
        return $l.ToArray()
    }

    static [void] Kill([string[]]$names) {
        foreach ($p in @(Get-Process -Name $names -ErrorAction SilentlyContinue)) {
            try { $p.Kill() } catch { }
        }
    }
}

# Finds, downloads and verifies Microsoft's Office Deployment Tool (setup.exe).
class OdtManager {
    [Ctx] $Ctx
    [string] $SetupPath = ''
    [string] $Version = ''
    [int] $Build = 0

    OdtManager([Ctx]$ctx) { $this.Ctx = $ctx }

    hidden [bool] Accept([string]$candidate, [string]$target) {
        $ok = $false
        try {
            if ($candidate -ine $target) { Copy-Item -LiteralPath $candidate -Destination $target -Force -ErrorAction Stop }
            $err = [SigCheck]::Verify($target, $this.Ctx)
            if ($err.Length -eq 0) {
                $fvi = [System.Diagnostics.FileVersionInfo]::GetVersionInfo($target)
                $this.SetupPath = $target
                $this.Version = [string]$fvi.FileVersion
                $this.Build = [int]$fvi.FileBuildPart
                $ok = $true
            }
            else {
                [Ui]::Fail('Rejected ' + $candidate + ': ' + $err)
                $this.Ctx.Log.Warn('rejected setup.exe candidate: ' + $err)
            }
        }
        catch { $this.Ctx.Log.Warn('could not use setup.exe candidate: ' + $_.Exception.Message) }
        return $ok
    }

    hidden [string] FindDownloadUrl() {
        $url = ''
        $html = [NetUtil]::GetString('https://www.microsoft.com/en-us/download/details.aspx?id=49117', 40)
        if ($html) {
            $m = [regex]::Match($html, 'https://download\.microsoft\.com/download/[^"''\s<>]+?officedeploymenttool_[0-9\-]+\.exe')
            if ($m.Success) { $url = $m.Value }
        }
        return $url
    }

    # True when a verified setup.exe is ready in $this.SetupPath.
    [bool] Prepare() {
        $c = $this.Ctx
        $dir = [FsUtil]::EnsureDir([EnvUtil]::Join($c.WorkDir, 'odt'))
        $target = [EnvUtil]::Join($dir, 'setup.exe')

        if ($c.OdtPath) {
            $cand = $c.OdtPath
            if ([System.IO.Directory]::Exists($cand)) { $cand = [EnvUtil]::Join($cand, 'setup.exe') }
            if ([System.IO.File]::Exists($cand)) {
                if ($this.Accept($cand, $target)) { [Ui]::Ok('Using the Office Deployment Tool you supplied (' + $this.Version + ')'); return $true }
            }
            else { [Ui]::Warn('-OdtPath does not point to a setup.exe: ' + $c.OdtPath) }
        }
        if ([System.IO.File]::Exists($target)) {
            if ($this.Accept($target, $target)) { [Ui]::Ok('Using the cached Office Deployment Tool (' + $this.Version + ')'); return $true }
        }
        if ($c.DryRun) {
            [Ui]::Info('[dry-run] would download the Office Deployment Tool from Microsoft')
            return $false
        }

        # download: the self-extracting package from the Download Center, then the CDN bootstrapper as a fallback
        $pkg = [EnvUtil]::Join($dir, 'officedeploymenttool.exe')
        $url = $this.FindDownloadUrl()
        if ($url) {
            [Ui]::Step('Downloading the Office Deployment Tool')
            if ([NetUtil]::Download($url, $pkg, 180, 'ODT') -and ([SigCheck]::Verify($pkg, $c).Length -eq 0)) {
                $r = [NativeProc]::Run($pkg, @('/quiet', ('/extract:' + $dir)), 120)
                $c.Log.Info('ODT extractor exit code ' + [string]$r.ExitCode)
                $extracted = [EnvUtil]::Join($dir, 'setup.exe')
                if ([System.IO.File]::Exists($extracted) -and $this.Accept($extracted, $target)) {
                    try { [System.IO.File]::Delete($pkg) } catch { }
                    [Ui]::Ok('Office Deployment Tool ' + $this.Version + ' verified (Microsoft signature)')
                    return $true
                }
            }
        }
        [Ui]::Warn('Download Center route failed; trying the Office CDN bootstrapper')
        $cdn = [EnvUtil]::Join($dir, 'setup-cdn.exe')
        if ([NetUtil]::Download('https://officecdn.microsoft.com/pr/wsus/setup.exe', $cdn, 120, 'ODT (CDN)')) {
            if ($this.Accept($cdn, $target)) {
                try { [System.IO.File]::Delete($cdn) } catch { }
                [Ui]::Ok('Office setup bootstrapper ' + $this.Version + ' verified (Microsoft signature)')
                return $true
            }
        }
        $c.Log.Error('could not obtain the Office Deployment Tool: ' + [NetUtil]::LastError)
        [Ui]::Fail('Could not obtain the Office Deployment Tool.')
        [Ui]::Info('On any PC with internet, download it once (search "Office Deployment Tool"), run it to extract setup.exe,')
        [Ui]::Info('then re-run this tool with  -OdtPath <folder or setup.exe>.')
        return $false
    }

    # Writes the XML (UTF-8 without BOM) and returns the path.
    [string] WriteConfig([string]$name, [string]$xml) {
        $path = [EnvUtil]::Join($this.Ctx.WorkDir, $name)
        [System.IO.File]::WriteAllText($path, $xml, [System.Text.UTF8Encoding]::new($false))
        $this.Ctx.Log.Info('wrote configuration ' + $path)
        return $path
    }
}

enum PulseState {
    Starting
    Active
    Busy
    Waiting
    Quiet
    Stalled
}

# One finding of the failure analysis. Strength: 1 = possible, 2 = likely, 3 = shown by evidence from this run.
class Cause {
    [string] $Id = ''
    [string] $Title = ''
    [string] $Detail = ''
    [string] $Fix = ''
    [int] $Strength = 1
    [bool] $NoRetry = $false
    [bool] $Restart = $false

    Cause([string]$id, [int]$strength, [string]$title, [string]$detail, [string]$fix) {
        $this.Id = $id
        $this.Strength = $strength
        $this.Title = $title
        $this.Detail = $detail
        $this.Fix = $fix
    }

    [string] StrengthText() {
        if ($this.Strength -ge 3) { return 'shown by evidence from this run' }
        if ($this.Strength -eq 2) { return 'likely' }
        return 'possible'
    }
}

class Evidence {
    [WatchEvent[]] $Events = @()
    [LockHolder[]] $Lockers = @()
    [SecurityProduct[]] $Security = @()
    [SetupIssue[]] $Issues = @()
    [string] $LogPath = ''
    [long] $FreeSystem = -1
    [long] $FreeWork = -1
    [bool] $CdnChecked = $false
    [bool] $CdnOk = $true
    [string] $CdnError = ''
    [bool] $ProcAlive = $false
    [bool] $PendingReboot = $false
    [double] $DiskMBps = -1
    [double] $IdleSeconds = 0
}

# Gathers what is knowable about a stuck or failed run and ranks the causes. Everything it reports is
# evidence read from this PC during the run (disk events since the start, the program that holds a file,
# the setup log, free space, reachability); nothing is guessed from a single symptom.
class FailureAnalyzer {
    [Ctx] $Ctx
    [RunWatch] $Watch
    [string[]] $Roots = @()
    [string] $OwnLogDir = ''
    [string] $WorkDir = ''
    [datetime] $Since
    hidden [object] $SecurityCache = $null
    hidden [double] $SpeedCache = -2

    FailureAnalyzer([Ctx]$ctx, [RunWatch]$watch) {
        $this.Ctx = $ctx
        $this.Watch = $watch
        $this.Since = $watch.Since
        $this.WorkDir = $ctx.WorkDir
    }

    hidden [long] FreeBytes([string]$path) {
        try {
            $root = [System.IO.Path]::GetPathRoot($path)
            if ([string]::IsNullOrEmpty($root)) { return [long]-1 }
            return [long]([System.IO.DriveInfo]::new($root)).AvailableFreeSpace
        }
        catch { return [long]-1 }
        return [long]-1   # not reached; keeps every code path returning
    }

    [Evidence] Gather([bool]$procAlive, [double]$idleSeconds) {
        $ev = [Evidence]::new()
        $ev.ProcAlive = $procAlive
        $ev.IdleSeconds = $idleSeconds
        try { $ev.Events = $this.Watch.Events() } catch { $this.Ctx.Log.Warn('evidence: events: ' + $_.Exception.Message) }
        try { $ev.Lockers = [LockFinder]::Find($this.Roots, 300) } catch { $this.Ctx.Log.Warn('evidence: lock search: ' + $_.Exception.Message) }
        try {
            if ($null -eq $this.SecurityCache) { $this.SecurityCache = [SecurityScan]::new($this.Ctx).Run() }
            $ev.Security = [SecurityProduct[]]$this.SecurityCache
        }
        catch { $this.Ctx.Log.Warn('evidence: security scan: ' + $_.Exception.Message) }
        $ev.FreeSystem = $this.FreeBytes([EnvUtil]::Get('SystemDrive') + '\')
        if ($this.WorkDir) { $ev.FreeWork = $this.FreeBytes($this.WorkDir) }
        $http = [NetUtil]::HttpProbe('https://officecdn.microsoft.com/', 8000)
        $ev.CdnChecked = $true
        $ev.CdnOk = [bool]$http.Answered
        $ev.CdnError = [string]$http.Error
        $ev.LogPath = [SetupLog]::Newest([SetupLog]::Dirs($this.OwnLogDir), $this.Since.AddMinutes(-2), $this.OwnLogDir)
        $ev.Issues = [SetupLog]::Issues($ev.LogPath, 6)
        $ev.PendingReboot = [RegUtil]::KeyExists('HKLM', '64', 'SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending') -or [RegUtil]::KeyExists('HKLM', '64', 'SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired')
        if ($idleSeconds -ge 120 -and $this.WorkDir) {
            if ($this.SpeedCache -lt -1) { $this.SpeedCache = [DiskSpeed]::Measure($this.WorkDir, 16) }
            $ev.DiskMBps = $this.SpeedCache
        }
        return $ev
    }

    static [bool] IsOfficeOwn([string]$app) {
        return [bool]($app -match '(?i)^(setup|OfficeClickToRun|OfficeC2RClient|IntegratedOffice|AppVShNotify|msiexec|TrustedInstaller|svchost|System|explorer|OfficeSvcMgr|Microsoft Office Click-to-Run|WINWORD|EXCEL|POWERPNT|OUTLOOK|ONENOTE)')
    }

    [Cause[]] Analyze([Evidence]$ev, [string]$phase, [bool]$stalled) {
        $list = [System.Collections.Generic.List[Cause]]::new()
        $sharing = $false
        foreach ($i in $ev.Issues) {
            if ($i.Code -match '0x80070020|\(32\)') { $sharing = $true }
        }

        $sysDisk = [DiskEvents]::SystemDisk()
        $workDisk = -1
        if ($this.WorkDir.Length -ge 2 -and $this.WorkDir[1] -eq [char]':') { $workDisk = [DiskEvents]::DiskOfDrive($this.WorkDir.Substring(0, 1)) }
        $disk = [System.Collections.Generic.List[WatchEvent]]::new()
        foreach ($w in $ev.Events) {
            if ($w.Kind -eq 'FileSystem') { $disk.Add($w); continue }
            if ($w.Kind -ne 'Disk') { continue }
            if ([DiskEvents]::Counts($w.Disk, $sysDisk) -or ($workDisk -ge 0 -and $w.Disk -eq $workDisk)) { $disk.Add($w) }
        }
        if ($disk.Count -gt 0) {
            $first = $disk[0].Line()
            $c = [Cause]::new('DISK.ERRORS', 3, 'Windows logged disk errors while this was running', ([string]$disk.Count + ' disk or file-system error event(s) appeared since the run started, for example: ' + $first + '. This points at the drive, its cable or its controller, not at the network or at Office.'), 'Back up your important files now. Run "chkdsk C: /scan" and check the drive health in the report (SMART). If the system drive is the faulty one, replace it; if only the work folder drive is faulty, choose another drive for the work folder.')
            $c.NoRetry = $true
            $list.Add($c)
        }
        $hw = @($ev.Events | Where-Object { $_.Kind -eq 'Hardware' })
        if ($hw.Count -gt 0) {
            $c = [Cause]::new('HARDWARE.WHEA', 3, 'Windows reported a hardware error while this was running', ([string]$hw.Count + ' hardware error event(s) since the run started, for example: ' + $hw[0].Line() + '. Memory, processor or the motherboard are involved.'), 'Run the Windows Memory Diagnostic, update the BIOS and chipset drivers, and check cooling. Repeated errors need a technician.')
            $c.NoRetry = $true
            $list.Add($c)
        }
        $crash = @($ev.Events | Where-Object { $_.Kind -eq 'Crash' })
        if ($crash.Count -gt 0) {
            $list.Add([Cause]::new('SETUP.CRASH', 2, 'A setup program crashed', ('Windows recorded a crash of the installer since the run started: ' + $crash[0].Line()), 'Restart Windows and run again. If it repeats, run the diagnosis and send the report.'))
        }

        foreach ($p in $ev.Security) {
            if ($p.Microsoft -or -not $p.Running) { continue }
            $held = $false
            foreach ($h in $ev.Lockers) {
                foreach ($pn in $p.Processes) { if ($h.App -like ($pn + '*')) { $held = $true } }
                foreach ($sv in $p.Services) { if ($h.Service -ieq $sv) { $held = $true } }
            }
            $strength = 2
            if ($held -or ($sharing -and ($p.SelfProtected -or $p.Unwanted))) { $strength = 3 }
            if ($p.Unwanted -or $p.SelfProtected) {
                $detail = $p.Name + ' is running'
                if (-not $p.Registered) { $detail = $detail + ' and Windows does not list it as an antivirus, so most tools cannot see it' }
                if ($p.SelfProtected) { $detail = $detail + '. It protects itself from being stopped, even by an administrator' }
                $detail = $detail + '.'
                if ($held) { $detail = $detail + ' It holds Office installer files open right now.' }
                elseif ($sharing) { $detail = $detail + ' The setup log reports a sharing violation (error 32), which is what this kind of program causes.' }
                if ($p.Note) { $detail = $detail + ' ' + $p.Note }
                $fix = 'Uninstall ' + $p.Name + ' with its own uninstaller or from Settings > Apps, restart Windows, then run OfficeRescue again. Stopping it from Task Manager does not work for self-protected software.'
                $c = [Cause]::new('SECURITY.BLOCK', $strength, ($p.Name + ' is blocking the installer'), $detail, $fix)
                $c.NoRetry = ($strength -ge 3)
                $list.Add($c)
            }
            elseif ($held -or $sharing) {
                $detail = $p.Name + ' is running and scans every file the installer writes.'
                if ($held) { $detail = $p.Name + ' holds Office installer files open right now.' }
                $c = [Cause]::new('SECURITY.SCAN', $strength, ($p.Name + ' may be in the way'), $detail, ('Pause real-time protection of ' + $p.Name + ' (or add the Office and work folders as exclusions), run again, then switch it back on. If it is managed by your employer, ask your IT team.'))
                $list.Add($c)
            }
        }

        $others = [System.Collections.Generic.List[string]]::new()
        foreach ($h in $ev.Lockers) {
            if ([FailureAnalyzer]::IsOfficeOwn($h.App)) { continue }
            $known = $false
            foreach ($p in $ev.Security) { foreach ($pn in $p.Processes) { if ($h.App -like ($pn + '*')) { $known = $true } } }
            if (-not $known) { $others.Add($h.Label()) }
        }
        if ($others.Count -gt 0) {
            $names = ($others.ToArray() | Select-Object -First 4) -join ', '
            $list.Add([Cause]::new('LOCK.HOLDER', 3, 'Another program holds Office files open', ('Windows Restart Manager shows these programs using files the installer needs: ' + $names + '.'), 'Close those programs (or end them in Task Manager), then run again. If they come back by themselves, restart Windows first.'))
        }

        $gb = [long]1073741824
        $lowSys = ($ev.FreeSystem -ge 0 -and $ev.FreeSystem -lt (2 * $gb))
        $lowWork = ($ev.FreeWork -ge 0 -and $ev.FreeWork -lt $gb)
        if ($lowSys -or $lowWork) {
            $what = 'The system drive has only ' + [Fmt]::Bytes([double]$ev.FreeSystem) + ' free.'
            if ($lowWork -and -not $lowSys) { $what = 'The work folder drive has only ' + [Fmt]::Bytes([double]$ev.FreeWork) + ' free.' }
            $c = [Cause]::new('SPACE.LOW', 3, 'The disk is almost full', ($what + ' Office needs several gigabytes for the download and the install.'), 'Free space (Settings > System > Storage > Temporary files), or choose a work folder on another drive, then run again.')
            $c.NoRetry = $true
            $list.Add($c)
        }

        if ($ev.CdnChecked -and -not $ev.CdnOk -and ($phase -eq 'download' -or $phase -eq 'install' -or $stalled)) {
            $e = $ev.CdnError
            if ([string]::IsNullOrEmpty($e)) { $e = 'no answer' }
            $list.Add([Cause]::new('NET.CDN', 3, 'Microsoft''s Office download servers are not reachable', ('A direct test of officecdn.microsoft.com failed (' + $e + '). The cause is on the network path: a VPN, a proxy, a firewall, DNS, or no connection.'), 'Disconnect any VPN, check the proxy settings, try another network (for example a phone hotspot), then run again.'))
        }

        if ($ev.DiskMBps -ge 0 -and $ev.DiskMBps -lt 5) {
            $list.Add([Cause]::new('DISK.SLOW', 2, 'The drive is extremely slow', ('A short write test ran at only ' + [string]$ev.DiskMBps + ' MB/s (a healthy drive does 50 MB/s or more). Office writes several gigabytes, so this alone can make setup look stuck.'), 'Close other programs that use the disk, check the drive health in the report, and consider an SSD. A drive this slow is often a failing drive.'))
        }

        if ($ev.PendingReboot) {
            $c = [Cause]::new('REBOOT.PENDING', 2, 'Windows is waiting for a restart', 'An earlier installation or update asked for a restart that did not happen yet, which can block new installs.', 'Restart Windows, then run OfficeRescue again.')
            $c.Restart = $true
            $list.Add($c)
        }

        $coded = $false
        foreach ($c in $list) { if ($c.Strength -ge 3) { $coded = $true } }
        foreach ($i in $ev.Issues) {
            $s = 2
            if ($coded) { $s = 1 }
            $c = [Cause]::new('LOG.ERROR', $s, ('Setup reported error ' + $i.Code), $i.Text, '')
            $list.Add($c)
        }

        if ($stalled -and $list.Count -eq 0) {
            $detail = 'Setup is running but nothing has changed on the disk, in its log or in its own activity'
            if (-not $ev.ProcAlive) { $detail = 'The setup program is no longer running and left no result' }
            $list.Add([Cause]::new('IDLE.UNKNOWN', 1, 'No cause could be proven', ($detail + ', and no disk error, lock, low space or network problem was found.'), 'Restart Windows and run again. If it repeats, run the diagnosis (it checks the drive and the installer state in depth) and send the report.'))
        }

        $sorted = @($list | Sort-Object -Property @{ Expression = { $_.Strength }; Descending = $true })
        $res = [System.Collections.Generic.List[Cause]]::new()
        foreach ($c in $sorted) { $res.Add($c) }
        return $res.ToArray()
    }

    static [void] Publish([Cause[]]$causes) {
        foreach ($c in $causes) {
            [EventBus]::Emit('cause', @{ id = $c.Id; strength = $c.Strength; title = $c.Title; detail = $c.Detail; fix = $c.Fix; noRetry = $c.NoRetry; restart = $c.Restart })
            $line = $c.Title + '  [' + $c.StrengthText() + ']'
            if ($c.Strength -ge 3) { [Ui]::Fail($line) } else { [Ui]::Warn($line) }
            if ($c.Detail) { [Ui]::Info('why: ' + $c.Detail) }
            if ($c.Fix) { [Ui]::Info('fix: ' + $c.Fix) }
        }
    }
}

class RunOutcome {
    [bool] $Started = $false
    [int] $ExitCode = -1
    [bool] $Stalled = $false
    [bool] $TimedOut = $false
    [bool] $Cancelled = $false
    [double] $Seconds = 0
    [string] $Error = ''
    [Cause[]] $Causes = @()
    [string] $LogPath = ''

    [bool] Ok() {
        $good = ($this.ExitCode -eq 0 -or $this.ExitCode -eq 3010)
        return ($this.Started -and (-not $this.Stalled) -and (-not $this.TimedOut) -and (-not $this.Cancelled) -and $good)
    }

    [bool] RebootNeeded() { return ($this.ExitCode -eq 3010) }

    [bool] NoRetry() {
        foreach ($c in $this.Causes) { if ($c.NoRetry -and $c.Strength -ge 3) { return $true } }
        return $false
    }

    [Cause] Top() {
        if ($this.Causes.Length -gt 0) { return $this.Causes[0] }
        return $null
    }

    [string] Describe() {
        $t = ''
        if (-not $this.Started) { $t = 'did not start: ' + $this.Error }
        elseif ($this.Cancelled) { $t = 'cancelled by you' }
        elseif ($this.Stalled) { $t = 'no sign of activity, stopped by the tool' }
        elseif ($this.TimedOut) { $t = 'time limit reached, stopped by the tool' }
        elseif ($this.ExitCode -eq 0) { $t = 'finished ok' }
        elseif ($this.ExitCode -eq 3010) { $t = 'finished ok, a restart is required' }
        else { $t = 'exit code ' + [string]$this.ExitCode + '. ' + [Hresult]::Describe([string]$this.ExitCode) }
        return $t
    }
}

class PulseSample {
    [datetime] $At = [datetime]::Now
    [long] $Bytes = 0
    [long] $Files = 0
    [long] $NewestTicks = 0
    [long] $LogBytes = 0
    [long] $LogTicks = 0
    [long] $IoBytes = 0
    [double] $CpuMs = 0
    [int] $Procs = 0
}

# Reads every sign of life of a running installer: the watched folders, the log files and the
# read/write/CPU counters of the setup processes.
class PulseSampler {
    [string[]] $WatchDirs
    [string] $OwnLogDir
    [string[]] $ProcNames
    [datetime] $Start
    [int] $Ticks = 0
    hidden [long] $HeavyBytes = 0
    hidden [long] $HeavyFiles = 0
    hidden [long] $HeavyNewest = 0
    hidden [string] $Filter = ''

    PulseSampler([string[]]$watchDirs, [string]$logDir, [string[]]$procNames) {
        $this.WatchDirs = $watchDirs
        $this.OwnLogDir = $logDir
        $this.ProcNames = $procNames
        $this.Start = [datetime]::Now
        $parts = [System.Collections.Generic.List[string]]::new()
        foreach ($n in $procNames) { $parts.Add("Name='" + $n.Replace("'", '') + ".exe'") }
        $this.Filter = ($parts.ToArray() -join ' OR ')
    }

    static [bool] IsOurProcess([string]$name, [string]$cmd, [string]$path) {
        if ($name -ine 'setup.exe') { return $true }
        if ($cmd -match '(?i)/(configure|download|packager|customize)') { return $true }
        if ($path -match '(?i)OfficeRescue|ClickToRun|Microsoft Office') { return $true }
        return $false
    }

    hidden [void] ScanFolders([PulseSample]$s) {
        if (($this.Ticks % 3) -eq 1 -or $this.Ticks -le 1) {
            $bytes = [long]0
            $files = [long]0
            $newest = [long]0
            foreach ($d in $this.WatchDirs) {
                if ([string]::IsNullOrEmpty($d)) { continue }
                $m = [FsUtil]::Measure($d, 30000, 2)
                $bytes += [long]$m.Bytes
                $files += [long]$m.Files
                if ([long]$m.NewestTicks -gt $newest) { $newest = [long]$m.NewestTicks }
            }
            $this.HeavyBytes = $bytes
            $this.HeavyFiles = $files
            $this.HeavyNewest = $newest
        }
        $s.Bytes = $this.HeavyBytes
        $s.Files = $this.HeavyFiles
        $s.NewestTicks = $this.HeavyNewest
    }

    hidden [void] ScanLogs([PulseSample]$s) {
        $cut = $this.Start.AddMinutes(-2).ToUniversalTime()
        foreach ($d in [SetupLog]::Dirs($this.OwnLogDir)) {
            if ([string]::IsNullOrEmpty($d) -or -not [System.IO.Directory]::Exists($d)) { continue }
            $n = 0
            try {
                foreach ($f in [System.IO.Directory]::EnumerateFiles($d, '*.log')) {
                    $n++
                    if ($n -gt 3000) { break }
                    try {
                        $fi = [System.IO.FileInfo]::new($f)
                        if ($fi.LastWriteTimeUtc -lt $cut) { continue }
                        if ($d -ne $this.OwnLogDir -and -not [SetupLog]::LooksLikeSetupLog($fi.Name)) { continue }
                        $s.LogBytes += $fi.Length
                        $tk = $fi.LastWriteTimeUtc.Ticks
                        if ($tk -gt $s.LogTicks) { $s.LogTicks = $tk }
                    }
                    catch { }
                }
            }
            catch { }
        }
    }

    hidden [void] ScanProcesses([PulseSample]$s) {
        if ($this.Filter.Length -eq 0) { return }
        foreach ($r in [CimUtil]::Query('Win32_Process', '', $this.Filter)) {
            if (-not [PulseSampler]::IsOurProcess([string]$r.Name, [string]$r.CommandLine, [string]$r.ExecutablePath)) { continue }
            $s.Procs++
            try {
                $s.IoBytes += [long]$r.ReadTransferCount + [long]$r.WriteTransferCount
                $s.CpuMs += ([double]$r.KernelModeTime + [double]$r.UserModeTime) / 10000.0
            }
            catch { }
        }
    }

    [PulseSample] Take() {
        $this.Ticks++
        $s = [PulseSample]::new()
        $this.ScanFolders($s)
        $this.ScanLogs($s)
        $this.ScanProcesses($s)
        return $s
    }
}

# Turns the stream of samples into one honest state: Active (data is moving), Busy (setup is working but
# not writing, for example checking files), Waiting (nothing new for under two minutes, normal between steps)
# and Quiet (no sign at all for longer than that, which starts the investigation).
class Pulse {
    [PulseSample] $Prev
    [datetime] $StartedAt = [datetime]::Now
    [datetime] $LastSign = [datetime]::Now
    [datetime] $LastData = [datetime]::Now
    [PulseState] $State = [PulseState]::Starting
    [double] $RateBps = 0
    [double] $IoBps = 0
    [string] $Why = 'starting'
    [int] $QuietSeconds = 120
    hidden [System.Collections.Generic.List[long]] $WinTicks = [System.Collections.Generic.List[long]]::new()
    hidden [System.Collections.Generic.List[long]] $WinBytes = [System.Collections.Generic.List[long]]::new()

    Pulse([int]$quietSeconds) { $this.QuietSeconds = $quietSeconds }

    [double] IdleSeconds([datetime]$now) { return [Math]::Max(0, ($now - $this.LastSign).TotalSeconds) }

    [PulseState] Update([PulseSample]$s) {
        $now = $s.At
        if ($null -eq $this.Prev) {
            $this.Prev = $s
            $this.LastSign = $now
            $this.LastData = $now
            $this.StartedAt = $now
            $this.WinTicks.Add($now.Ticks)
            $this.WinBytes.Add($s.Bytes)
            $this.State = [PulseState]::Starting
            return $this.State
        }
        $p = $this.Prev
        $dt = ($now - $p.At).TotalSeconds
        if ($dt -lt 0.2) { $dt = 0.2 }
        $dio = $s.IoBytes - $p.IoBytes
        if ($dio -lt 0) { $dio = 0 }
        $this.IoBps = $dio / $dt
        $data = (($s.Bytes -ne $p.Bytes) -or ($s.Files -ne $p.Files) -or ($s.NewestTicks -gt $p.NewestTicks))
        if ($data) {
            $this.LastData = $now
            $this.LastSign = $now
            $this.Why = 'files are being written'
        }
        elseif ($dio -ge 65536) {
            $this.LastSign = $now
            $this.Why = 'setup is reading and checking files'
        }
        elseif (($s.CpuMs - $p.CpuMs) -ge 100) {
            $this.LastSign = $now
            $this.Why = 'setup is working (processor time)'
        }
        elseif (($s.LogBytes -ne $p.LogBytes) -or ($s.LogTicks -gt $p.LogTicks)) {
            $this.LastSign = $now
            $this.Why = 'setup is writing its log'
        }
        elseif ($s.Procs -ne $p.Procs) {
            $this.LastSign = $now
            $this.Why = 'a setup process started or ended'
        }

        $this.WinTicks.Add($now.Ticks)
        $this.WinBytes.Add($s.Bytes)
        while ($this.WinTicks.Count -gt 2 -and (($now.Ticks - $this.WinTicks[0]) -gt 200000000)) {
            $this.WinTicks.RemoveAt(0)
            $this.WinBytes.RemoveAt(0)
        }
        $span = ($now.Ticks - $this.WinTicks[0]) / 10000000.0
        if ($span -ge 3) {
            $d = $s.Bytes - $this.WinBytes[0]
            if ($d -lt 0) { $d = 0 }
            $this.RateBps = $d / $span
        }
        else { $this.RateBps = 0 }

        $sinceStart = ($now - $this.StartedAt).TotalSeconds
        $sinceData = ($now - $this.LastData).TotalSeconds
        $idle = $this.IdleSeconds($now)
        if ($idle -gt $this.QuietSeconds) { $this.State = [PulseState]::Quiet }
        elseif ($sinceStart -lt 12) { $this.State = [PulseState]::Starting }
        elseif ($sinceData -le 30) { $this.State = [PulseState]::Active }
        elseif ($idle -le 30) { $this.State = [PulseState]::Busy }
        else { $this.State = [PulseState]::Waiting }
        $this.Prev = $s
        return $this.State
    }

    static [string] Label([PulseState]$st) {
        if ($st -eq [PulseState]::Active) { return 'working: data is moving' }
        if ($st -eq [PulseState]::Busy) { return 'working: checking files' }
        if ($st -eq [PulseState]::Waiting) { return 'waiting: nothing new for a moment' }
        if ($st -eq [PulseState]::Quiet) { return 'quiet: no activity' }
        if ($st -eq [PulseState]::Stalled) { return 'stuck' }
        return 'starting'
    }
}

# Runs a long installer and keeps the person informed: a live state, the evidence behind it, and,
# when nothing moves, a diagnosis that names the cause.
class Monitor {
    static [void] Stop([Ctx]$ctx, [object]$proc) {
        try { [NativeProc]::KillTree([int]$proc.Id) } catch { }
        [ProcUtil]::Kill([ProcUtil]::ServiceNames())
        $ctx.Log.Warn('stopped the installer processes (stall, cancel or time limit)')
    }

    static [string] Phase([string]$label) {
        $l = $label.ToLower()
        if ($l -match 'download') { return 'download' }
        if ($l -match 'remov|scrub') { return 'clean' }
        return 'install'
    }

    static [void] Report([Ctx]$ctx, [string]$label, [Pulse]$pulse, [PulseSample]$s, [System.Diagnostics.Stopwatch]$sw) {
        $now = $s.At
        $idle = $pulse.IdleSeconds($now)
        [EventBus]::Emit('pulse', @{
                label = $label
                state = [string]$pulse.State
                text = [Pulse]::Label($pulse.State)
                why = $pulse.Why
                elapsed = [Math]::Round($sw.Elapsed.TotalSeconds, 0)
                bytes = $s.Bytes
                files = $s.Files
                rate = [Math]::Round($pulse.RateBps, 0)
                io = [Math]::Round($pulse.IoBps, 0)
                idle = [Math]::Round($idle, 0)
                procs = $s.Procs
            })
        $line = $label + ': ' + [Fmt]::Dur($sw.Elapsed.TotalSeconds) + ' | ' + [Pulse]::Label($pulse.State)
        if ($s.Bytes -gt 0) { $line = $line + ' | ' + [Fmt]::Bytes([double]$s.Bytes) }
        if ($pulse.RateBps -ge 1024) { $line = $line + ' (' + [Fmt]::Bytes($pulse.RateBps) + '/s)' }
        $line = $line + ' | last sign ' + [Fmt]::Dur($idle) + ' ago'
        [Ui]::Progress($line)
    }

    static [RunOutcome] Run([Ctx]$ctx, [string]$exe, [string[]]$argv, [string]$label, [string[]]$watchDirs, [string]$logDir, [string[]]$procNames, [int]$maxMinutes) {
        $o = [RunOutcome]::new()
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $p = $null
        $phase = [Monitor]::Phase($label)
        try {
            $ctx.Log.Info('run: ' + $exe + ' ' + [NativeProc]::JoinArgs($argv))
            $psi = New-Object System.Diagnostics.ProcessStartInfo
            $psi.FileName = $exe
            $psi.Arguments = [NativeProc]::JoinArgs($argv)
            $psi.UseShellExecute = $false
            $psi.WorkingDirectory = [System.IO.Path]::GetDirectoryName($exe)
            $p = [System.Diagnostics.Process]::Start($psi)
            $o.Started = $true

            $quiet = [Math]::Max(60, [Math]::Min(180, [int](($ctx.StallMinutes * 60) / 3)))
            $sampler = [PulseSampler]::new($watchDirs, $logDir, $procNames)
            $pulse = [Pulse]::new($quiet)
            $watch = [RunWatch]::new($ctx)
            $analyzer = [FailureAnalyzer]::new($ctx, $watch)
            $analyzer.Roots = $watchDirs
            $analyzer.OwnLogDir = $logDir
            $nextProbe = [datetime]::MaxValue
            $finished = $false
            $last = $null
            while (-not $finished) {
                if ($p.WaitForExit(2000)) { $finished = $true; continue }
                if ($ctx.Cancelled()) { $o.Cancelled = $true; break }
                $s = $sampler.Take()
                $state = $pulse.Update($s)
                $last = $s
                [Monitor]::Report($ctx, $label, $pulse, $s, $sw)
                $idle = $pulse.IdleSeconds($s.At)

                if ($state -eq [PulseState]::Quiet -and [datetime]::Now -ge $nextProbe) {
                    [Ui]::EndProgress()
                    $ev = $analyzer.Gather($true, $idle)
                    $o.Causes = $analyzer.Analyze($ev, $phase, $false)
                    $o.LogPath = $ev.LogPath
                    [FailureAnalyzer]::Publish($o.Causes)
                    $nextProbe = [datetime]::Now.AddSeconds(90)
                }
                elseif ($state -eq [PulseState]::Quiet -and $nextProbe -eq [datetime]::MaxValue) {
                    $nextProbe = [datetime]::Now
                }
                elseif ($state -ne [PulseState]::Quiet) { $nextProbe = [datetime]::MaxValue }

                if ($idle -ge ($ctx.StallMinutes * 60)) {
                    [Ui]::EndProgress()
                    $wait = $false
                    if ($ctx.Interactive -and (-not $ctx.Yes) -and (-not $ctx.Silent) -and (-not [EventBus]::Enabled)) {
                        $wait = [Ui]::Confirm(('No sign of activity for ' + [string][int]($idle / 60) + ' minutes. Keep waiting?'), $false, $true)
                    }
                    if ($wait) { $pulse.LastSign = [datetime]::Now }
                    else {
                        $o.Stalled = $true
                        $pulse.State = [PulseState]::Stalled
                        break
                    }
                }
                if ($sw.Elapsed.TotalMinutes -ge $maxMinutes) { $o.TimedOut = $true; break }
            }
            [Ui]::EndProgress()
            if ($finished) { $o.ExitCode = $p.ExitCode }
            else {
                if ($o.Stalled -or $o.TimedOut) {
                    $idleNow = 0
                    if ($null -ne $last) { $idleNow = $pulse.IdleSeconds($last.At) }
                    $ev2 = $analyzer.Gather((-not $p.HasExited), $idleNow)
                    $o.Causes = $analyzer.Analyze($ev2, $phase, $true)
                    $o.LogPath = $ev2.LogPath
                    [FailureAnalyzer]::Publish($o.Causes)
                }
                [Monitor]::Stop($ctx, $p)
            }
        }
        catch { $o.Error = $_.Exception.Message; $ctx.Log.Error('monitor failed: ' + $o.Error) }
        finally {
            if ($null -ne $p) { $p.Dispose() }
            $sw.Stop()
            $o.Seconds = [Math]::Round($sw.Elapsed.TotalSeconds, 1)
        }
        $ctx.Log.Info($label + ' -> ' + $o.Describe() + ' after ' + [Fmt]::Dur($o.Seconds))
        return $o
    }
}

class SaraRunner {
    [Ctx] $Ctx

    SaraRunner([Ctx]$ctx) { $this.Ctx = $ctx }

    hidden [string] FindExe([string]$dir) {
        $found = ''
        $hit = @(Get-ChildItem -Path $dir -Recurse -Filter '*.exe' -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '^(GetHelpCmd|SaRACmd)\.exe$' } | Select-Object -First 1)
        if ($hit.Count -gt 0) { $found = [string]$hit[0].FullName }
        return $found
    }

    # Path of the verified command-line tool, or '' when it cannot be obtained.
    [string] Prepare() {
        $c = $this.Ctx
        $dir = [FsUtil]::EnsureDir([EnvUtil]::Join($c.WorkDir, 'sara'))
        $exe = $this.FindExe($dir)
        if ($exe.Length -eq 0) {
            if ($c.DryRun) { [Ui]::Info('[dry-run] would download Microsoft SaRA (aka.ms/SaRA_EnterpriseVersionFiles)'); return '' }
            $zip = [EnvUtil]::Join($dir, 'sara.zip')
            [Ui]::Step('Downloading Microsoft Support and Recovery Assistant (command-line)')
            if (-not [NetUtil]::Download('https://aka.ms/SaRA_EnterpriseVersionFiles', $zip, 300, 'SaRA')) {
                [Ui]::Warn('Could not download SaRA: ' + [NetUtil]::LastError)
                return ''
            }
            if (-not [ZipUtil]::Extract($zip, $dir)) {
                [Ui]::Warn('Could not unpack SaRA: ' + [NetUtil]::LastError)
                return ''
            }
            $exe = $this.FindExe($dir)
        }
        if ($exe.Length -gt 0) {
            $err = [SigCheck]::Verify($exe, $c)
            if ($err.Length -gt 0) {
                [Ui]::Fail('SaRA tool rejected: ' + $err)
                return ''
            }
        }
        else { [Ui]::Warn('The SaRA package did not contain the command-line tool.') }
        return $exe
    }

    hidden [bool] Busy([string]$logs) {
        foreach ($q in @(Get-Process -ErrorAction SilentlyContinue)) {
            if ([string]$q.ProcessName -match '(?i)^(GetHelp|SaRA|OffScrub|OfficeScrub)') { return $true }
        }
        if ([System.IO.Directory]::Exists($logs)) {
            $cut = [datetime]::UtcNow.AddSeconds(-45)
            try {
                foreach ($f in [System.IO.Directory]::EnumerateFiles($logs, '*', [System.IO.SearchOption]::AllDirectories)) {
                    if (([System.IO.FileInfo]::new($f)).LastWriteTimeUtc -gt $cut) { return $true }
                }
            }
            catch { }
        }
        return $false
    }

    # The command returns quickly and the scrub keeps working in the background, so wait for it explicitly.
    hidden [void] WaitForScrub([string]$logs) {
        $c = $this.Ctx
        $start = [datetime]::Now
        $quietSince = [datetime]::MinValue
        $seenBusy = $false
        while (([datetime]::Now - $start).TotalMinutes -lt 20) {
            if ($c.Cancelled()) { return }
            if ($this.Busy($logs)) { $quietSince = [datetime]::MinValue; $seenBusy = $true }
            else {
                if ($quietSince -eq [datetime]::MinValue) { $quietSince = [datetime]::Now }
                $limit = 45
                if (-not $seenBusy) { $limit = 120 }
                if (([datetime]::Now - $quietSince).TotalSeconds -ge $limit) { break }
            }
            $secs = ([datetime]::Now - $start).TotalSeconds
            [EventBus]::Emit('pulse', @{ label = 'Office scrubber (SaRA)'; state = 'Busy'; text = 'working: Microsoft scrubber runs in the background'; why = 'the scrubber is working'; elapsed = [Math]::Round($secs, 0); bytes = 0; files = 0; rate = 0; io = 0; idle = 0; procs = 0 })
            [Ui]::Progress('Office scrubber (SaRA): working in the background, ' + [Fmt]::Dur($secs))
            Start-Sleep -Seconds 3
        }
        [Ui]::EndProgress()
    }

    [RunOutcome] Scrub([string]$exe) {
        $c = $this.Ctx
        $logs = [FsUtil]::EnsureDir([EnvUtil]::Join($c.WorkDir, 'sara-logs'))
        $argv = [string[]]@('-S', 'OfficeScrubScenario', '-AcceptEula', '-LogFolder', $logs)
        $names = [string[]]@('GetHelpCmd', 'SaRACmd', 'OfficeClickToRun', 'msiexec')
        $out = [Monitor]::Run($c, $exe, $argv, 'Office scrubber (SaRA)', [string[]]@(), $logs, $names, 60)
        if ($out.Started -and -not $out.Cancelled) { $this.WaitForScrub($logs) }
        return $out
    }
}

class CleanResult {
    [bool] $Declined = $false
    [bool] $Clean = $false
    [bool] $NeedsReboot = $false
    [string[]] $Remaining = @()
    [string[]] $Actions = @()
}

class Cleaner {
    [Ctx] $Ctx
    [OfficeState] $State
    [OdtManager] $Odt
    # false while clearing a failed install attempt: that reset is not what the person asked for
    [bool] $Reporting = $true

    Cleaner([Ctx]$ctx, [OfficeState]$state, [OdtManager]$odt) {
        $this.Ctx = $ctx
        $this.State = $state
        $this.Odt = $odt
    }

    # What an option did, for the "Your options" list; only for the removal the person started.
    hidden [void] Tell([string]$text) {
        if ($this.Reporting) { [Ui]::Choice($text) } else { $this.Ctx.Log.Info($text) }
    }

    hidden [bool] Traces() {
        $this.State.Refresh()
        return $this.State.HasOffice()
    }

    hidden [string[]] KnownDirs() {
        $l = [System.Collections.Generic.List[string]]::new()
        $pf = [EnvUtil]::Get('ProgramFiles')
        $pf86 = [EnvUtil]::Get('ProgramFiles(x86)')
        $pd = [EnvUtil]::Get('ProgramData')
        $cf = [EnvUtil]::Get('CommonProgramFiles')
        foreach ($b in @($pf, $pf86)) {
            if ($b) {
                $l.Add([EnvUtil]::Join($b, 'Microsoft Office'))
                $l.Add([EnvUtil]::Join($b, 'Microsoft Office 15'))
            }
        }
        if ($cf) { $l.Add([EnvUtil]::Join($cf, 'Microsoft Shared\ClickToRun')) }
        if ($pd) { $l.Add([EnvUtil]::Join($pd, 'Microsoft\ClickToRun')) }
        return $l.ToArray()
    }

    hidden [void] RestorePoint() {
        $c = $this.Ctx
        if ($c.DryRun) {
            if ($c.NoRestorePoint) { $this.Tell('Restore point: none would be made, as you chose.') }
            else { $this.Tell('Restore point: one would be made before Office is removed.') }
            return
        }
        if ($c.NoRestorePoint) { $this.Tell('Restore point: none was made, as you chose.'); return }
        try {
            [Ui]::Step('Creating a System Restore point (skipped by Windows if one was made in the last 24 hours)')
            # Windows skips a second restore point within 24 hours with a warning, not an error
            $warned = @(Checkpoint-Computer -Description 'OfficeRescue: before Office removal' -RestorePointType MODIFY_SETTINGS -ErrorAction Stop 3>&1 | Where-Object { $_ -is [System.Management.Automation.WarningRecord] })
            if ($warned.Count -gt 0) {
                $c.Log.Warn('restore point skipped by Windows: ' + [string]$warned[0].Message)
                $this.Tell('Restore point: Windows made none, because it already made one in the last 24 hours. The removal went on.')
            }
            else {
                $c.Log.Info('restore point created')
                $this.Tell('Restore point: made before Office was removed ("OfficeRescue: before Office removal").')
            }
        }
        catch {
            $c.Log.Warn('restore point not created: ' + $_.Exception.Message)
            [Ui]::Info('No restore point (System Protection may be off, or one already exists). Continuing.')
            $this.Tell('Restore point: Windows could not make one (System Protection is probably off). The removal went on.')
        }
    }

    hidden [void] RemoveStoreApps([System.Collections.Generic.List[string]]$acts) {
        $c = $this.Ctx
        foreach ($entry in $this.State.AppX) {
            if ($entry -notmatch '^Microsoft\.Office\.Desktop') { continue }
            $name = $entry.Split(' ')[0]
            if ($c.DryRun) { [Ui]::Info('[dry-run] would remove Store package ' + $name); continue }
            try {
                Get-AppxPackage -AllUsers -Name $name -ErrorAction SilentlyContinue | Remove-AppxPackage -AllUsers -ErrorAction Stop
                $acts.Add('removed Store package ' + $name)
                $c.Log.Info('removed Store package ' + $name)
            }
            catch { $c.Log.Warn('could not remove Store package ' + $name + ': ' + $_.Exception.Message) }
        }
    }

    # Microsoft's documented manual removal, only used with -Aggressive and only for what is still there.
    hidden [void] Manual([System.Collections.Generic.List[string]]$acts) {
        $c = $this.Ctx
        $s = $this.State
        $s.Refresh()
        [Ui]::Step('Step 3 of 3: removing what is left by hand (Microsoft''s documented manual steps; registry keys are exported first)')
        if (-not $c.DryRun) { [ProcUtil]::Kill([ProcUtil]::ServiceNames()) }

        if ($s.SvcExists) {
            if ($c.DryRun) { [Ui]::Info('[dry-run] would stop and delete the ClickToRunSvc service') }
            else {
                [void][NativeProc]::Run([NativeProc]::Sys32('sc.exe'), @('stop', 'ClickToRunSvc'), 60)
                $r = [NativeProc]::Run([NativeProc]::Sys32('sc.exe'), @('delete', 'ClickToRunSvc'), 60)
                $acts.Add('deleted service ClickToRunSvc (exit code ' + [string]$r.ExitCode + ')')
                $c.Log.Info('sc delete ClickToRunSvc -> ' + [string]$r.ExitCode)
            }
        }
        if ($s.Tasks.Count -gt 0) {
            if ($c.DryRun) { [Ui]::Info('[dry-run] would remove ' + [string]$s.Tasks.Count + ' Office scheduled task(s)') }
            else {
                try {
                    Get-ScheduledTask -TaskPath '\Microsoft\Office\*' -ErrorAction SilentlyContinue | Unregister-ScheduledTask -Confirm:$false -ErrorAction SilentlyContinue
                    $acts.Add('removed Office scheduled tasks')
                }
                catch { $c.Log.Warn('scheduled task removal failed: ' + $_.Exception.Message) }
            }
        }
        foreach ($d in $this.KnownDirs()) {
            if ([System.IO.Directory]::Exists($d)) {
                if ([FsClean]::DeleteDir($d, $c)) { $acts.Add('removed folder ' + $d) } else { [Ui]::Warn('Could not remove ' + $d) }
            }
        }
        foreach ($a in $s.BrokenUninstalls()) {
            if ([RegEdit]::DeleteTree([string]$a.View, ('SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\' + [string]$a.Key), $c)) { $acts.Add('removed broken uninstall entry ' + [string]$a.Name) }
        }
        foreach ($m in $s.OrphanMsi()) {
            $packed = [string]$m.Packed
            [void][RegEdit]::DeleteTree('64', ('SOFTWARE\Classes\Installer\Products\' + $packed), $c)
            [void][RegEdit]::DeleteTree('64', ('SOFTWARE\Classes\Installer\Features\' + $packed), $c)
            [void][RegEdit]::DeleteTree('64', ('SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UserData\S-1-5-18\Products\' + $packed), $c)
            $acts.Add('removed orphaned Windows Installer registration ' + [string]$m.Guid)
        }
        foreach ($v in @('64', '32')) {
            [void][RegEdit]::DeleteTree($v, 'SOFTWARE\Microsoft\Office\ClickToRun', $c)
            [void][RegEdit]::DeleteTree($v, 'SOFTWARE\Microsoft\AppVISV', $c)
        }
        $acts.Add('removed Click-to-Run and App-V registry roots')
    }

    hidden [bool] RebootPending() {
        $pending = [RegUtil]::KeyExists('HKLM', '64', 'SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending')
        $pfr = [RegUtil]::Get('HKLM', '64', 'SYSTEM\CurrentControlSet\Control\Session Manager', 'PendingFileRenameOperations')
        if ($null -ne $pfr) {
            foreach ($e in @($pfr)) { if (([string]$e) -match '(?i)office|clicktorun|microsoft shared') { $pending = $true } }
        }
        return $pending
    }

    # $ask = $false skips the explanation and the confirmation (used for the automatic reset between install attempts).
    [CleanResult] Run([bool]$ask) {
        $c = $this.Ctx
        $this.Reporting = $ask
        $s = $this.State
        $res = [CleanResult]::new()
        $acts = [System.Collections.Generic.List[string]]::new()
        if ($ask) { [Ui]::Head('Clean: remove Office the official way') }
        [EventBus]::Phase('clean', 'start', 'Looking for old Office')
        $s.Refresh()
        if (-not $s.HasOffice()) {
            [Ui]::Ok('No Office traces found - nothing to remove.')
            [EventBus]::Phase('clean', 'skip', 'No old Office found')
            $res.Clean = $true
            return $res
        }
        if ($ask) {
            foreach ($l in $s.Describe()) { [Ui]::Info($l) }
            $running = [ProcUtil]::Running([ProcUtil]::AppNames())
            if ($running.Length -gt 0) { [Ui]::Warn('These Office programs are open and will be closed: ' + ([ProcUtil]::Friendly($running) -join ', ')) }
            if ((-not $c.DryRun) -and (-not [Ui]::Confirm('Remove ALL Office products listed above? Save and close your Office files first.', $c.Yes, $c.Interactive))) {
                [Ui]::Warn('Cancelled. Nothing was changed.')
                [EventBus]::Phase('clean', 'skip', 'Cancelled')
                $res.Declined = $true
                return $res
            }
        }
        # so that "Choose for me" can install the same product again, also after a restart
        if (-not $c.DryRun) { [OwnedOffice]::Remember($c.WorkDir, $s.C2RProducts) }
        if ($ask) { $this.RestorePoint() }
        if (-not $c.DryRun) { [ProcUtil]::Kill([ProcUtil]::AppNames()); Start-Sleep -Seconds 2 }

        # step 1: Office Deployment Tool "Remove All"
        $needOdt = ($s.C2RPresent -or $s.C2RProducts.Count -gt 0 -or $s.HasC2RArp() -or $s.SvcExists)
        if ($needOdt -and -not $c.Cancelled()) {
            [Ui]::Step('Step 1 of 3: official removal with the Office Deployment Tool')
            [EventBus]::Phase('clean', 'note', 'Step 1 of 3: official removal (Office Deployment Tool)')
            if ($this.Odt.Prepare()) {
                $logs = [FsUtil]::EnsureDir([EnvUtil]::Join($c.WorkDir, 'logs'))
                $cfg = $this.Odt.WriteConfig('remove.xml', [OfficePlan]::BuildRemoveXml($logs))
                if ($c.DryRun) { [Ui]::Info('[dry-run] would run: setup.exe /configure remove.xml') }
                else {
                    $watch = [string[]]@([EnvUtil]::Join([EnvUtil]::Get('ProgramFiles'), 'Microsoft Office'))
                    $names = [string[]]@('setup', 'OfficeClickToRun', 'OfficeC2RClient', 'IntegratedOffice', 'msiexec')
                    $o = [Monitor]::Run($c, $this.Odt.SetupPath, @('/configure', $cfg), 'Office removal (ODT)', $watch, $logs, $names, 60)
                    $acts.Add('ODT removal: ' + $o.Describe())
                    if ($o.Ok()) { [Ui]::Ok('Office Deployment Tool finished the removal.') } else { [Ui]::Warn('ODT removal: ' + $o.Describe()) }
                }
            }
            else { [Ui]::Warn('Skipping the ODT step (tool not available).') }
        }
        $this.RemoveStoreApps($acts)

        $still = $true
        if (-not $c.DryRun) { $still = $this.Traces() }

        # step 2: Microsoft SaRA scrubber
        if ($still -and -not $c.DryRun -and -not $c.Cancelled()) {
            [Ui]::Step('Step 2 of 3: Microsoft Support and Recovery Assistant (Office scrubber)')
            [EventBus]::Phase('clean', 'note', 'Step 2 of 3: Microsoft scrubber (SaRA)')
            $sara = [SaraRunner]::new($c)
            $exe = $sara.Prepare()
            if ($exe.Length -gt 0) {
                $o2 = $sara.Scrub($exe)
                $acts.Add('SaRA Office scrubber: ' + $o2.Describe())
                $still = $this.Traces()
            }
            else { $acts.Add('SaRA scrubber: not available') }
        }
        elseif ($c.DryRun) {
            [Ui]::Step('Step 2 of 3: Microsoft Support and Recovery Assistant (Office scrubber)')
            [Ui]::Info('[dry-run] would run SaRA: -S OfficeScrubScenario -AcceptEula -LogFolder <work folder>')
        }

        # step 3: manual removal of what the official tools left behind
        $manual = ($c.Aggressive -or $c.Escalate)
        if ($manual -and ($still -or $c.DryRun) -and -not $c.Cancelled()) {
            if ($still) { [Ui]::Warn('The official tools left traces behind, so the documented manual removal runs next.') }
            [EventBus]::Phase('clean', 'note', 'Step 3 of 3: removing what is left by hand')
            $this.Manual($acts)
            if ($c.DryRun) { $this.Tell('Leftovers: anything Microsoft''s tools leave behind would be removed by hand (copies of the registry keys are saved first).') }
            else {
                $still = $this.Traces()
                if ($still) { $this.Tell('Leftovers: Microsoft''s tools left some behind. OfficeRescue removed what it could by hand, but some remain (listed in the details).') }
                else { $this.Tell('Leftovers: Microsoft''s tools left some behind, so OfficeRescue removed them by hand. Copies of the registry keys were saved first.') }
            }
        }
        elseif ($still -and -not $c.DryRun) {
            $tip = 'Restart the PC and run -Mode Clean again, or add -Aggressive for the manual removal (step 3).'
            if ([EventBus]::Enabled) { $tip = 'Restart Windows and run it again, or untick "Do not remove stubborn leftovers by hand" so that OfficeRescue removes them.' }
            [Ui]::Warn('Some Office traces remain. ' + $tip)
            $this.Tell('Leftovers: Microsoft''s tools left some behind. They were not removed by hand (Microsoft''s own tools only).')
        }
        elseif ($c.DryRun) { $this.Tell('Leftovers: only Microsoft''s own tools would be used. Anything they leave behind would stay.') }
        elseif (-not $c.Cancelled()) { $this.Tell('Leftovers: none. Microsoft''s own tools removed everything.') }

        $res.Actions = $acts.ToArray()
        if ($c.DryRun) {
            $res.Clean = $true
            [EventBus]::Phase('clean', 'skip', 'Preview: nothing was removed')
            return $res
        }
        $s.Refresh()
        $res.Clean = (-not $s.HasOffice())
        $res.Remaining = $s.Describe()
        $res.NeedsReboot = $this.RebootPending()
        if ($res.Clean) { [Ui]::Ok('Clean slate: no Office traces left.') }
        else {
            [Ui]::Warn('Still present:')
            foreach ($l in $res.Remaining) { [Ui]::Info($l) }
        }
        if ($res.NeedsReboot) { [Ui]::Warn('A restart is pending. Restart Windows before installing.') }
        $note = 'Done'
        if (-not $res.Clean) { $note = 'Some traces remain' }
        $st = 'ok'
        if (-not $res.Clean) { $st = 'warn' }
        [EventBus]::Phase('clean', $st, $note)
        return $res
    }
}

class InstallResult {
    [bool] $Ok = $false
    [bool] $NeedsReboot = $false
    [bool] $Declined = $false
    [bool] $Cancelled = $false
    [string] $Message = ''
    [int] $Attempts = 0
    [object] $Plan
    [Cause[]] $Causes = @()
}

class Installer {
    [Ctx] $Ctx
    [OfficeState] $State
    [OdtManager] $Odt
    [Cleaner] $Cleaner
    [RunWatch] $Watch

    Installer([Ctx]$ctx, [OfficeState]$state, [OdtManager]$odt, [Cleaner]$cleaner) {
        $this.Ctx = $ctx
        $this.State = $state
        $this.Odt = $odt
        $this.Cleaner = $cleaner
        $this.Watch = [RunWatch]::new($ctx)
    }

    # '32' or '64'. What the person chose wins. Otherwise: 32-bit Windows needs 32-bit Office; a Click-to-Run
    # Office that is still installed decides, because Microsoft's setup refuses to put 32-bit and 64-bit
    # Office side by side; below 3.5 GB of memory 32-bit is lighter; everything else gets 64-bit.
    static [string] ChooseEdition([string]$requested, [bool]$os64, [double]$ramGb, [string]$installedPlatform) {
        if ($requested -ieq 'x86') { return '32' }
        if ($requested -ieq 'x64') { return '64' }
        if (-not $os64) { return '32' }
        if ($installedPlatform -ieq 'x86') { return '32' }
        if ($installedPlatform -ieq 'x64') { return '64' }
        if ($ramGb -gt 0 -and $ramGb -lt 3.5) { return '32' }
        return '64'
    }

    # x86 / x64 of the Click-to-Run Office that is installed right now, '' when there is none.
    hidden [string] InstalledPlatform() {
        if ($this.State.C2RProducts.Count -eq 0) { return '' }
        return [string]$this.State.C2RPlatform
    }

    hidden [string] PickArch() {
        $ram = 0.0
        if ([Environment]::Is64BitOperatingSystem -and ($this.Ctx.Arch -inotmatch '^x(86|64)$')) {
            $os = [CimUtil]::First('Win32_OperatingSystem')
            if ($null -ne $os) { $ram = ([double]$os.TotalVisibleMemorySize) / 1048576.0 }
        }
        return [Installer]::ChooseEdition($this.Ctx.Arch, [Environment]::Is64BitOperatingSystem, $ram, $this.InstalledPlatform())
    }

    [OfficePlan] BuildPlan() {
        $c = $this.Ctx
        $key = $c.ProductKey
        if ([string]::IsNullOrWhiteSpace($key) -or $key -ieq 'Auto') { $key = 'M365-Home' }
        $prod = [Catalog]::Find($key)
        if ($null -eq $prod) { return $null }
        $plan = [OfficePlan]::new()
        $plan.Product = $prod
        $plan.Edition = $this.PickArch()
        $plan.Channel = $prod.Channel
        if ($c.Channel -and $prod.Licensing -ne 'Volume') { $plan.Channel = $c.Channel }
        $plan.Language = $c.Language
        $keep = [OfficePlan]::ParseApps($c.Apps)
        if ($keep.Length -gt 0) { $plan.KeepApps = $keep }
        $plan.AddOns = [OfficePlan]::ParseAddOns($c.AddOns)
        $plan.SourcePath = [EnvUtil]::Join($c.WorkDir, 'Source')
        $plan.LogPath = [EnvUtil]::Join($c.WorkDir, 'logs')
        $plan.UpdatesEnabled = (-not $c.NoUpdates)
        $plan.Silent = $c.Silent
        $plan.RemoveMsi = $this.State.HasMsiOffice()
        if ($this.Odt.Build -gt 0) { $plan.OdtBuild = $this.Odt.Build }
        return $plan
    }

    hidden [bool] SpaceOk() {
        $c = $this.Ctx
        $ok = $true
        try {
            $wRoot = [System.IO.Path]::GetPathRoot($c.WorkDir)
            $sRoot = [EnvUtil]::Get('SystemDrive') + '\'
            $wFree = ([System.IO.DriveInfo]::new($wRoot)).AvailableFreeSpace
            $sFree = ([System.IO.DriveInfo]::new($sRoot)).AvailableFreeSpace
            $gb = 1073741824
            if ($wRoot -ieq $sRoot) {
                if ($sFree -lt (9 * $gb)) { $ok = $false; [Ui]::Fail('Only ' + [Fmt]::Bytes([double]$sFree) + ' free on the system drive; about 9 GB are needed (download plus install).') }
            }
            else {
                if ($wFree -lt (5 * $gb)) { $ok = $false; [Ui]::Fail('Only ' + [Fmt]::Bytes([double]$wFree) + ' free in the work folder drive; about 5 GB are needed.') }
                if ($sFree -lt (4 * $gb)) { $ok = $false; [Ui]::Fail('Only ' + [Fmt]::Bytes([double]$sFree) + ' free on the system drive; about 4 GB are needed.') }
            }
        }
        catch { $c.Log.Warn('free-space check failed: ' + $_.Exception.Message) }
        return $ok
    }

    # Security software that is known to break Office installs. Returns $false when the install should not start.
    hidden [bool] SecurityGate([InstallResult]$r) {
        $c = $this.Ctx
        $blockers = [System.Collections.Generic.List[Cause]]::new()
        try {
            foreach ($p in [SecurityScan]::new($c).Run()) {
                if (-not $p.Running -or $p.Microsoft) { continue }
                if ($p.Unwanted) {
                    $cause = [Cause]::new('SECURITY.BLOCK', 2, ($p.Name + ' is installed and will most likely block the install'), ($p.Name + ' is running. ' + $p.Note), ('Uninstall ' + $p.Name + ' with its own uninstaller, restart Windows, then run OfficeRescue again.'))
                    $cause.NoRetry = $true
                    $blockers.Add($cause)
                }
                elseif ($p.SelfProtected) {
                    [Ui]::Warn($p.Name + ' is running and cannot be stopped even as administrator. If the install gets stuck, it is the first suspect.')
                }
                else { [Ui]::Info('Security software running: ' + $p.Name + ' (it scans the installer files and can slow the install).') }
            }
        }
        catch { $c.Log.Warn('security gate: ' + $_.Exception.Message) }
        if ($blockers.Count -eq 0) { return $true }
        [FailureAnalyzer]::Publish($blockers.ToArray())
        if ($c.Force) {
            [Ui]::Warn('Continuing although it is known to cause problems (-Force).')
            return $true
        }
        $r.Causes = $blockers.ToArray()
        $r.Message = $blockers[0].Title + '. ' + $blockers[0].Fix
        return $false
    }

    # Leftovers of an earlier, interrupted run would hold the same files again.
    hidden [void] ClearStale() {
        $c = $this.Ctx
        if ($c.DryRun) { return }
        $n = 0
        foreach ($proc in [CimUtil]::Query('Win32_Process', '', "Name='setup.exe'")) {
            if (([string]$proc.CommandLine) -match '(?i)/(configure|download)\s') {
                try { [NativeProc]::KillTree([int]$proc.ProcessId); $n++ } catch { }
            }
        }
        if ($n -gt 0) { [Ui]::Info('Stopped ' + [string]$n + ' unfinished setup process(es) from an earlier run.') }
        if (Get-Command -Name Get-BitsTransfer -ErrorAction SilentlyContinue) {
            try {
                $jobs = @(Get-BitsTransfer -AllUsers -ErrorAction SilentlyContinue | Where-Object { $_.DisplayName -match '(?i)office|clicktorun' })
                foreach ($j in $jobs) { try { Remove-BitsTransfer -BitsJob $j -ErrorAction SilentlyContinue } catch { } }
                if ($jobs.Count -gt 0) { [Ui]::Info('Cleared ' + [string]$jobs.Count + ' unfinished Office download job(s).') }
            }
            catch { }
        }
    }

    # What went wrong, from evidence. Reuses the diagnosis the monitor already made when it stopped a stuck step.
    hidden [Cause[]] Explain([RunOutcome]$o, [string]$phase, [OfficePlan]$plan, [string[]]$roots) {
        if ($o.Causes.Length -gt 0) { return $o.Causes }
        $an = [FailureAnalyzer]::new($this.Ctx, $this.Watch)
        $an.Roots = $roots
        $an.OwnLogDir = $plan.LogPath
        $ev = $an.Gather($false, 0)
        $causes = $an.Analyze($ev, $phase, $o.Stalled)
        [FailureAnalyzer]::Publish($causes)
        return $causes
    }

    [InstallResult] Run() {
        $c = $this.Ctx
        $r = [InstallResult]::new()

        $plan = $this.BuildPlan()
        if ($null -eq $plan) {
            $r.Message = 'Unknown product "' + $c.ProductKey + '". Use one of the catalog keys (for example M365-Home, 2024-Home, 2021-HomeBusiness) or a valid ODT product id.'
            [Ui]::Fail($r.Message)
            return $r
        }
        $r.Plan = $plan
        [Ui]::Head('Install: ' + ($plan.AppLabels() -join ', '))
        $edText = '64-bit'
        if ($plan.Edition -eq '32') { $edText = '32-bit' }
        [Ui]::Info('Product   : ' + $plan.Product.Label + '  [' + $plan.Product.ProductId + ']')
        [Ui]::Info('Edition   : ' + $edText + '   Channel: ' + $plan.Channel + '   Language: ' + ($plan.Languages() -join ', '))
        [Ui]::Info('Apps      : ' + ($plan.AppLabels() -join ', '))
        foreach ($bad in $plan.IgnoredLanguages()) { [Ui]::Warn('"' + $bad + '" is not a language code such as en-us, so it is left out.') }
        [EventBus]::Emit('summary', @{ product = $plan.Product.Label; productId = $plan.Product.ProductId; apps = $plan.AppLabels(); edition = $edText; channel = $plan.Channel; language = ($plan.Languages() -join ', ') })
        if (-not $plan.Product.Verified -and $plan.Product.Note) { [Ui]::Warn($plan.Product.Note) }
        if ($plan.Product.Family -eq '2019') { [Ui]::Warn('Office 2019 has no XLOOKUP, dynamic arrays or LET, and is out of support. Consider 2021, 2024 or Microsoft 365.') }
        foreach ($x in $plan.AddOns) {
            if ([Catalog]::AddOnId($plan.Product, $x).Length -eq 0) { [Ui]::Warn($x + ' cannot be added to this product and is skipped.') }
            else { [Ui]::Warn($x + ' is a separate product and needs its own licence.') }
        }
        [Ui]::Info('The tool installs the apps only. Activation is yours to do (sign in, or enter your licence in File > Account).')

        # only reachable when the person chose the other bitness themselves: stop now, not after a long download
        $have = $this.InstalledPlatform()
        $want = 'x64'
        if ($plan.Edition -eq '32') { $want = 'x86' }
        if ($have -and ($have -ine $want)) {
            $haveText = '64-bit'
            if ($have -ieq 'x86') { $haveText = '32-bit' }
            $r.Message = 'The Office already on this PC is ' + $haveText + ', and Microsoft''s installer cannot put ' + $edText + ' Office next to it. Choose ' + $haveText + ' under Version, or use Fix Office, which removes the old Office first.'
            if ($c.Mode -eq 'Auto') { $r.Message = 'Part of the old ' + $haveText + ' Office is still on this PC, and Microsoft''s installer cannot put ' + $edText + ' Office next to it. Restart Windows and run Fix Office again, or choose ' + $haveText + ' under Version.' }
            [Ui]::Fail($r.Message)
            return $r
        }

        if (-not $this.SpaceOk()) {
            if (-not $c.Force) {
                $r.Message = 'Not enough free disk space (free some space, or choose a work folder on another drive; "Try anyway" ignores this).'
                return $r
            }
            [Ui]::Warn('Continuing despite low disk space (-Force).')
        }
        if (-not $this.SecurityGate($r)) { return $r }
        if ((-not $c.DryRun) -and (-not [Ui]::Confirm('Start the installation now?', $c.Yes, $c.Interactive))) {
            $r.Declined = $true
            $r.Message = 'Cancelled by the user.'
            return $r
        }

        $haveOdt = $this.Odt.Prepare()
        if ((-not $haveOdt) -and (-not $c.DryRun)) {
            $r.Message = 'The Office Deployment Tool is not available.'
            return $r
        }
        if ($this.Odt.Build -gt 0) { $plan.OdtBuild = $this.Odt.Build }
        [void][FsUtil]::EnsureDir($plan.LogPath)
        [void][FsUtil]::EnsureDir($plan.SourcePath)
        $xml = $plan.BuildInstallXml()
        $cfg = $this.Odt.WriteConfig('install.xml', $xml)
        $c.Log.Info('install configuration:' + [Environment]::NewLine + $xml)
        if ($c.Silent) {
            if ($c.DryRun) { [Ui]::Choice('Microsoft''s setup window: it would be hidden, as you chose.') }
            else { [Ui]::Choice('Microsoft''s setup window: hidden, as you chose. OfficeRescue shows the progress instead.') }
        }
        if ($c.DryRun) {
            [Ui]::Info('[dry-run] configuration that would be used:')
            foreach ($line in $xml.Split([char]10)) { [Ui]::Info($line.TrimEnd()) }
            [Ui]::Info('[dry-run] would run: setup.exe /download install.xml, then setup.exe /configure install.xml')
            if ($c.KeepSource) { [Ui]::Choice('Downloaded Office files: they would be kept after the install, in ' + $plan.SourcePath + ', as you chose.') }
            [EventBus]::Phase('download', 'skip', 'Preview: nothing was downloaded')
            [EventBus]::Phase('install', 'skip', 'Preview: nothing was installed')
            $r.Ok = $true
            $r.Message = 'dry run only, nothing was installed'
            return $r
        }

        $this.ClearStale()
        [SleepGuard]::Enable()
        $roots = [string[]]@(
            [EnvUtil]::Join([EnvUtil]::Get('ProgramData'), 'Microsoft\ClickToRun'),
            [EnvUtil]::Join([EnvUtil]::Get('CommonProgramFiles'), 'Microsoft Shared\ClickToRun'),
            [EnvUtil]::Join([EnvUtil]::Get('ProgramFiles'), 'Microsoft Office')
        )
        try {
            $names = [string[]]@('setup', 'OfficeClickToRun', 'OfficeC2RClient', 'IntegratedOffice', 'msiexec')
            for ($attempt = 1; $attempt -le $c.MaxAttempts; $attempt++) {
                $r.Attempts = $attempt
                if ($c.Cancelled()) { $r.Cancelled = $true; $r.Message = 'Cancelled.'; break }
                if ($attempt -gt 1) {
                    [Ui]::Warn('Attempt ' + [string]$attempt + ' of ' + [string]$c.MaxAttempts + ': clearing the half-finished install first.')
                    [ProcUtil]::Kill([ProcUtil]::ServiceNames())
                    $clean = $this.Cleaner.Run($false)
                    if ($clean.NeedsReboot) {
                        $r.NeedsReboot = $true
                        $r.Message = 'A restart is pending after clearing the failed attempt. Restart Windows and run OfficeRescue again.'
                        break
                    }
                }
                [Ui]::Step('Downloading Office from Microsoft (setup.exe /download)')
                [EventBus]::Phase('download', 'start', 'Downloading from Microsoft')
                $dl = [Monitor]::Run($c, $this.Odt.SetupPath, @('/download', $cfg), 'Download', [string[]]@($plan.SourcePath), $plan.LogPath, $names, 240)
                if ($dl.Cancelled) { $r.Cancelled = $true; $r.Message = 'Cancelled.'; [EventBus]::Phase('download', 'fail', 'Cancelled'); break }
                if (-not $dl.Ok()) {
                    $r.Message = 'Download failed: ' + $dl.Describe()
                    [Ui]::Fail($r.Message)
                    $r.Causes = $this.Explain($dl, 'download', $plan, $roots)
                    [EventBus]::Phase('download', 'fail', $r.Message)
                    if ($dl.NoRetry()) { break }
                    continue
                }
                $m = [FsUtil]::Measure($plan.SourcePath, 20000, 10)
                [Ui]::Ok('Downloaded ' + [Fmt]::Bytes([double]$m.Bytes))
                if ([long]$m.Bytes -lt 200000000) {
                    $r.Message = 'The download finished but produced only ' + [Fmt]::Bytes([double]$m.Bytes) + '; something blocked the Office CDN.'
                    [Ui]::Fail($r.Message)
                    [EventBus]::Phase('download', 'fail', $r.Message)
                    continue
                }
                [EventBus]::Phase('download', 'ok', ('Downloaded ' + [Fmt]::Bytes([double]$m.Bytes)))
                [Ui]::Step('Installing from the downloaded files (setup.exe /configure)')
                [EventBus]::Phase('install', 'start', 'Installing')
                $cf = [Monitor]::Run($c, $this.Odt.SetupPath, @('/configure', $cfg), 'Install', $roots, $plan.LogPath, $names, 240)
                if ($cf.Cancelled) { $r.Cancelled = $true; $r.Message = 'Cancelled.'; [EventBus]::Phase('install', 'fail', 'Cancelled'); break }
                if ($cf.Ok()) {
                    $r.Ok = $true
                    $r.NeedsReboot = $cf.RebootNeeded()
                    $r.Message = 'Installation finished.'
                    [EventBus]::Phase('install', 'ok', 'Installed')
                    break
                }
                $r.Message = 'Install failed: ' + $cf.Describe()
                [Ui]::Fail($r.Message)
                $r.Causes = $this.Explain($cf, 'install', $plan, $roots)
                [EventBus]::Phase('install', 'fail', $r.Message)
                if ($cf.NoRetry()) { break }
            }
        }
        finally { [SleepGuard]::Disable() }

        if ((-not $r.Ok) -and (-not $r.Cancelled)) {
            if ($r.Causes.Length -gt 0) {
                $top = $r.Causes[0]
                $r.Message = $top.Title + '. ' + $top.Detail
                if ($top.Fix) { $r.Message = $r.Message + ' ' + $top.Fix }
            }
            [Ui]::Info('Run the diagnosis (it checks the drive, security software and installer state in depth) and send the report if this keeps happening.')
        }
        return $r
    }

    # Removes the multi-gigabyte download once the install is verified.
    [void] Cleanup() {
        $c = $this.Ctx
        if ($c.DryRun) { return }
        $src = [EnvUtil]::Join($c.WorkDir, 'Source')
        if ($c.KeepSource) {
            if ([System.IO.Directory]::Exists($src)) { [Ui]::Choice('Downloaded Office files: kept in ' + $src + ', as you chose.') }
            return
        }
        if ([System.IO.Directory]::Exists($src)) {
            if ([FsClean]::DeleteDir($src, $c)) { [Ui]::Info('Removed the downloaded installation files.') }
        }
    }
}

class VerifyResult {
    [bool] $Ok = $true
    [string[]] $Lines = @()
    [string[]] $Problems = @()
    [string[]] $Notes = @()
}

class Verifier {
    [Ctx] $Ctx
    [OfficeState] $State

    Verifier([Ctx]$ctx, [OfficeState]$state) {
        $this.Ctx = $ctx
        $this.State = $state
    }

    [VerifyResult] Run([object]$plan) {
        $c = $this.Ctx
        $s = $this.State
        $res = [VerifyResult]::new()
        $lines = [System.Collections.Generic.List[string]]::new()
        $probs = [System.Collections.Generic.List[string]]::new()
        $notes = [System.Collections.Generic.List[string]]::new()
        $s.Refresh()

        $keep = [OfficePlan]::ParseApps($c.Apps)
        $addOns = [OfficePlan]::ParseAddOns($c.AddOns)
        $prod = $null
        if ($null -ne $plan) {
            $keep = $plan.KeepApps
            $addOns = $plan.AddOns
            $prod = $plan.Product
        }
        if ($keep.Length -eq 0) { $keep = [OfficePlan]::CoreApps() }
        foreach ($app in [AppCatalog]::All()) {
            $wanted = $false
            foreach ($id in $app.OdtIds) { if ($keep -contains $id) { $wanted = $true } }
            if ((-not $wanted) -or [string]::IsNullOrEmpty($app.Exe)) { continue }
            $known = 1
            if ($null -ne $prod) { $known = $prod.Has($app.Key) }
            if ($known -eq 0) { continue }
            if ($s.HasApp($app.Exe)) { $lines.Add($app.Label + ': installed, version ' + [string]$s.Apps[$app.Exe].Version) }
            elseif ($known -eq 1) { $probs.Add($app.Label + ' is missing (' + $app.Exe + ' not found).') }
            else { $notes.Add($app.Label + ' was not found. Some products do not include it, so this may be normal.') }
        }
        foreach ($extra in $addOns) {
            $exe = [AppCatalog]::ExeOf($extra)
            if ($exe -and $s.HasApp($exe)) { $lines.Add($extra + ': installed, version ' + [string]$s.Apps[$exe].Version) }
            elseif ($exe) { $probs.Add($extra + ' is missing (' + $exe + ' not found).') }
        }
        if ($s.C2RProducts.Count -gt 0) { $lines.Add('Registered product(s): ' + ($s.C2RProducts -join ', ') + ', version ' + $s.C2RVersion + ', ' + $s.C2RPlatform) }
        else { $probs.Add('No Click-to-Run product is registered.') }
        if ($s.LastScenarioResult -and ($s.LastScenarioResult -notmatch '(?i)^(success|succeeded|ok)$')) {
            $probs.Add('The last Click-to-Run operation reports: ' + $s.LastScenario + ' / ' + $s.LastScenarioResult)
        }
        if (-not $s.SvcExists) { $probs.Add('The Click-to-Run service is not registered.') }
        elseif ($s.SvcStart -eq 'Disabled') { $probs.Add('The Click-to-Run service is disabled (fix: sc config ClickToRunSvc start= auto).') }

        # a local update source would be deleted with the work folder; reset it to Microsoft's CDN
        $url = $s.C2RUpdateUrl
        if ($url -and ($url -match '^[A-Za-z]:\\') -and -not [System.IO.Directory]::Exists($url)) {
            if ([RegEdit]::DeleteValue('SOFTWARE\Microsoft\Office\ClickToRun\Configuration', 'UpdateUrl', $c)) {
                $lines.Add('Reset the update source (it pointed to a folder that no longer exists).')
            }
        }

        # what the installed edition can do in Excel
        $family = ''
        foreach ($id in $s.C2RProducts) {
            $p = [Catalog]::Find([string]$id)
            if ($null -ne $p) { $family = [string]$p.Family }
        }
        if ($family) {
            $rank = [Catalog]::LevelRank($family)
            $feat = 'Excel functions: classic set'
            if ($rank -ge 5) { $feat = $feat + ', XLOOKUP, dynamic arrays (FILTER, SORT, UNIQUE), LET' }
            if ($rank -ge 6) { $feat = $feat + ', LAMBDA, VSTACK, TEXTSPLIT' }
            if ($rank -ge 7) { $feat = $feat + ', GROUPBY, REGEX*' }
            if ($rank -le 4) { $feat = $feat + '  (no XLOOKUP / dynamic arrays / LET in this edition)' }
            $lines.Add($feat)
        }
        $res.Lines = $lines.ToArray()
        $res.Problems = $probs.ToArray()
        $res.Notes = $notes.ToArray()
        $res.Ok = ($probs.Count -eq 0)
        return $res
    }
}

# Repairs: the follow-up work a report used to only describe ("run DISM", "turn the service back on"),
# done with Windows' own tools. Nothing here runs unless the person picked it (or, for the few quick and
# harmless ones, started "Fix Office for me", which says so before it starts).

class RepairInfo {
    [string] $Id = ''
    [string] $Title = ''
    [string] $What = ''
    [string] $Time = ''
    [int] $Minutes = 1
    [bool] $Restart = $false
    [bool] $Internet = $false
    # quick and harmless: "Fix Office for me" may do it on its way without asking again
    [bool] $Quick = $false
    [bool] $Ticked = $true
    [string] $Caution = ''
    # never on a work or school PC: the setting usually comes from the organisation
    [bool] $NotOnManaged = $false
    # finding ids that ask for this repair
    [string[]] $For = @()
    # filled when it is offered: the problems it answers, in words
    [string] $Reason = ''

    RepairInfo([string]$id, [string]$title, [string]$what, [string]$time, [int]$minutes) {
        $this.Id = $id
        $this.Title = $title
        $this.What = $what
        $this.Time = $time
        $this.Minutes = $minutes
    }

    [RepairInfo] Copy() {
        $c = [RepairInfo]::new($this.Id, $this.Title, $this.What, $this.Time, $this.Minutes)
        $c.Restart = $this.Restart
        $c.Internet = $this.Internet
        $c.Quick = $this.Quick
        $c.Ticked = $this.Ticked
        $c.Caution = $this.Caution
        $c.NotOnManaged = $this.NotOnManaged
        $c.For = $this.For
        $c.Reason = $this.Reason
        return $c
    }
}

class RepairCatalog {
    # In the order they run: quick settings first, then the slow Windows repairs, Office's own repair last
    # (it needs a healthy Windows underneath).
    static [RepairInfo[]] All() {
        $l = [System.Collections.Generic.List[RepairInfo]]::new()

        $r = [RepairInfo]::new('SERVICES', 'Turn needed Windows services back on', 'Switches the Windows services that installers and Office need (Windows Installer, Cryptographic Services, Task Scheduler, WMI and the Office Click-to-Run service) back on if they were turned off. Nothing else is changed.', 'a few seconds', 1)
        $r.Quick = $true
        $r.For = @('SVC.MSI.DISABLED', 'SVC.CRYPT.DISABLED', 'SVC.WMI.DISABLED', 'SVC.SCHEDULE', 'OFFICE.C2R.SVC')
        $l.Add($r)

        $r = [RepairInfo]::new('TEMPDIR', 'Recreate the missing TEMP folder', 'Creates the folder for temporary files again. Installers cannot work without it.', 'a few seconds', 1)
        $r.Quick = $true
        $r.For = @('FS.TEMP')
        $l.Add($r)

        $r = [RepairInfo]::new('CLOCK', 'Set the clock from the internet', 'Turns on the Windows Time service and sets the clock from Microsoft''s time server. Downloads fail with certificate errors when the clock is wrong.', 'under a minute', 1)
        $r.Quick = $true
        $r.Internet = $true
        $r.For = @('NET.CLOCK')
        $l.Add($r)

        $r = [RepairInfo]::new('DNS', 'Clear the network name cache', 'Clears the list of website addresses Windows remembers (the DNS cache), so it looks them up again. It is harmless.', 'a few seconds', 1)
        $r.Quick = $true
        $r.For = @('NET.DNS')
        $l.Add($r)

        $r = [RepairInfo]::new('PROXY', 'Remove a system proxy that does not work', 'Windows sends downloads through a proxy server that does not answer. This switches that system setting back to a direct connection. Your browser settings are not changed.', 'a few seconds', 1)
        $r.Quick = $true
        $r.NotOnManaged = $true
        $r.For = @('NET.PROXY.DEAD')
        $l.Add($r)

        $r = [RepairInfo]::new('HOSTS', 'Unblock the servers Office needs in the hosts file', 'Turns off the lines in the Windows hosts file that block Microsoft''s download and sign-in servers. Lines that block other things (for example telemetry) stay. A copy of the file is saved first.', 'a few seconds', 1)
        $r.For = @('NET.HOSTS.BLOCK')
        $l.Add($r)

        $r = [RepairInfo]::new('TLS12', 'Turn TLS 1.2 back on', 'Microsoft''s download servers need TLS 1.2, a security setting that is switched off on this PC. This turns it back on. A copy of the setting is saved first.', 'a few seconds', 1)
        $r.Restart = $true
        $r.NotOnManaged = $true
        $r.For = @('NET.TLS12')
        $l.Add($r)

        $r = [RepairInfo]::new('MSIPOLICY', 'Remove the block on Windows Installer', 'A setting (DisableMSI) stops Windows Installer from installing programs. This removes it. A copy is saved first.', 'a few seconds', 1)
        $r.NotOnManaged = $true
        $r.For = @('SEC.POLICY.DISABLEMSI')
        $l.Add($r)

        $r = [RepairInfo]::new('UPDATESOURCE', 'Point Office back to Microsoft for updates', 'Office is told to get its files from a folder that no longer exists. This removes that setting, so Office uses Microsoft''s servers again.', 'a few seconds', 1)
        $r.Quick = $true
        $r.For = @('OFFICE.UPDATEURL', 'OFFICE.POLICY.UPDATEPATH')
        $l.Add($r)

        $r = [RepairInfo]::new('PAGEFILE', 'Let Windows manage the page file again', 'The page file (extra memory Windows keeps on the disk) is switched off. This lets Windows manage it again, as it does by default.', 'a few seconds', 1)
        $r.Restart = $true
        $r.For = @('HW.PAGEFILE.NONE')
        $l.Add($r)

        $r = [RepairInfo]::new('SPACE', 'Free up disk space', 'Deletes temporary files, old Windows Update downloads and the update-sharing cache. Your documents, photos and programs are not touched.', '1 to 5 minutes', 5)
        $r.For = @('HW.DISK.LOW', 'FS.TEMP.SPACE', 'LOG.HR.80070070')
        $l.Add($r)

        $r = [RepairInfo]::new('RECYCLE', 'Empty the Recycle Bin', 'Deletes the files in the Recycle Bin for good. Only tick this if you are sure you will not need them again.', 'a few seconds', 1)
        $r.Ticked = $false
        $l.Add($r)

        $r = [RepairInfo]::new('WMI', 'Repair the Windows management database (WMI)', 'Windows keeps information about the PC in a database that is damaged here. Windows'' own tool (winmgmt) checks it and rebuilds what is broken.', '1 to 3 minutes', 3)
        $r.Restart = $true
        $r.For = @('INT.WMI', 'SVC.WMI')
        $l.Add($r)

        $r = [RepairInfo]::new('DRIVE', 'Check the drive for errors', 'Windows'' own disk check (chkdsk) looks for file-system errors while Windows keeps running. Errors it cannot fix right away are fixed during the next restart.', '2 to 15 minutes', 15)
        $r.Caution = 'Back up important files first. If the next start of Windows shows a disk check, let it finish: do not turn the PC off.'
        $r.For = @('EVT.DISKIO', 'EVT.DISKRETRY', 'EVT.NTFS', 'HW.VOLUME.DIRTY')
        $l.Add($r)

        $r = [RepairInfo]::new('WINHEALTH', 'Repair Windows system files', 'Runs Windows'' own repair tools: DISM fixes the store of Windows files (it downloads good copies from Microsoft), then System File Checker (sfc) replaces damaged system files.', '15 to 45 minutes', 45)
        $r.Restart = $true
        $r.Internet = $true
        $r.Caution = 'It can stay at the same percentage for a long time. That is normal: do not turn the PC off.'
        $r.For = @('INT.DISM', 'INT.SFC', 'SVC.MSI.MISSING')
        $l.Add($r)

        $r = [RepairInfo]::new('OFFICEQUICK', 'Quick Repair of Office', 'Microsoft''s own Office repair: it finds and replaces damaged Office files on this PC, without the internet. Office apps that are open are closed first.', '5 to 15 minutes', 15)
        $r.For = @('OFFICE.C2R.LASTFAIL', 'EVT.OFFICECRASH')
        $l.Add($r)

        $r = [RepairInfo]::new('OFFICEONLINE', 'Online Repair of Office', 'Microsoft''s full Office repair: it downloads Office again and reinstalls it, keeping your licence. Use it when Quick Repair did not help. Office apps that are open are closed first.', '30 to 90 minutes', 90)
        $r.Internet = $true
        $r.Ticked = $false
        $r.Caution = 'It downloads about 3 GB. You may have to sign in to Office again afterwards.'
        $l.Add($r)

        return $l.ToArray()
    }

    static [string[]] Ids() {
        $ids = [System.Collections.Generic.List[string]]::new()
        foreach ($r in [RepairCatalog]::All()) { $ids.Add($r.Id) }
        return $ids.ToArray()
    }

    static [RepairInfo] Find([string]$id) {
        foreach ($r in [RepairCatalog]::All()) { if ($r.Id -ieq ([string]$id).Trim()) { return $r } }
        return $null
    }

    # The ids in "SPACE, winhealth,,DNS" in catalog order, each once. Unknown names land in $unknown.
    static [string[]] Parse([string]$text, [System.Collections.Generic.List[string]]$unknown) {
        $want = [System.Collections.Generic.List[string]]::new()
        foreach ($part in ([string]$text).Split([char[]]@(',', ';', ' '), [System.StringSplitOptions]::RemoveEmptyEntries)) {
            $r = [RepairCatalog]::Find($part)
            if ($null -eq $r) { if ($null -ne $unknown) { $unknown.Add($part.Trim()) } }
            elseif (-not $want.Contains($r.Id)) { $want.Add($r.Id) }
        }
        $ordered = [System.Collections.Generic.List[string]]::new()
        foreach ($id in [RepairCatalog]::Ids()) { if ($want.Contains($id)) { $ordered.Add($id) } }
        # Online Repair does everything Quick Repair does, so both at once means Online only
        if ($ordered.Contains('OFFICEONLINE') -and $ordered.Contains('OFFICEQUICK')) { [void]$ordered.Remove('OFFICEQUICK') }
        return $ordered.ToArray()
    }

    # A work or school PC: joined to a domain or to Microsoft Entra ID (Azure AD).
    static [bool] IsManaged() {
        $cs = [CimUtil]::First('Win32_ComputerSystem')
        if ($null -ne $cs -and [bool]$cs.PartOfDomain) { return $true }
        $joins = [RegUtil]::SubKeyNames('HKLM', '64', 'SYSTEM\CurrentControlSet\Control\CloudDomainJoin\JoinInfo')
        return ($joins.Length -gt 0)
    }

    # The repairs that answer the findings of a check. $office describes the Office on the PC
    # ('c2r' = Click-to-Run Office whose own repair tool is there, '' = none or damaged), $mode the run.
    static [RepairInfo[]] Offers([object[]]$findings, [string]$office, [string]$mode, [bool]$managed, [long]$freeable, [long]$recycle) {
        $out = [System.Collections.Generic.List[RepairInfo]]::new()
        foreach ($base in [RepairCatalog]::All()) {
            if ($base.NotOnManaged -and $managed) { continue }
            $why = [System.Collections.Generic.List[string]]::new()
            $hit = [System.Collections.Generic.List[string]]::new()
            foreach ($f in $findings) {
                if ($null -eq $f) { continue }
                if ([int]$f.Severity -lt 2) { continue }
                if ($base.For -contains [string]$f.Id) {
                    if (-not $hit.Contains([string]$f.Id)) { $hit.Add([string]$f.Id) }
                    if (-not $why.Contains([string]$f.Title)) { $why.Add([string]$f.Title) }
                }
            }
            $r = $base.Copy()
            $offer = ($why.Count -gt 0)
            switch ($r.Id) {
                'DRIVE' {
                    # reads Windows had to repeat are often the cable or a USB device, not the file system
                    if ($offer -and $hit.Count -eq 1 -and $hit[0] -eq 'EVT.DISKRETRY') {
                        $r.Ticked = $false
                        $why[0] = 'Optional: ' + $why[0]
                    }
                }
                'SPACE' {
                    if ((-not $offer) -and $freeable -ge 1073741824) {
                        $offer = $true
                        $r.Ticked = $false
                        $why.Add('Optional: ' + [Fmt]::Bytes([double]$freeable) + ' of temporary files can be cleared')
                    }
                    if ($freeable -gt 0) { $r.What = $r.What + ' About ' + [Fmt]::Bytes([double]$freeable) + ' can be freed.' }
                }
                'RECYCLE' {
                    $offer = ($recycle -ge 104857600)
                    if ($offer) {
                        $why.Add('The Recycle Bin holds ' + [Fmt]::Bytes([double]$recycle))
                        $r.What = $r.What + ' It holds ' + [Fmt]::Bytes([double]$recycle) + '.'
                    }
                }
                'OFFICEQUICK' {
                    if ($office -ne 'c2r') { $offer = $false }
                    elseif ($mode -eq 'Verify' -and -not $offer) {
                        $offer = $true
                        $r.Ticked = $false
                        $why.Add('Optional: for an Office app that crashes, freezes or will not open')
                    }
                }
                'OFFICEONLINE' {
                    $quickOffered = $false
                    foreach ($x in $out) { if ($x.Id -eq 'OFFICEQUICK') { $quickOffered = $true } }
                    $offer = (($office -eq 'c2r') -and (($mode -eq 'Verify') -or $quickOffered))
                    if ($offer) { $why.Add('If Quick Repair does not help') }
                }
            }
            if (-not $offer) { continue }
            $r.Reason = ($why.ToArray() -join '; ')
            $out.Add($r)
        }
        return $out.ToArray()
    }

    # Shows the offers: one event each for the window, a ticked list for the console.
    static [void] Publish([Ctx]$ctx, [RepairInfo[]]$offers) {
        if ($offers.Length -eq 0) { return }
        [Ui]::Line('', '')
        [Ui]::Step('What OfficeRescue can fix for you')
        $ids = [System.Collections.Generic.List[string]]::new()
        foreach ($o in $offers) {
            [EventBus]::Emit('offer', @{ id = $o.Id; title = $o.Title; what = $o.What; time = $o.Time; minutes = $o.Minutes; restart = $o.Restart; internet = $o.Internet; ticked = $o.Ticked; caution = $o.Caution; reason = $ctx.Redactor.RedactText($o.Reason) })
            $mark = '[ ]'
            if ($o.Ticked) { $mark = '[x]'; $ids.Add($o.Id) }
            [Ui]::Info($mark + ' ' + $o.Id + '  ' + $o.Title + ' (' + $o.Time + ')')
            if ($o.Reason) { [Ui]::Info('      for: ' + $o.Reason) }
        }
        if ($ids.Count -gt 0) { [Ui]::Info('To fix the ticked ones: .\OfficeRescue.ps1 -Mode Repair -Fix ' + ($ids.ToArray() -join ',')) }
    }

    # Plain lines for a confirmation or a report: what will happen, how long, what to know first.
    static [string[]] Describe([RepairInfo[]]$list) {
        $lines = [System.Collections.Generic.List[string]]::new()
        $n = 1
        $minutes = 0
        $restart = $false
        $internet = $false
        foreach ($r in $list) {
            $lines.Add('  ' + [string]$n + '. ' + $r.Title + ' (' + $r.Time + ')')
            $n++
            $minutes += $r.Minutes
            if ($r.Restart) { $restart = $true }
            if ($r.Internet) { $internet = $true }
        }
        $lines.Add('')
        if ($minutes -le 2) { $lines.Add('This takes about a minute.') }
        else { $lines.Add('This takes up to about ' + [string]$minutes + ' minutes, sometimes longer on a slow PC.') }
        if ($restart) { $lines.Add('Windows may need a restart at the end to finish. Nothing restarts by itself: you choose when.') }
        if ($internet) { $lines.Add('Keep the internet connected.') }
        foreach ($r in $list) { if ($r.Caution) { $lines.Add($r.Title + ': ' + $r.Caution) } }
        return $lines.ToArray()
    }
}

class RepairOutcome {
    [string] $Id = ''
    [string] $Title = ''
    # fixed | clean (nothing needed fixing) | scheduled (finishes at the next restart) | partial | failed | skipped
    [string] $State = 'failed'
    [string] $Message = ''
    [bool] $Restart = $false

    RepairOutcome([RepairInfo]$info) {
        $this.Id = $info.Id
        $this.Title = $info.Title
    }

    [RepairOutcome] Set([string]$state, [string]$message) {
        $this.State = $state
        $this.Message = $message
        return $this
    }

    [bool] Good() { return (@('fixed', 'clean', 'scheduled') -contains $this.State) }

    # The state of the window's step row.
    [string] StepState() {
        switch ($this.State) {
            'fixed' { return 'ok' }
            'clean' { return 'ok' }
            'scheduled' { return 'ok' }
            'partial' { return 'warn' }
            'skipped' { return 'skip' }
        }
        return 'fail'
    }
}

# Runs a console tool while it works: the last lines it printed, the last percentage it showed and a progress
# event every few seconds, so the window can say how far a 30-minute repair has got.
class LiveRun {
    [bool] $Started = $false
    [bool] $TimedOut = $false
    [bool] $Cancelled = $false
    [int] $ExitCode = -1
    [double] $Percent = -1
    [string] $Error = ''
    [System.Collections.Generic.List[string]] $Lines

    LiveRun() { $this.Lines = [System.Collections.Generic.List[string]]::new() }

    # The last percentage in a line of tool output ("62.3%", "Total: 8%", "45 % complete"), or -1.
    static [double] PercentIn([string]$line) {
        $ms = [regex]::Matches([string]$line, '(\d{1,3}(?:[\.,]\d+)?)\s?%')
        if ($ms.Count -eq 0) { return -1 }
        $v = 0.0
        $txt = $ms[$ms.Count - 1].Groups[1].Value.Replace(',', '.')
        if (-not [double]::TryParse($txt, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$v)) { return -1 }
        if ($v -lt 0 -or $v -gt 100) { return -1 }
        return $v
    }

    hidden [void] Take([string]$line) {
        $t = ([string]$line).Replace([string][char]0, '').Trim()
        if ($t.Length -eq 0) { return }
        $p = [LiveRun]::PercentIn($t)
        if ($p -ge 0) { $this.Percent = $p; return }
        $this.Lines.Add($t)
        if ($this.Lines.Count -gt 200) { $this.Lines.RemoveRange(0, 50) }
    }

    [string] Text() { return ($this.Lines.ToArray() -join [Environment]::NewLine) }

    # $cancellable: whether a Stop may end the tool half way. Windows' repair tools are left to finish.
    [void] Run([Ctx]$ctx, [string]$file, [string[]]$argv, [int]$timeoutMinutes, [string]$label, [System.Text.Encoding]$encoding, [bool]$cancellable) {
        $p = $null
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        try {
            $psi = New-Object System.Diagnostics.ProcessStartInfo
            $psi.FileName = $file
            $psi.Arguments = [NativeProc]::JoinArgs($argv)
            $psi.UseShellExecute = $false
            $psi.CreateNoWindow = $true
            $psi.RedirectStandardOutput = $true
            $psi.RedirectStandardError = $true
            $psi.RedirectStandardInput = $true
            if ($null -ne $encoding) { $psi.StandardOutputEncoding = $encoding }
            $p = [System.Diagnostics.Process]::Start($psi)
            $this.Started = $true
            try { $p.StandardInput.Close() } catch { }
            $out = $p.StandardOutput.ReadLineAsync()
            $err = $p.StandardError.ReadLineAsync()
            $lastNote = -10.0
            $stopNoted = $false
            while ($true) {
                $got = $false
                if ($null -ne $out -and $out.IsCompleted) {
                    $line = $null
                    if (-not $out.IsFaulted) { $line = $out.Result }
                    if ($null -eq $line) { $out = $null } else { $this.Take($line); $out = $p.StandardOutput.ReadLineAsync(); $got = $true }
                }
                if ($null -ne $err -and $err.IsCompleted) {
                    $line = $null
                    if (-not $err.IsFaulted) { $line = $err.Result }
                    if ($null -eq $line) { $err = $null } else { $this.Take($line); $err = $p.StandardError.ReadLineAsync(); $got = $true }
                }
                if ($null -eq $out -and $null -eq $err) { break }
                $secs = $sw.Elapsed.TotalSeconds
                if ($secs -gt ($timeoutMinutes * 60)) {
                    $this.TimedOut = $true
                    try { $p.Kill() } catch { }
                    break
                }
                if ($ctx.Cancelled()) {
                    if ($cancellable) {
                        $this.Cancelled = $true
                        try { $p.Kill() } catch { }
                        break
                    }
                    if (-not $stopNoted) {
                        $stopNoted = $true
                        [Ui]::Warn('Stop was pressed: ' + $label + ' is left to finish (stopping it half way could damage Windows), then nothing else runs.')
                    }
                }
                if ($secs - $lastNote -ge 3) {
                    $lastNote = $secs
                    $text = $label + ': working, ' + [Fmt]::Dur($secs)
                    if ($this.Percent -ge 0) { $text = $label + ': ' + [string][Math]::Round($this.Percent, 0) + '%, ' + [Fmt]::Dur($secs) }
                    [EventBus]::Emit('progress', @{ text = $text; done = [Math]::Max(0, [Math]::Round($this.Percent, 0)); total = 100 })
                    [Ui]::Progress($text)
                }
                if (-not $got) { Start-Sleep -Milliseconds 250 }
            }
            [void]$p.WaitForExit(15000)
            if ($p.HasExited) { $this.ExitCode = $p.ExitCode }
        }
        catch { $this.Error = $_.Exception.Message }
        finally {
            [Ui]::EndProgress()
            if ($null -ne $p) { $p.Dispose() }
        }
    }
}

class SweepResult {
    [long] $Bytes = 0
    [int] $Files = 0
    [int] $Skipped = 0
    [bool] $Partial = $false
}

# Measures, or deletes, old files below one folder. It never follows a junction or a symbolic link, never
# leaves the folder it was given, and stops at its limits.
class TempSweep {
    static [SweepResult] Walk([string]$root, [double]$minAgeHours, [bool]$delete, [int]$maxFiles, [int]$maxSeconds) {
        $res = [SweepResult]::new()
        if ([string]::IsNullOrWhiteSpace($root) -or -not [System.IO.Directory]::Exists($root)) { return $res }
        if ([FsClean]::IsReparse($root)) { return $res }
        $cut = [datetime]::UtcNow.AddHours(-$minAgeHours)
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $stack = [System.Collections.Generic.Stack[string]]::new()
        $dirs = [System.Collections.Generic.List[string]]::new()
        # when each folder was last changed before the sweep (deleting files inside changes it)
        $stamps = [System.Collections.Generic.List[datetime]]::new()
        $stack.Push($root)
        while ($stack.Count -gt 0) {
            if ($res.Files + $res.Skipped -ge $maxFiles -or $sw.Elapsed.TotalSeconds -ge $maxSeconds) { $res.Partial = $true; break }
            $dir = $stack.Pop()
            $files = @()
            $subs = @()
            try { $files = @([System.IO.Directory]::GetFiles($dir)) } catch { $res.Skipped++ }
            try { $subs = @([System.IO.Directory]::GetDirectories($dir)) } catch { }
            foreach ($f in $files) {
                if ($res.Files + $res.Skipped -ge $maxFiles) { $res.Partial = $true; break }
                try {
                    $fi = [System.IO.FileInfo]::new($f)
                    if (($fi.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) { continue }
                    if ($fi.LastWriteTimeUtc -gt $cut) { continue }
                    $len = [long]$fi.Length
                    if ($delete) {
                        if (($fi.Attributes -band [System.IO.FileAttributes]::ReadOnly) -ne 0) { $fi.Attributes = [System.IO.FileAttributes]::Normal }
                        $fi.Delete()
                    }
                    $res.Bytes += $len
                    $res.Files++
                }
                catch { $res.Skipped++ }
            }
            if ($res.Partial) { break }
            foreach ($s in $subs) {
                if ([FsClean]::IsReparse($s)) { continue }
                $stack.Push($s)
                $dirs.Add($s)
                $when = [datetime]::UtcNow
                try { $when = [System.IO.Directory]::GetLastWriteTimeUtc($s) } catch { }
                $stamps.Add($when)
            }
        }
        if ($delete) {
            # empty folders left behind go too, deepest first; the root itself stays
            for ($i = $dirs.Count - 1; $i -ge 0; $i--) {
                if ($stamps[$i] -gt $cut) { continue }
                try {
                    if (@([System.IO.Directory]::GetFileSystemEntries($dirs[$i])).Count -eq 0) { [System.IO.Directory]::Delete($dirs[$i], $false) }
                }
                catch { }
            }
        }
        return $res
    }

    # The folders "Free up disk space" works on: (folder, minimum age in hours) pairs.
    static [object[]] Places() {
        $l = [System.Collections.Generic.List[object]]::new()
        $l.Add(@([System.IO.Path]::GetTempPath(), 48.0))
        $win = [EnvUtil]::Get('SystemRoot')
        if ($win) {
            # a week, so the logs of a recent failed install stay for the next diagnosis
            $l.Add(@([EnvUtil]::Join($win, 'Temp'), 168.0))
            $l.Add(@([EnvUtil]::Join($win, 'SoftwareDistribution\Download'), 0.0))
            $l.Add(@([EnvUtil]::Join($win, 'ServiceProfiles\NetworkService\AppData\Local\Microsoft\Windows\DeliveryOptimization\Cache'), 0.0))
        }
        return $l.ToArray()
    }

    # What "Free up disk space" would free, measured within a few seconds.
    static [long] Freeable() {
        $total = [long]0
        foreach ($pl in [TempSweep]::Places()) {
            $r = [TempSweep]::Walk([string]$pl[0], [double]$pl[1], $false, 200000, 4)
            $total += $r.Bytes
        }
        return $total
    }

    # Size of the Recycle Bin of the account OfficeRescue runs as, or -1.
    static [long] RecycleBytes() {
        $sum = [long]-1
        try {
            $shell = New-Object -ComObject Shell.Application
            $bin = $shell.Namespace(10)
            if ($null -ne $bin) {
                $sum = 0
                $sw = [System.Diagnostics.Stopwatch]::StartNew()
                foreach ($it in $bin.Items()) {
                    try { $sum += [long]$it.Size } catch { }
                    if ($sw.Elapsed.TotalSeconds -gt 5) { break }
                }
            }
        }
        catch { $sum = -1 }
        return $sum
    }
}

# Where a repair keeps the copy of what it changes: the protected work folder, or the reports folder when
# no work folder could be made.
class RepairBackup {
    static [string] Dir([Ctx]$ctx) {
        $base = $ctx.WorkDir
        if ([string]::IsNullOrEmpty($base) -or $ctx.WorkProblem) { $base = $ctx.OutDir }
        if ([string]::IsNullOrEmpty($base)) { $base = [System.IO.Path]::GetTempPath() }
        return [FsUtil]::EnsureDir([EnvUtil]::Join($base, ('backup-' + $ctx.Stamp)))
    }

    # reg.exe export of one key below HKLM; returns the file, or '' when it failed.
    static [string] Key([Ctx]$ctx, [string]$subKey, [string]$name) {
        try {
            $file = [EnvUtil]::Join([RepairBackup]::Dir($ctx), ($name + '.reg'))
            $r = [NativeProc]::Run([NativeProc]::Sys32('reg.exe'), @('export', ('HKLM\' + $subKey), $file, '/y', '/reg:64'), 60)
            if ($r.Ok() -and [System.IO.File]::Exists($file)) { $ctx.Log.Info('saved a copy of HKLM\' + $subKey + ' to ' + $file); return $file }
            $ctx.Log.Warn('copy of HKLM\' + $subKey + ' failed: ' + $r.Combined())
        }
        catch { $ctx.Log.Warn('copy of HKLM\' + $subKey + ' failed: ' + $_.Exception.Message) }
        return ''
    }
}

# Remembers, across a restart, what the person should do next ("Fix Office for me"), so the window can say
# so when it is opened again. One small text file in the work folder.
class ResumeNote {
    static [string] Path([string]$workDir) {
        if ([string]::IsNullOrEmpty($workDir)) { return '' }
        return [EnvUtil]::Join($workDir, 'next-step.txt')
    }

    static [void] Write([string]$workDir, [string]$action, [string]$why) {
        $p = [ResumeNote]::Path($workDir)
        if ($p.Length -eq 0) { return }
        try {
            $text = [datetime]::UtcNow.ToString('o') + [Environment]::NewLine + $action + [Environment]::NewLine + ([string]$why).Replace([Environment]::NewLine, ' ')
            [System.IO.File]::WriteAllText($p, $text, [System.Text.UTF8Encoding]::new($false))
        }
        catch { }
    }

    # @{ Action; Why } when a note younger than three days exists, else $null.
    static [hashtable] Read([string]$workDir) {
        $p = [ResumeNote]::Path($workDir)
        if ($p.Length -eq 0 -or -not [System.IO.File]::Exists($p)) { return $null }
        try {
            $lines = [System.IO.File]::ReadAllLines($p)
            if ($lines.Length -lt 2) { return $null }
            $when = [datetime]::MinValue
            if (-not [datetime]::TryParse($lines[0], [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::RoundtripKind, [ref]$when)) { return $null }
            if (([datetime]::UtcNow - $when.ToUniversalTime()).TotalDays -gt 3) { return $null }
            $why = ''
            if ($lines.Length -ge 3) { $why = $lines[2] }
            return @{ Action = $lines[1].Trim(); Why = $why; When = $when.ToUniversalTime() }
        }
        catch { return $null }
        return $null   # not reached; keeps every code path returning
    }

    # Whether Windows has started again since a moment (UTC). When that cannot be told, it is assumed.
    static [bool] RestartedSince([datetime]$whenUtc) {
        $os = [CimUtil]::First('Win32_OperatingSystem')
        if ($null -eq $os -or $null -eq $os.LastBootUpTime) { return $true }
        try { return (([datetime]$os.LastBootUpTime).ToUniversalTime() -gt $whenUtc) } catch { return $true }
        return $true   # not reached; keeps every code path returning
    }

    static [void] Clear([string]$workDir) {
        $p = [ResumeNote]::Path($workDir)
        try { if ($p.Length -gt 0 -and [System.IO.File]::Exists($p)) { [System.IO.File]::Delete($p) } } catch { }
    }
}

class Repairer {
    [Ctx] $Ctx
    [bool] $Managed = $false
    [System.Collections.Generic.List[RepairOutcome]] $Done

    Repairer([Ctx]$ctx) {
        $this.Ctx = $ctx
        $this.Done = [System.Collections.Generic.List[RepairOutcome]]::new()
        try { $this.Managed = [RepairCatalog]::IsManaged() } catch { $this.Managed = $false }
    }

    hidden [void] Say([string]$line) {
        [Ui]::Info($line)
        $this.Ctx.Log.Info($line)
    }

    # Runs the repairs in catalog order. Each one is a step of its own in the window.
    [RepairOutcome[]] Run([string[]]$ids) {
        $c = $this.Ctx
        $stopped = $false
        foreach ($id in $ids) {
            $info = [RepairCatalog]::Find($id)
            if ($null -eq $info) { continue }
            $phase = 'fix-' + $info.Id.ToLowerInvariant()
            $o = [RepairOutcome]::new($info)
            if ($stopped -or $c.Cancelled()) {
                $stopped = $true
                [void]$o.Set('skipped', 'Not run: Stop was pressed.')
            }
            elseif ($info.NotOnManaged -and $this.Managed) {
                [void]$o.Set('skipped', 'Not changed: this is a work or school PC, where this setting usually comes from the organisation. Ask your IT team.')
            }
            else {
                [EventBus]::Phase($phase, 'start', $info.Time)
                [Ui]::Step($info.Title)
                try {
                    if ($c.DryRun) { [void]$o.Set('skipped', 'Preview only: nothing was changed.'); [Ui]::Info('[dry-run] would run: ' + $info.Title) }
                    else { $o = $this.RunOne($info) }
                }
                catch { [void]$o.Set('failed', ('It stopped with an error: ' + $_.Exception.Message)) }
            }
            if ($o.Good()) { [Ui]::Ok($info.Title + ': ' + $o.Message) }
            elseif ($o.State -eq 'skipped') { [Ui]::Info($info.Title + ': ' + $o.Message) }
            else { [Ui]::Warn($info.Title + ': ' + $o.Message) }
            $c.Log.Info('repair ' + $info.Id + ': ' + $o.State + ' - ' + $o.Message)
            [EventBus]::Phase($phase, $o.StepState(), $o.Message)
            [EventBus]::Emit('fixed', @{ id = $o.Id; title = $o.Title; state = $o.State; message = $o.Message; restart = $o.Restart })
            $this.Done.Add($o)
        }
        return $this.Done.ToArray()
    }

    hidden [RepairOutcome] RunOne([RepairInfo]$info) {
        switch ($info.Id) {
            'SERVICES' { return $this.Services($info) }
            'TEMPDIR' { return $this.TempDir($info) }
            'CLOCK' { return $this.Clock($info) }
            'DNS' { return $this.Dns($info) }
            'PROXY' { return $this.Proxy($info) }
            'HOSTS' { return $this.Hosts($info) }
            'TLS12' { return $this.Tls12($info) }
            'MSIPOLICY' { return $this.MsiPolicy($info) }
            'UPDATESOURCE' { return $this.UpdateSource($info) }
            'PAGEFILE' { return $this.PageFile($info) }
            'SPACE' { return $this.Space($info) }
            'RECYCLE' { return $this.Recycle($info) }
            'WMI' { return $this.Wmi($info) }
            'DRIVE' { return $this.Drive($info) }
            'WINHEALTH' { return $this.WinHealth($info) }
            'OFFICEQUICK' { return $this.OfficeRepair($info, 'QuickRepair', 45) }
            'OFFICEONLINE' { return $this.OfficeRepair($info, 'FullRepair', 150) }
        }
        return ([RepairOutcome]::new($info)).Set('failed', 'OfficeRescue does not know this repair.')
    }

    # services

    hidden [object] Service([string]$name) { return [CimUtil]::First('Win32_Service', '', ("Name='" + $name + "'")) }

    # Turns a disabled service back on. $start: demand (Manual) or auto (Automatic). Returns '' or the problem.
    hidden [string] Enable([string]$name, [string]$start, [bool]$run) {
        $svc = $this.Service($name)
        if ($null -eq $svc) { return '' }
        if ([string]$svc.StartMode -eq 'Disabled') {
            if (([RepairBackup]::Key($this.Ctx, ('SYSTEM\CurrentControlSet\Services\' + $name), ('service-' + $name))).Length -eq 0) {
                return 'a copy of its settings could not be saved first, so it was not changed'
            }
            $r = [NativeProc]::Run([NativeProc]::Sys32('sc.exe'), @('config', $name, 'start=', $start), 30)
            if (-not $r.Ok()) {
                # some services refuse sc.exe even for an administrator; their registry value still works
                $value = 3
                if ($start -eq 'auto') { $value = 2 }
                try {
                    $base = [RegEdit]::OpenBase('64')
                    try {
                        $k = $base.OpenSubKey(('SYSTEM\CurrentControlSet\Services\' + $name), $true)
                        if ($null -eq $k) { return ('its settings could not be opened (' + [Fmt]::Trunc($r.Combined(), 80) + ')') }
                        try { $k.SetValue('Start', $value, [Microsoft.Win32.RegistryValueKind]::DWord) } finally { $k.Dispose() }
                    }
                    finally { $base.Dispose() }
                }
                catch { return ('Windows refused the change: ' + $_.Exception.Message) }
            }
            $this.Ctx.Log.Info('service ' + $name + ' start type set to ' + $start)
        }
        if ($run) {
            $now = $this.Service($name)
            if ($null -ne $now -and [string]$now.State -ne 'Running') {
                try { Start-Service -Name $name -ErrorAction Stop } catch { return ('it is switched on, but it did not start yet (a restart starts it): ' + $_.Exception.Message) }
            }
        }
        return ''
    }

    hidden [RepairOutcome] Services([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        $targets = @(
            @('msiserver', 'demand', $false, 'Windows Installer'),
            @('CryptSvc', 'auto', $true, 'Cryptographic Services'),
            @('Winmgmt', 'auto', $true, 'Windows Management Instrumentation'),
            @('Schedule', 'auto', $true, 'Task Scheduler'),
            @('ClickToRunSvc', 'auto', $true, 'Office Click-to-Run')
        )
        $fixed = [System.Collections.Generic.List[string]]::new()
        $bad = [System.Collections.Generic.List[string]]::new()
        foreach ($t in $targets) {
            $svc = $this.Service([string]$t[0])
            if ($null -eq $svc) { continue }
            $was = [string]$svc.StartMode
            $problem = $this.Enable([string]$t[0], [string]$t[1], [bool]$t[2])
            if ($problem.Length -gt 0) { $bad.Add([string]$t[3] + ': ' + $problem) }
            elseif ($was -eq 'Disabled') { $fixed.Add([string]$t[3]) }
        }
        if ($bad.Count -gt 0) {
            $state = 'failed'
            if ($fixed.Count -gt 0) { $state = 'partial' }
            return $o.Set($state, ('Could not turn on: ' + ($bad.ToArray() -join '; ')))
        }
        if ($fixed.Count -eq 0) { return $o.Set('clean', 'All of them were already on.') }
        return $o.Set('fixed', ('Turned back on: ' + ($fixed.ToArray() -join ', ') + '.'))
    }

    hidden [RepairOutcome] TempDir([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        $made = [System.Collections.Generic.List[string]]::new()
        foreach ($n in @('TEMP', 'TMP')) {
            $p = [EnvUtil]::Get($n)
            if ([string]::IsNullOrEmpty($p)) { continue }
            if ([System.IO.Directory]::Exists($p)) { continue }
            try { [void][System.IO.Directory]::CreateDirectory($p); $made.Add($p) }
            catch { return $o.Set('failed', ('The folder ' + $p + ' could not be created: ' + $_.Exception.Message)) }
        }
        $tmp = [EnvUtil]::Get('TEMP')
        if ($tmp -and ([FsUtil]::FirstWritable([string[]]@($tmp))).Length -eq 0) {
            return $o.Set('failed', 'The TEMP folder exists, but Windows does not let this account write to it. Signing out and back in, or a new Windows user account, usually fixes that.')
        }
        if ($made.Count -eq 0) { return $o.Set('clean', 'The TEMP folder is there and writable.') }
        return $o.Set('fixed', ('Created ' + ($made.ToArray() -join ', ') + '.'))
    }

    # network

    hidden [double] Skew() {
        $http = [NetUtil]::HttpProbe('https://go.microsoft.com/', 8000)
        if (-not $http.Date) { $http = [NetUtil]::HttpProbe('https://download.microsoft.com/', 8000) }
        if (-not $http.Date) { return [double]::NaN }
        return [NetUtil]::SkewMinutes([string]$http.Date)
    }

    hidden [RepairOutcome] Clock([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        $problem = $this.Enable('W32Time', 'demand', $true)
        if ($problem.Length -gt 0) { return $o.Set('failed', ('The Windows Time service could not be started: ' + $problem)) }
        $w32 = [NativeProc]::Sys32('w32tm.exe')
        $r = [NativeProc]::Run($w32, @('/resync', '/force'), 60)
        if ((-not $r.Ok()) -and (-not $this.Managed)) {
            # no usable time server configured: use Microsoft's, which is also what Windows uses out of the box
            if (([RepairBackup]::Key($this.Ctx, 'SYSTEM\CurrentControlSet\Services\W32Time\Parameters', 'time-settings')).Length -gt 0) {
                [void][NativeProc]::Run($w32, @('/config', '/manualpeerlist:time.windows.com,0x8', '/syncfromflags:manual', '/update'), 60)
                Start-Sleep -Seconds 2
                $r = [NativeProc]::Run($w32, @('/resync', '/force'), 60)
            }
        }
        $skew = $this.Skew()
        if ([double]::IsNaN($skew)) {
            if ($r.Ok()) { return $o.Set('fixed', 'The clock was set from the internet.') }
            return $o.Set('failed', ('Windows could not reach a time server: ' + [Fmt]::Trunc($r.Combined(), 120)))
        }
        $abs = [Math]::Abs($skew)
        if ($abs -le 5) { return $o.Set('fixed', 'The clock is right now.') }
        if ($abs -ge 55 -and ([Math]::Abs($abs - [Math]::Round($abs / 60.0) * 60.0) -le 5)) {
            return $o.Set('partial', ('The clock is still about ' + [string][Math]::Round($abs / 60.0) + ' hour(s) off, which usually means the time zone is wrong. Set it in Settings > Time & language > Date & time.'))
        }
        return $o.Set('failed', ('The clock is still about ' + [string][Math]::Round($abs, 0) + ' minutes off. Set it in Settings > Time & language > Date & time ("Set time automatically", then "Sync now").'))
    }

    hidden [RepairOutcome] Dns([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        $r = [NativeProc]::Run([NativeProc]::Sys32('ipconfig.exe'), @('/flushdns'), 30)
        if ($r.Ok()) { return $o.Set('fixed', 'The cache is cleared.') }
        return $o.Set('failed', ('ipconfig did not clear it: ' + [Fmt]::Trunc($r.Combined(), 120)))
    }

    static [bool] WinHttpProxySet() {
        $blob = [RegUtil]::Get('HKLM', '64', 'SOFTWARE\Microsoft\Windows\CurrentVersion\Internet Settings\Connections', 'WinHttpSettings')
        if ($blob -is [byte[]] -and $blob.Length -gt 12) { return ((([int]$blob[8]) -band 2) -ne 0) }
        return $false
    }

    hidden [RepairOutcome] Proxy([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        if (-not [Repairer]::WinHttpProxySet()) { return $o.Set('clean', 'No system proxy is set any more.') }
        $copy = [RepairBackup]::Key($this.Ctx, 'SOFTWARE\Microsoft\Windows\CurrentVersion\Internet Settings\Connections', 'proxy-settings')
        if ($copy.Length -eq 0) { return $o.Set('failed', 'A copy of the setting could not be saved first, so it was not changed.') }
        $netsh = [NativeProc]::Sys32('netsh.exe')
        $before = [NativeProc]::Run($netsh, @('winhttp', 'show', 'proxy'), 30)
        $this.Ctx.Log.Info('system proxy before the reset: ' + $before.Combined())
        $r = [NativeProc]::Run($netsh, @('winhttp', 'reset', 'proxy'), 30)
        if ((-not $r.Ok()) -or [Repairer]::WinHttpProxySet()) { return $o.Set('failed', ('netsh did not reset it: ' + [Fmt]::Trunc($r.Combined(), 120))) }
        return $o.Set('fixed', 'Windows connects directly again. (Before, it was: ' + [Fmt]::Trunc(($before.Combined() -replace '\s+', ' ').Trim(), 120) + ')')
    }

    hidden [RepairOutcome] Hosts([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        $path = [HostsFile]::Path()
        if (-not [System.IO.File]::Exists($path)) { return $o.Set('clean', 'There is no hosts file.') }
        $bytes = [System.IO.File]::ReadAllBytes($path)
        $enc = [System.Text.Encoding]::Default
        if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) { $enc = [System.Text.UTF8Encoding]::new($true) }
        elseif ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) { $enc = [System.Text.UnicodeEncoding]::new($false, $true) }
        $text = $enc.GetString($bytes)
        if ($text.Length -gt 0 -and $text[0] -eq [char]0xFEFF) { $text = $text.Substring(1) }
        $lines = [regex]::Split($text, '\r?\n')
        $new = [HostsFile]::Unblock($lines, ('turned off by OfficeRescue ' + [datetime]::Now.ToString('yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)))
        $count = 0
        foreach ($l in $lines) { if ([HostsFile]::Kind($l) -eq 'office') { $count++ } }
        if ($count -eq 0) { return $o.Set('clean', 'No line blocks a server Office needs.') }
        $copy = [EnvUtil]::Join([RepairBackup]::Dir($this.Ctx), 'hosts')
        try { [System.IO.File]::Copy($path, $copy, $true) }
        catch { return $o.Set('failed', ('A copy of the hosts file could not be saved first, so it was not changed: ' + $_.Exception.Message)) }
        $fi = [System.IO.FileInfo]::new($path)
        $wasReadOnly = $fi.IsReadOnly
        try {
            if ($wasReadOnly) { $fi.IsReadOnly = $false }
            [System.IO.File]::WriteAllText($path, ($new -join "`r`n"), $enc)
        }
        catch { return $o.Set('failed', ('Windows did not let OfficeRescue change the hosts file (security software often protects it): ' + $_.Exception.Message)) }
        finally { try { if ($wasReadOnly) { $fi.IsReadOnly = $true } } catch { } }
        [void][NativeProc]::Run([NativeProc]::Sys32('ipconfig.exe'), @('/flushdns'), 30)
        return $o.Set('fixed', ('Turned off ' + [string]$count + ' line(s). The old file is saved as ' + $copy + '.'))
    }

    hidden [RepairOutcome] Tls12([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        $key = 'SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.2\Client'
        if ([RegUtil]::GetInt('HKLM', '64', $key, 'Enabled', -99) -ne 0 -and [RegUtil]::GetInt('HKLM', '64', $key, 'DisabledByDefault', 0) -ne 1) {
            return $o.Set('clean', 'TLS 1.2 is already on.')
        }
        $copy = [RepairBackup]::Key($this.Ctx, $key, 'tls12-client')
        if ($copy.Length -eq 0) { return $o.Set('failed', 'A copy of the setting could not be saved first, so it was not changed.') }
        try {
            $base = [RegEdit]::OpenBase('64')
            try {
                $k = $base.OpenSubKey($key, $true)
                if ($null -eq $k) { return $o.Set('failed', 'The setting could not be opened.') }
                try {
                    $k.SetValue('Enabled', 1, [Microsoft.Win32.RegistryValueKind]::DWord)
                    $k.SetValue('DisabledByDefault', 0, [Microsoft.Win32.RegistryValueKind]::DWord)
                }
                finally { $k.Dispose() }
            }
            finally { $base.Dispose() }
        }
        catch { return $o.Set('failed', ('Windows refused the change: ' + $_.Exception.Message)) }
        $o.Restart = $true
        return $o.Set('fixed', ('TLS 1.2 is on again after a restart. The old setting is saved as ' + $copy + '.'))
    }

    hidden [RepairOutcome] MsiPolicy([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        $key = 'SOFTWARE\Policies\Microsoft\Windows\Installer'
        if ([RegUtil]::GetInt('HKLM', '64', $key, 'DisableMSI', 0) -eq 0) { return $o.Set('clean', 'Windows Installer is not blocked.') }
        $copy = [RepairBackup]::Key($this.Ctx, $key, 'installer-policy')
        if ($copy.Length -eq 0) { return $o.Set('failed', 'A copy of the setting could not be saved first, so it was not changed.') }
        try {
            $base = [RegEdit]::OpenBase('64')
            try {
                $k = $base.OpenSubKey($key, $true)
                if ($null -ne $k) { try { $k.DeleteValue('DisableMSI', $false) } finally { $k.Dispose() } }
            }
            finally { $base.Dispose() }
        }
        catch { return $o.Set('failed', ('Windows refused the change: ' + $_.Exception.Message)) }
        return $o.Set('fixed', ('The block is removed. The old setting is saved as ' + $copy + '.'))
    }

    hidden [RepairOutcome] UpdateSource([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        $changed = [System.Collections.Generic.List[string]]::new()
        $cfg = 'SOFTWARE\Microsoft\Office\ClickToRun\Configuration'
        $url = [RegUtil]::GetString('HKLM', '64', $cfg, 'UpdateUrl')
        if ($url -and ($url -match '^[A-Za-z]:\\') -and -not [System.IO.Directory]::Exists($url)) {
            $copy = [RepairBackup]::Key($this.Ctx, $cfg, 'office-update-source')
            if ($copy.Length -eq 0) { return $o.Set('failed', 'A copy of the setting could not be saved first, so it was not changed.') }
            if ([RegEdit]::DeleteValue($cfg, 'UpdateUrl', $this.Ctx)) { $changed.Add('the Click-to-Run update source (copy: ' + $copy + ')') }
        }
        $pol = 'SOFTWARE\Policies\Microsoft\office\16.0\common\officeupdate'
        $path = [RegUtil]::GetString('HKLM', '64', $pol, 'updatepath')
        if ($path -and ($path -match '^[A-Za-z]:\\') -and -not [System.IO.Directory]::Exists($path) -and -not $this.Managed) {
            $copy = [RepairBackup]::Key($this.Ctx, $pol, 'office-update-policy')
            if ($copy.Length -gt 0) {
                try {
                    $base = [RegEdit]::OpenBase('64')
                    try {
                        $k = $base.OpenSubKey($pol, $true)
                        if ($null -ne $k) { try { $k.DeleteValue('updatepath', $false); $changed.Add('the update-path policy (copy: ' + $copy + ')') } finally { $k.Dispose() } }
                    }
                    finally { $base.Dispose() }
                }
                catch { return $o.Set('failed', ('Windows refused the change: ' + $_.Exception.Message)) }
            }
        }
        if ($changed.Count -eq 0) { return $o.Set('clean', 'Office already gets its updates from Microsoft.') }
        return $o.Set('fixed', ('Removed ' + ($changed.ToArray() -join ' and ') + '.'))
    }

    hidden [RepairOutcome] PageFile([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        $cs = [CimUtil]::First('Win32_ComputerSystem')
        if ($null -eq $cs) { return $o.Set('failed', ('Windows did not answer: ' + [CimUtil]::LastError)) }
        if ([bool]$cs.AutomaticManagedPagefile) { return $o.Set('clean', 'Windows already manages the page file.') }
        $copy = [RepairBackup]::Key($this.Ctx, 'SYSTEM\CurrentControlSet\Control\Session Manager\Memory Management', 'page-file-settings')
        if ($copy.Length -eq 0) { return $o.Set('failed', 'A copy of the setting could not be saved first, so it was not changed.') }
        try { Set-CimInstance -InputObject $cs -Property @{ AutomaticManagedPagefile = $true } -ErrorAction Stop }
        catch { return $o.Set('failed', ('Windows refused the change: ' + $_.Exception.Message)) }
        $o.Restart = $true
        return $o.Set('fixed', 'Windows manages the page file again from the next restart.')
    }

    # space

    hidden [RepairOutcome] Space([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        $drive = [EnvUtil]::Get('SystemDrive') + '\'
        $freeBefore = [long]-1
        try { $freeBefore = [long]([System.IO.DriveInfo]::new($drive)).AvailableFreeSpace } catch { }
        $total = [long]0
        $notes = [System.Collections.Generic.List[string]]::new()
        $places = [TempSweep]::Places()
        for ($i = 0; $i -lt $places.Length; $i++) {
            $dir = [string]$places[$i][0]
            $age = [double]$places[$i][1]
            if (-not [System.IO.Directory]::Exists($dir)) { continue }
            [EventBus]::Emit('progress', @{ text = ('Clearing ' + $dir); done = $i; total = $places.Length })
            $isUpdates = $dir -match '(?i)SoftwareDistribution\\Download$'
            $isSharing = $dir -match '(?i)DeliveryOptimization\\Cache$'
            $restartWu = $false
            if ($isUpdates) {
                if (@(Get-Process -Name 'TiWorker' -ErrorAction SilentlyContinue).Count -gt 0) { $notes.Add('Windows Update downloads were left alone: Windows is installing updates right now'); continue }
                $wu = $this.Service('wuauserv')
                if ($null -ne $wu -and [string]$wu.State -eq 'Running') {
                    try { Stop-Service -Name 'wuauserv' -Force -ErrorAction Stop; $restartWu = $true }
                    catch { $notes.Add('Windows Update downloads were left alone: the update service did not stop'); continue }
                }
            }
            if ($isSharing -and (Get-Command -Name Delete-DeliveryOptimizationCache -ErrorAction SilentlyContinue)) {
                $size = [TempSweep]::Walk($dir, 0.0, $false, 500000, 30)
                try { Delete-DeliveryOptimizationCache -Force -ErrorAction Stop; $total += $size.Bytes; continue }
                catch { $this.Ctx.Log.Warn('Delete-DeliveryOptimizationCache: ' + $_.Exception.Message) }
            }
            try {
                $r = [TempSweep]::Walk($dir, $age, $true, 500000, 240)
                $total += $r.Bytes
                $this.Ctx.Log.Info('cleared ' + $dir + ': ' + [string]$r.Files + ' file(s), ' + [Fmt]::Bytes([double]$r.Bytes) + ', ' + [string]$r.Skipped + ' in use')
            }
            finally {
                if ($restartWu) { try { Start-Service -Name 'wuauserv' -ErrorAction Stop } catch { } }
            }
        }
        $freeAfter = [long]-1
        try { $freeAfter = [long]([System.IO.DriveInfo]::new($drive)).AvailableFreeSpace } catch { }
        $msg = 'Freed ' + [Fmt]::Bytes([double]$total) + '.'
        if ($freeAfter -ge 0) { $msg = $msg + ' ' + [Fmt]::Bytes([double]$freeAfter) + ' is free on ' + $drive.TrimEnd([char]'\') + ' now.' }
        if ($notes.Count -gt 0) { $msg = $msg + ' ' + ($notes.ToArray() -join '. ') + '.' }
        if ($total -le 0) { return $o.Set('clean', ('There was nothing old enough to delete. ' + $msg).Trim()) }
        return $o.Set('fixed', $msg)
    }

    hidden [RepairOutcome] Recycle([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        $size = [TempSweep]::RecycleBytes()
        if ($size -eq 0) { return $o.Set('clean', 'The Recycle Bin is already empty.') }
        try { Clear-RecycleBin -Force -ErrorAction Stop }
        catch { return $o.Set('failed', ('Windows did not empty it: ' + $_.Exception.Message)) }
        $msg = 'Emptied.'
        if ($size -gt 0) { $msg = 'Emptied (' + [Fmt]::Bytes([double]$size) + ').' }
        return $o.Set('fixed', $msg)
    }

    # Windows

    static [bool] WmiInconsistent([NativeResult]$r) {
        if ($r.Combined() -match '(?i)\binconsistent\b|not consistent') { return $true }
        return ($r.Started -and -not $r.TimedOut -and $r.ExitCode -ne 0)
    }

    hidden [RepairOutcome] Wmi([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        $tool = [NativeProc]::Sys32('wbem\winmgmt.exe')
        [void]$this.Enable('Winmgmt', 'auto', $true)
        $check = [NativeProc]::Run($tool, @('/verifyrepository'), 300)
        if (-not [Repairer]::WmiInconsistent($check)) {
            if ([CimUtil]::Query('Win32_Service').Count -gt 0) { return $o.Set('clean', 'The WMI database is consistent and answers again.') }
        }
        [EventBus]::Emit('progress', @{ text = 'Rebuilding the WMI database'; done = 0; total = 0 })
        $salvage = [NativeProc]::Run($tool, @('/salvagerepository'), 600)
        $again = [NativeProc]::Run($tool, @('/verifyrepository'), 300)
        if ([Repairer]::WmiInconsistent($again)) {
            return $o.Set('failed', ('winmgmt could not rebuild it: ' + [Fmt]::Trunc($salvage.Combined(), 160) + ' Repairing Windows system files may help; if not, Windows needs a repair install.'))
        }
        $o.Restart = $true
        return $o.Set('fixed', 'The WMI database was rebuilt. Restart Windows to finish.')
    }

    # chkdsk's exit codes: 0 no errors, 1 errors found and fixed, 2 clean-up done or needed, 3 errors that
    # need the drive offline. What to do next for each.
    static [string] DriveVerdict([int]$code) {
        switch ($code) {
            0 { return 'clean' }
            1 { return 'fixed' }
            2 { return 'schedule' }
            3 { return 'schedule' }
        }
        return 'failed'
    }

    hidden [RepairOutcome] Drive([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        $drive = [EnvUtil]::Get('SystemDrive')
        $vol = [CimUtil]::First('Win32_Volume', '', ("DriveLetter='" + $drive + "'"))
        if ($null -ne $vol -and [bool]$vol.DirtyBitSet) {
            $o.Restart = $true
            return $o.Set('scheduled', 'Windows has already marked the drive for a check: it runs during the next restart. Let it finish.')
        }
        $run = [LiveRun]::new()
        $run.Run($this.Ctx, [NativeProc]::Sys32('chkdsk.exe'), @($drive, '/scan'), 90, 'Disk check', $null, $false)
        if (-not $run.Started) { return $o.Set('failed', ('chkdsk could not be started: ' + $run.Error)) }
        if ($run.TimedOut) { return $o.Set('failed', 'chkdsk did not finish within 90 minutes, so it was stopped. Restart Windows and try again.') }
        $this.Ctx.Log.Info('chkdsk /scan exit ' + [string]$run.ExitCode + ': ' + [Fmt]::Trunc($run.Text(), 400))
        switch ([Repairer]::DriveVerdict($run.ExitCode)) {
            'clean' { return $o.Set('clean', 'No errors were found on the drive.') }
            'fixed' { return $o.Set('fixed', 'Errors were found and fixed while Windows was running.') }
            'schedule' {
                $set = [NativeProc]::Run([NativeProc]::Sys32('fsutil.exe'), @('dirty', 'set', $drive), 30)
                if (-not $set.Ok()) { return $o.Set('failed', ('chkdsk found errors it can only fix at start-up, but the repair could not be booked: ' + [Fmt]::Trunc($set.Combined(), 120))) }
                $o.Restart = $true
                return $o.Set('scheduled', 'chkdsk found errors it can only fix while Windows starts. They are fixed during the next restart, which takes longer than usual. Do not turn the PC off while it runs.')
            }
        }
        return $o.Set('failed', ('chkdsk stopped with code ' + [string]$run.ExitCode + ': ' + [Fmt]::Trunc($run.Text(), 160)))
    }

    # DISM's way of saying it could not get repair files (from Windows Update or elsewhere).
    static [bool] DismNoSource([int]$code) {
        $hex = '0x{0:X8}' -f $code
        return (@('0x800F081F', '0x800F0906', '0x800F0907', '0x800F0950', '0x800F0954') -contains $hex)
    }

    # What System File Checker did, read from the lines it wrote to CBS.log during this run.
    # 'unknown' when it left no [SR] line at all: it did not get as far as checking.
    static [string] SfcVerdict([string[]]$lines) {
        $cannot = 0
        $repaired = 0
        $checked = 0
        foreach ($l in $lines) {
            if ($l -notmatch '\[SR\]') { continue }
            $checked++
            if ($l -match '(?i)cannot repair') { $cannot++; continue }
            if ($l -match '(?i)repairing (corrupted )?file|repaired file') { $repaired++; continue }
            $m = [regex]::Match($l, '(?i)\[SR\] Repairing (\d+) ')
            if ($m.Success -and [int]$m.Groups[1].Value -gt 0) { $repaired++ }
        }
        if ($cannot -gt 0) { return 'partial' }
        if ($repaired -gt 0) { return 'fixed' }
        if ($checked -gt 0) { return 'clean' }
        return 'unknown'
    }

    hidden [string[]] CbsLinesSince([long]$offset) {
        $path = [EnvUtil]::Join([EnvUtil]::Get('SystemRoot'), 'Logs\CBS\CBS.log')
        $out = [System.Collections.Generic.List[string]]::new()
        try {
            $fs = [System.IO.FileStream]::new($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, ([System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete))
            try {
                if ($offset -lt 0 -or $offset -gt $fs.Length) { $offset = 0 }
                $max = [long]16777216
                if ($fs.Length - $offset -gt $max) { $offset = $fs.Length - $max }
                [void]$fs.Seek($offset, [System.IO.SeekOrigin]::Begin)
                $sr = [System.IO.StreamReader]::new($fs)
                while ($true) {
                    $line = $sr.ReadLine()
                    if ($null -eq $line) { break }
                    if ($line.Contains('[SR]')) { $out.Add($line) }
                }
            }
            finally { $fs.Dispose() }
        }
        catch { $this.Ctx.Log.Warn('CBS.log: ' + $_.Exception.Message) }
        return $out.ToArray()
    }

    hidden [long] CbsSize() {
        try { return [long]([System.IO.FileInfo]::new([EnvUtil]::Join([EnvUtil]::Get('SystemRoot'), 'Logs\CBS\CBS.log'))).Length } catch { return [long]-1 }
        return [long]-1   # not reached; keeps every code path returning
    }

    hidden [RepairOutcome] WinHealth([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        # DISM gets its repair files through Windows Update; switch the service on for the repair if it is off
        $wu = $this.Service('wuauserv')
        $wuWasOff = ($null -ne $wu -and [string]$wu.StartMode -eq 'Disabled')
        if ($wuWasOff) { [void]$this.Enable('wuauserv', 'demand', $false) }
        $dism = [LiveRun]::new()
        try {
            [EventBus]::Phase(('fix-' + $info.Id.ToLowerInvariant()), 'note', 'Part 1 of 2: DISM repairs the store of Windows files')
            $dism.Run($this.Ctx, [NativeProc]::Sys32('dism.exe'), @('/Online', '/Cleanup-Image', '/RestoreHealth'), 180, 'Windows repair (DISM)', $null, $false)
        }
        finally {
            if ($wuWasOff) { [void][NativeProc]::Run([NativeProc]::Sys32('sc.exe'), @('config', 'wuauserv', 'start=', 'disabled'), 30) }
        }
        $this.Ctx.Log.Info('DISM /RestoreHealth exit ' + [string]$dism.ExitCode + ': ' + [Fmt]::Trunc($dism.Text(), 400))
        $dismOk = ($dism.ExitCode -eq 0 -or $dism.ExitCode -eq 3010)
        $note = ''
        if (-not $dism.Started) { return $o.Set('failed', ('DISM could not be started: ' + $dism.Error)) }
        if ($dism.TimedOut) { $note = 'DISM did not finish within three hours and was stopped. ' }
        elseif ([Repairer]::DismNoSource($dism.ExitCode)) { $note = 'DISM could not download repair files from Microsoft (check the internet connection, or that Windows Update is not blocked). ' }
        elseif (-not $dismOk) { $note = 'DISM stopped with code ' + ('0x{0:X8}' -f $dism.ExitCode) + '. ' }

        [EventBus]::Phase(('fix-' + $info.Id.ToLowerInvariant()), 'note', 'Part 2 of 2: System File Checker checks every system file')
        $mark = $this.CbsSize()
        $sfc = [LiveRun]::new()
        $sfc.Run($this.Ctx, [NativeProc]::Sys32('sfc.exe'), @('/scannow'), 120, 'System File Checker (sfc)', [System.Text.Encoding]::Unicode, $false)
        $this.Ctx.Log.Info('sfc /scannow exit ' + [string]$sfc.ExitCode + ': ' + [Fmt]::Trunc($sfc.Text(), 400))
        if (-not $sfc.Started) { return $o.Set('failed', ($note + 'System File Checker could not be started: ' + $sfc.Error)) }
        $verdict = [Repairer]::SfcVerdict($this.CbsLinesSince($mark))
        $o.Restart = ($dism.ExitCode -eq 3010 -or $verdict -eq 'fixed' -or $verdict -eq 'partial')
        if ($verdict -eq 'unknown') {
            $last = ''
            if ($sfc.Lines.Count -gt 0) { $last = ' It said: ' + [Fmt]::Trunc($sfc.Lines[$sfc.Lines.Count - 1], 160) }
            $o.Restart = $true
            return $o.Set('partial', ($note + 'System File Checker did not get to check the files.' + $last + ' Restart Windows and run this repair again.'))
        }
        if ($verdict -eq 'partial') {
            return $o.Set('partial', ($note + 'Some system files could not be repaired. Restart Windows and run this repair once more; if it still fails, use Settings > System > Recovery > "Fix problems using Windows Update" (Windows 11).'))
        }
        if (-not $dismOk) {
            return $o.Set('partial', ($note + 'System File Checker finished. If problems remain, use Settings > System > Recovery > "Fix problems using Windows Update" (Windows 11).'))
        }
        if ($verdict -eq 'fixed') { return $o.Set('fixed', 'Damaged Windows files were repaired. Restart Windows to finish.') }
        if ($dism.ExitCode -eq 3010) { return $o.Set('fixed', 'The store of Windows files was repaired. Restart Windows to finish.') }
        return $o.Set('fixed', 'Windows files are checked and repaired where needed.')
    }

    # Office

    hidden [bool] OfficeBusy([datetime]$since) {
        foreach ($p in [CimUtil]::Query('Win32_Process', '', "Name='OfficeClickToRun.exe' OR Name='OfficeC2RClient.exe'")) {
            $cmd = [string]$p.CommandLine
            if ([string]$p.Name -ieq 'OfficeC2RClient.exe') { return $true }
            if ($cmd -match '(?i)scenario=') { return $true }
        }
        $log = [SetupLog]::Newest([SetupLog]::Dirs(''), $since, '')
        if ($log) {
            try { if (([datetime]::Now - [System.IO.File]::GetLastWriteTime($log)).TotalSeconds -lt 60) { return $true } } catch { }
        }
        return $false
    }

    hidden [RepairOutcome] OfficeRepair([RepairInfo]$info, [string]$kind, [int]$maxMinutes) {
        $o = [RepairOutcome]::new($info)
        $state = [OfficeState]::new($this.Ctx)
        $state.Refresh()
        $exe = [EnvUtil]::Join([EnvUtil]::Get('CommonProgramFiles'), 'Microsoft Shared\ClickToRun\OfficeClickToRun.exe')
        if ($state.C2RProducts.Count -eq 0 -or -not [System.IO.File]::Exists($exe)) {
            return $o.Set('failed', 'Office''s own repair tool is not on this PC (Office is missing or badly damaged). Use "Fix Office for me" instead.')
        }
        $platform = [string]$state.C2RPlatform
        if ($platform -notmatch '^(?i)(x64|x86|arm64)$') { $platform = 'x64'; if (-not [Environment]::Is64BitOperatingSystem) { $platform = 'x86' } }
        $culture = [string]$state.C2RCulture
        if ($culture -notmatch '^[A-Za-z]{2,3}(-[A-Za-z0-9]{2,8}){0,2}$') { $culture = 'en-us' }
        $open = [ProcUtil]::Friendly([ProcUtil]::Running([ProcUtil]::AppNames()))
        if ($open.Length -gt 0) { $this.Say('Closing the open Office apps first: ' + ($open -join ', ')) }
        $argv = @('scenario=Repair', ('platform=' + $platform.ToLowerInvariant()), ('culture=' + $culture.ToLowerInvariant()), ('RepairType=' + $kind), 'forceappshutdown=True', 'DisplayLevel=False')
        $start = [datetime]::Now
        $p = $null
        try {
            $psi = New-Object System.Diagnostics.ProcessStartInfo
            $psi.FileName = $exe
            $psi.Arguments = ($argv -join ' ')
            $psi.UseShellExecute = $false
            $psi.CreateNoWindow = $true
            $p = [System.Diagnostics.Process]::Start($psi)
        }
        catch { return $o.Set('failed', ('Office''s repair tool could not be started: ' + $_.Exception.Message)) }
        $label = 'Office Quick Repair'
        if ($kind -eq 'FullRepair') { $label = 'Office Online Repair' }
        $quietSince = [datetime]::MinValue
        $stopNoted = $false
        while ($true) {
            $secs = ([datetime]::Now - $start).TotalSeconds
            if ($secs -gt $maxMinutes * 60) {
                if ($null -ne $p) { $p.Dispose() }
                return $o.Set('failed', ($label + ' was still not finished after ' + [string]$maxMinutes + ' minutes. Restart Windows and check Office; run the repair again if needed.'))
            }
            if ($this.Ctx.Cancelled() -and -not $stopNoted) {
                $stopNoted = $true
                [Ui]::Warn('Stop was pressed: Microsoft''s repair is left to finish (stopping it half way would damage Office).')
            }
            $busy = ($null -ne $p -and -not $p.HasExited) -or $this.OfficeBusy($start.AddMinutes(-1))
            if ($busy) { $quietSince = [datetime]::MinValue }
            else {
                if ($quietSince -eq [datetime]::MinValue) { $quietSince = [datetime]::Now }
                if (([datetime]::Now - $quietSince).TotalSeconds -ge 45) { break }
            }
            $text = $label + ': working, ' + [Fmt]::Dur($secs)
            [EventBus]::Emit('pulse', @{ label = $label; state = 'Busy'; text = 'Microsoft''s repair is working'; why = 'Office''s repair tool is running'; elapsed = [Math]::Round($secs, 0); bytes = 0; files = 0; rate = 0; io = 0; idle = 0; procs = 1 })
            [Ui]::Progress($text)
            Start-Sleep -Seconds 3
        }
        [Ui]::EndProgress()
        if ($null -ne $p) { $p.Dispose() }
        $state.Refresh()
        $this.Ctx.Log.Info('after ' + $label + ': last scenario ' + $state.LastScenario + ' / ' + $state.LastScenarioResult)
        if ($state.LastScenario -match '(?i)repair' -and $state.LastScenarioResult -match '(?i)fail|error|cancel') {
            return $o.Set('failed', ($label + ' reported: ' + $state.LastScenarioResult + '. Restart Windows and try once more; if it fails again, use "Fix Office for me".'))
        }
        if (-not $state.IsInstalled()) { return $o.Set('failed', ($label + ' finished, but the Office apps are not there now. Use "Fix Office for me" to install them again.')) }
        if ($kind -eq 'FullRepair') { return $o.Set('fixed', 'Office was reinstalled by Microsoft''s repair. Open Word or Excel; sign in again if it asks.') }
        return $o.Set('fixed', 'Office''s files were checked and repaired. Open Word or Excel to try it.')
    }
}

# Plays a scripted run without touching the system. It speaks exactly the same events as the real engine,
# so the window (and the tests) can show what every situation looks like before it ever happens to someone.
class DemoEngine {
    [Ctx] $Ctx
    [double] $Elapsed = 0
    [long] $Bytes = 0
    [double] $LastSign = 0
    [double] $LastData = 0
    [string] $Label = ''

    DemoEngine([Ctx]$ctx) { $this.Ctx = $ctx }

    hidden [void] Nap([int]$ms) {
        if (-not $this.Ctx.DemoFast) { Start-Sleep -Milliseconds $ms }
    }

    hidden [void] Tick([string]$why, [double]$rate, [double]$io, [double]$dt) {
        if ($this.Ctx.Cancelled()) { throw [System.OperationCanceledException]::new('The demo was stopped.') }
        $this.Elapsed += $dt
        $this.Bytes += [long]($rate * $dt)
        if ($rate -gt 0) { $this.LastData = $this.Elapsed; $this.LastSign = $this.Elapsed }
        elseif ($io -ge 65536) { $this.LastSign = $this.Elapsed }
        $idle = $this.Elapsed - $this.LastSign
        $state = 'Waiting'
        if ($idle -le 30) { $state = 'Busy' }
        if (($this.Elapsed - $this.LastData) -le 30) { $state = 'Active' }
        if ($idle -gt 120) { $state = 'Quiet' }
        $text = [Pulse]::Label([PulseState]$state)
        [EventBus]::Emit('pulse', @{
                label = $this.Label
                state = $state
                text = $text
                why = $why
                elapsed = [int]$this.Elapsed
                bytes = $this.Bytes
                files = [int]($this.Bytes / 150000000)
                rate = [int]$rate
                io = [int]$io
                idle = [int]$idle
                procs = 2
            })
        $line = $this.Label + ': ' + [Fmt]::Dur($this.Elapsed) + ' | ' + $text
        if ($this.Bytes -gt 0) { $line = $line + ' | ' + [Fmt]::Bytes([double]$this.Bytes) }
        $line = $line + ' | last sign ' + [Fmt]::Dur($idle) + ' ago'
        [Ui]::Progress($line)
        $this.Nap(300)
    }

    hidden [void] Section([string]$label) {
        [Ui]::EndProgress()
        $this.Label = $label
        $this.Elapsed = 0
        $this.Bytes = 0
        $this.LastSign = 0
        $this.LastData = 0
    }

    hidden [void] Finding([string]$id, [string]$sev, [string]$title, [string]$detail, [string]$fix, [bool]$blocking) {
        [EventBus]::Emit('finding', @{ id = $id; severity = $sev; title = $title; detail = $detail; fix = $fix; blocking = $blocking })
        if ($sev -eq 'Fail' -or $sev -eq 'Critical') { [Ui]::Fail($id + '  ' + $title) } else { [Ui]::Warn($id + '  ' + $title) }
    }

    hidden [void] Preflight([bool]$oldOffice) {
        [EventBus]::Phase('preflight', 'start', 'Checking this PC before changing anything')
        [Ui]::Step('Preflight checks (demo)')
        $this.Nap(700)
        if ($oldOffice) { $this.Finding('OFFICE.PRESENT', 'Warn', 'An older Office is installed', 'Click-to-Run 16.0 is registered.', 'It will be removed first.', $false) }
        $this.Nap(500)
    }

    hidden [void] Clean() {
        [EventBus]::Phase('preflight', 'ok', 'Nothing in the way')
        [EventBus]::Phase('clean', 'start', 'Step 1 of 3: official removal (Office Deployment Tool)')
        [Ui]::Choice('Restore point: made before Office was removed ("OfficeRescue: before Office removal").')
        [Ui]::Step('Step 1 of 3: official removal with the Office Deployment Tool')
        $this.Section('Office removal (ODT)')
        for ($i = 0; $i -lt 8; $i++) { $this.Tick('files are being written', 400000, 800000, 5) }
        [Ui]::Ok('Office Deployment Tool finished the removal.')
        [Ui]::Ok('Clean slate: no Office traces left.')
        [Ui]::Choice('Leftovers: none. Microsoft''s own tools removed everything.')
        [EventBus]::Phase('clean', 'ok', 'Done')
    }

    hidden [void] Download([double]$stopAtBytes, [bool]$quietAfter) {
        [EventBus]::Phase('download', 'start', 'Downloading from Microsoft')
        [Ui]::Step('Downloading Office from Microsoft (setup.exe /download)')
        $this.Section('Download')
        $guard = 0
        while ($this.Bytes -lt $stopAtBytes -and $guard -lt 400) {
            $guard++
            $this.Tick('files are being written', 22000000, 400000, 5)
        }
        if ($quietAfter) { return }
        [Ui]::EndProgress()
        [Ui]::Ok('Downloaded ' + [Fmt]::Bytes([double]$this.Bytes))
        [EventBus]::Phase('download', 'ok', ('Downloaded ' + [Fmt]::Bytes([double]$this.Bytes)))
    }

    hidden [void] Install() {
        [EventBus]::Phase('install', 'start', 'Installing')
        [Ui]::Step('Installing from the downloaded files (setup.exe /configure)')
        $this.Section('Install')
        for ($i = 0; $i -lt 14; $i++) { $this.Tick('setup is reading and checking files', 0, 6000000, 10) }
        for ($i = 0; $i -lt 24; $i++) { $this.Tick('files are being written', 9000000, 3000000, 10) }
        [Ui]::EndProgress()
        [EventBus]::Phase('install', 'ok', 'Installed')
    }

    hidden [int] Success() {
        $this.Preflight($true)
        $this.Clean()
        $this.Download(3600000000, $false)
        $this.Install()
        [EventBus]::Phase('verify', 'start', 'Checking the installed apps')
        [Ui]::Ok('Word: installed, version 16.0.18000.20000')
        [Ui]::Ok('Excel: installed, version 16.0.18000.20000')
        [Ui]::Ok('PowerPoint: installed, version 16.0.18000.20000')
        [EventBus]::Phase('verify', 'ok', 'Everything expected is installed')
        $this.Ctx.ResultMessage = 'Office is installed (this was a demo: nothing on your PC was changed).'
        return [int][ExitCode]::Success
    }

    # No sign of life at all: the monitor probes and names the cause.
    hidden [void] GoQuiet([Cause[]]$causes, [string]$phaseId) {
        $guard = 0
        while (($this.Elapsed - $this.LastSign) -le 125 -and $guard -lt 80) {
            $guard++
            $this.Tick('no sign of activity', 0, 0, 5)
        }
        [Ui]::EndProgress()
        [Ui]::Warn('Nothing has changed for a while. Looking for the reason...')
        $this.Nap(900)
        [FailureAnalyzer]::Publish($causes)
        for ($i = 0; $i -lt 4; $i++) { $this.Tick('no sign of activity', 0, 0, 5) }
        [Ui]::EndProgress()
        $top = $causes[0]
        $msg = $top.Title + '. ' + $top.Detail + ' ' + $top.Fix
        [Ui]::Fail('Download failed: no sign of activity, stopped by the tool')
        [EventBus]::Phase($phaseId, 'fail', 'Stopped: no sign of activity')
        $this.Ctx.ResultMessage = $msg
    }

    hidden [int] Quiet() {
        $this.Preflight($false)
        [EventBus]::Phase('preflight', 'ok', 'Nothing in the way')
        [EventBus]::Phase('clean', 'skip', 'No old Office found')
        $this.Download(2100000000, $true)
        $c = [Cause]::new('SECURITY.BLOCK', 3, 'Segurazo is blocking the installer', 'Segurazo is running and Windows does not list it as an antivirus, so most tools cannot see it. It protects itself from being stopped, even by an administrator. It holds Office installer files open right now.', 'Uninstall Segurazo with its own uninstaller or from Settings > Apps, restart Windows, then run OfficeRescue again. Stopping it from Task Manager does not work for self-protected software.')
        $c.NoRetry = $true
        $this.GoQuiet([Cause[]]@($c), 'download')
        return [int][ExitCode]::Failed
    }

    hidden [int] DiskErrors() {
        $this.Preflight($false)
        [EventBus]::Phase('preflight', 'ok', 'Nothing in the way')
        [EventBus]::Phase('clean', 'skip', 'No old Office found')
        $this.Download(1200000000, $true)
        [Ui]::Warn('Windows logged new disk errors while this was running.')
        $c = [Cause]::new('DISK.ERRORS', 3, 'Windows logged disk errors while this was running', '4 disk or file-system error event(s) appeared since the run started, for example: 14:52:08  disk 153: The IO operation at logical block address 0x1a2b3c4 for Disk 0 was retried. This points at the drive, its cable or its controller, not at the network or at Office.', 'Back up your important files now. Run "chkdsk C: /scan" and check the drive health in the report (SMART). If the system drive is the faulty one, replace it; if only the work folder drive is faulty, choose another drive for the work folder.')
        $c.NoRetry = $true
        $this.GoQuiet([Cause[]]@($c), 'download')
        return [int][ExitCode]::Failed
    }

    hidden [int] Locked() {
        [EventBus]::Phase('preflight', 'start', 'Checking this PC before changing anything')
        [Ui]::Step('Preflight checks (demo)')
        $this.Nap(800)
        $this.Finding('SEC.AV.UNWANTED', 'Fail', 'Segurazo is installed and will most likely block the install', 'Segurazo is running and Windows does not list it as an antivirus. It protects itself from being stopped, even by an administrator.', 'Uninstall it with its own uninstaller (tick both boxes), restart Windows, then run OfficeRescue again.', $true)
        $this.Finding('SVC.MSI.DISABLED', 'Critical', 'Windows Installer service is disabled', 'Office setup needs it.', 'Set the "Windows Installer" service start type to Manual.', $true)
        $this.Nap(500)
        [EventBus]::Phase('preflight', 'fail', '2 problems block the install')
        $found = [Finding]::new('SVC.MSI.DISABLED', 'Services', [Severity]::Critical, 'Windows Installer service is disabled', '', '', $true)
        [RepairCatalog]::Publish($this.Ctx, [RepairCatalog]::Offers([object[]]@($found), '', 'Auto', $false, -1, -1))
        [EventBus]::Emit('health', @{ office = 'none'; blockers = 2 })
        $this.Ctx.ResultMessage = 'Nothing was changed. 2 problems would stop the install: Segurazo is installed and will most likely block the install, and the Windows Installer service is disabled. OfficeRescue can fix the second one for you; Segurazo must be uninstalled with its own uninstaller.'
        return [int][ExitCode]::Failed
    }

    # A repair run: what "Fix the ticked problems" looks like.
    hidden [void] DemoFix([string]$id, [string]$state, [string]$message, [bool]$restart, [int]$steps) {
        $info = [RepairCatalog]::Find($id)
        $phase = 'fix-' + $id.ToLowerInvariant()
        [EventBus]::Phase($phase, 'start', $info.Time)
        [Ui]::Step($info.Title + ' (demo)')
        for ($i = 1; $i -le $steps; $i++) {
            if ($this.Ctx.Cancelled()) { throw [System.OperationCanceledException]::new('The demo was stopped.') }
            $pct = [int](100 * $i / $steps)
            [EventBus]::Emit('progress', @{ text = ($info.Title + ': ' + [string]$pct + '%'); done = $pct; total = 100 })
            [Ui]::Progress($info.Title + ': ' + [string]$pct + '%')
            $this.Nap(400)
        }
        [Ui]::EndProgress()
        [EventBus]::Phase($phase, 'ok', $message)
        [EventBus]::Emit('fixed', @{ id = $id; title = $info.Title; state = $state; message = $message; restart = $restart })
        [Ui]::Ok($info.Title + ': ' + $message)
    }

    hidden [int] Fixes() {
        $plan = [System.Collections.Generic.List[string]]::new()
        foreach ($id in @('SERVICES', 'SPACE', 'WINHEALTH')) { $plan.Add('fix-' + $id.ToLowerInvariant() + '|' + ([RepairCatalog]::Find($id)).Title) }
        [EventBus]::Plan($plan.ToArray())
        $this.DemoFix('SERVICES', 'fixed', 'Turned back on: Windows Installer.', $false, 3)
        $this.DemoFix('SPACE', 'fixed', 'Freed 3.4 GB. 41.2 GB is free on C: now.', $false, 8)
        $this.DemoFix('WINHEALTH', 'fixed', 'Damaged Windows files were repaired. Restart Windows to finish.', $true, 30)
        [EventBus]::Emit('health', @{ office = 'none'; blockers = 0 })
        $this.Ctx.ResultMessage = 'All done: 3 repair(s) finished. Restart Windows to finish. (This was a demo: nothing on your PC was changed.)'
        return [int][ExitCode]::RestartNeeded
    }

    [int] Run() {
        [Ui]::Line('  DEMO: this is a scripted run. Nothing on this PC is changed.', 'Yellow')
        $code = [int][ExitCode]::Failed
        try {
            switch ($this.Ctx.Demo) {
                'Success' { $code = $this.Success() }
                'Quiet' { $code = $this.Quiet() }
                'DiskErrors' { $code = $this.DiskErrors() }
                'Locked' { $code = $this.Locked() }
                'Fixes' { $code = $this.Fixes() }
            }
        }
        catch [System.OperationCanceledException] {
            [Ui]::EndProgress()
            [Ui]::Warn('Stopped.')
            $this.Ctx.ResultMessage = 'Stopped. Nothing was changed.'
            $code = [int][ExitCode]::Cancelled
        }
        return $code
    }
}

class FunctionTable {
    static [object] $Map = $null

    # level rank -> functions that first appeared in that edition (ranks match Catalog.LevelRank).
    # Classic functions (SUM, VLOOKUP, ...) are not listed: they never raise the requirement.
    static [hashtable] Get() {
        if ($null -eq [FunctionTable]::Map) {
            $h = @{}
            $rows = @(
                '2|IFNA,XOR,DAYS,ISOWEEKNUM,SHEET,SHEETS,FORMULATEXT,ISFORMULA,PDURATION,RRI,NUMBERVALUE,ENCODEURL,FILTERXML,WEBSERVICE,UNICHAR,UNICODE,BITAND,BITOR,BITXOR,BITLSHIFT,BITRSHIFT,ARABIC,BASE,DECIMAL,ACOT,ACOTH,COT,COTH,CSC,CSCH,SEC,SECH,GAMMA,GAUSS,PHI,PERMUTATIONA,CEILING.MATH,FLOOR.MATH,MUNIT',
                '3|FORECAST.ETS,FORECAST.ETS.CONFINT,FORECAST.ETS.SEASONALITY,FORECAST.ETS.STAT,FORECAST.LINEAR',
                '4|CONCAT,TEXTJOIN,IFS,MAXIFS,MINIFS,SWITCH',
                '5|XLOOKUP,XMATCH,FILTER,SORT,SORTBY,UNIQUE,SEQUENCE,RANDARRAY,LET,ANCHORARRAY,SINGLE',
                '6|LAMBDA,MAP,REDUCE,SCAN,MAKEARRAY,BYROW,BYCOL,ISOMITTED,CHOOSECOLS,CHOOSEROWS,DROP,EXPAND,HSTACK,VSTACK,TAKE,TOCOL,TOROW,WRAPCOLS,WRAPROWS,TEXTBEFORE,TEXTAFTER,TEXTSPLIT,ARRAYTOTEXT,VALUETOTEXT,IMAGE',
                '7|GROUPBY,PIVOTBY,PERCENTOF,REGEXTEST,REGEXEXTRACT,REGEXREPLACE,COPILOT,STOCKHISTORY,TRANSLATE,DETECTLANGUAGE,FIELDVALUE,TRIMRANGE'
            )
            foreach ($row in $rows) {
                $i = $row.IndexOf('|')
                $rank = [int]$row.Substring(0, $i)
                foreach ($n in $row.Substring($i + 1).Split(',')) { $h[$n.Trim().ToUpper()] = $rank }
            }
            [FunctionTable]::Map = $h
        }
        return [FunctionTable]::Map
    }

    static [string] LevelName([int]$rank) {
        $names = [string[]]@('Excel 2007', 'Excel 2010', 'Excel 2013', 'Excel 2016', 'Excel 2019', 'Excel 2021', 'Excel 2024', 'Microsoft 365 only')
        if ($rank -lt 0) { $rank = 0 }
        if ($rank -gt 7) { $rank = 7 }
        return $names[$rank]
    }
}

class TemplateScanner {
    # Pure function (unit-tested): formula texts -> function usage and the highest edition requirement.
    static [hashtable] AnalyzeFormulas([string[]]$formulas) {
        $table = [FunctionTable]::Get()
        $counts = @{}
        $needs = @{}
        $max = 0
        foreach ($f in $formulas) {
            if ([string]::IsNullOrEmpty($f)) { continue }
            $t = [System.Net.WebUtility]::HtmlDecode($f)
            $t = [regex]::Replace($t, '"(?:[^"]|"")*"', '""')
            $t = [regex]::Replace($t, "'(?:[^']|'')*'!", '')
            foreach ($m in [regex]::Matches($t, '(?<![A-Za-z0-9_\.])(?:_xlfn\.)?(?:_xlws\.)?([A-Za-z][A-Za-z0-9\.]*)\(')) {
                $n = $m.Groups[1].Value.ToUpper()
                if ($counts.ContainsKey($n)) { $counts[$n] = [int]$counts[$n] + 1 } else { $counts[$n] = 1 }
                if ($table.ContainsKey($n)) {
                    $rank = [int]$table[$n]
                    $needs[$n] = $rank
                    if ($rank -gt $max) { $max = $rank }
                }
            }
        }
        return @{ Functions = $counts; Needs = $needs; MaxRank = $max }
    }

    # Small parts of the package (tables, workbook, metadata), read up to 20 million characters.
    hidden static [string] ReadEntry([object]$entry) {
        $sb = [System.Text.StringBuilder]::new()
        $sr = [System.IO.StreamReader]::new($entry.Open())
        try {
            $buf = New-Object char[] 65536
            while ($sb.Length -lt 20000000) {
                $n = $sr.Read($buf, 0, $buf.Length)
                if ($n -le 0) { break }
                [void]$sb.Append($buf, 0, $n)
            }
        }
        finally { $sr.Dispose() }
        return $sb.ToString()
    }

    # A worksheet is read piece by piece, so a very large sheet (or a damaged file that unpacks to gigabytes)
    # never has to fit in memory. Each piece repeats the last 64K characters of the one before; a match is
    # taken from the piece where it starts before that repeated tail, so nothing is counted twice and no
    # formula (Excel allows 8,192 characters) is cut in half. Returns $false when the sheet was too large to
    # read to the end (more than 500 million characters, or more than a million formulas).
    hidden static [bool] ScanSheet([object]$entry, [System.Collections.Generic.List[string]]$formulas, [hashtable]$res) {
        $overlap = 65536
        $limit = [long]500000000
        $read = [long]0
        $carry = ''
        $complete = $true
        $sr = [System.IO.StreamReader]::new($entry.Open())
        try {
            $buf = New-Object char[] 4194304
            while ($true) {
                $n = $sr.Read($buf, 0, $buf.Length)
                $last = ($n -le 0)
                if (-not $last) {
                    $read += $n
                    if ($read -gt $limit) { $complete = $false; $last = $true }
                }
                $text = $carry
                if ($n -gt 0) { $text = $carry + [string]::new($buf, 0, $n) }
                $cut = $text.Length
                if (-not $last) { $cut = [Math]::Max(0, $text.Length - $overlap) }
                foreach ($m in [regex]::Matches($text, '<f(?:\s[^>]*)?>([^<]+)</f>')) { if ($m.Index -lt $cut) { $formulas.Add($m.Groups[1].Value) } }
                foreach ($m in [regex]::Matches($text, '<formula[12]?>([^<]+)</formula[12]?>')) { if ($m.Index -lt $cut) { $formulas.Add($m.Groups[1].Value) } }
                foreach ($m in [regex]::Matches($text, '<c\s[^>]*\bcm="1"')) { if ($m.Index -lt $cut) { $res.DynamicCells++ } }
                if ($formulas.Count -gt 1000000) { $complete = $false; break }
                if ($last) { break }
                $carry = $text.Substring($cut)
            }
        }
        finally { $sr.Dispose() }
        return $complete
    }

    static [hashtable] Scan([string]$path) {
        $res = @{ Ok = $false; Error = ''; Sheets = 0; Formulas = 0; DynamicCells = 0; Metadata = $false; Macros = $false; Partial = $false; Functions = @{}; Needs = @{}; MaxRank = 0 }
        if (-not [System.IO.File]::Exists($path)) { $res.Error = 'File not found.'; return $res }
        $zip = $null
        try {
            $zip = [ZipUtil]::Open($path)
            $formulas = [System.Collections.Generic.List[string]]::new()
            foreach ($e in $zip.Entries) {
                $name = [string]$e.FullName
                if ($name -match '^xl/worksheets/[^/]+\.xml$') {
                    $res.Sheets++
                    if (-not [TemplateScanner]::ScanSheet($e, $formulas, $res)) { $res.Partial = $true }
                }
                elseif ($name -match '^xl/tables/[^/]+\.xml$') {
                    $xml = [TemplateScanner]::ReadEntry($e)
                    foreach ($m in [regex]::Matches($xml, '<calculatedColumnFormula[^>]*>([^<]+)</calculatedColumnFormula>')) { $formulas.Add($m.Groups[1].Value) }
                }
                elseif ($name -eq 'xl/workbook.xml') {
                    $xml = [TemplateScanner]::ReadEntry($e)
                    foreach ($m in [regex]::Matches($xml, '<definedName[^>]*>([^<]+)</definedName>')) { $formulas.Add($m.Groups[1].Value) }
                }
                elseif ($name -eq 'xl/metadata.xml') {
                    $xml = [TemplateScanner]::ReadEntry($e)
                    if ($xml -match 'XLDAPR') { $res.Metadata = $true }
                }
                elseif ($name -match '(?i)vbaProject\.bin$') { $res.Macros = $true }
            }
            $an = [TemplateScanner]::AnalyzeFormulas($formulas.ToArray())
            $res.Formulas = $formulas.Count
            $res.Functions = $an.Functions
            $res.Needs = $an.Needs
            $res.MaxRank = [int]$an.MaxRank
            if (($res.DynamicCells -gt 0 -or $res.Metadata) -and $res.MaxRank -lt 5) { $res.MaxRank = 5 }
            $res.Ok = $true
        }
        catch { $res.Error = $_.Exception.Message }
        finally { if ($null -ne $zip) { $zip.Dispose() } }
        return $res
    }

    # Catalog key that satisfies the requirement with the least cost.
    static [string] SuggestProduct([int]$rank) {
        if ($rank -ge 7) { return 'M365-Home' }
        if ($rank -eq 6) { return '2024-Home' }
        return '2021-HomeBusiness'
    }

    static [string[]] Lines([hashtable]$res, [string]$fileName) {
        $l = [System.Collections.Generic.List[string]]::new()
        if (-not $res.Ok) { $l.Add('Could not read the workbook: ' + [string]$res.Error); return $l.ToArray() }
        $l.Add('File: ' + $fileName)
        $l.Add('Worksheets: ' + [string]$res.Sheets + '   Formulas found: ' + [string]$res.Formulas + '   Dynamic-array cells: ' + [string]$res.DynamicCells)
        if ($res.Partial) { $l.Add('A worksheet was too large to read to the end, so formulas near its end may be missing from this result.') }
        if ($res.Macros) { $l.Add('Contains VBA macros (.xlsm): macros must be allowed; this scan cannot judge their needs.') }
        $needs = $res.Needs
        if ($needs.Count -gt 0) {
            $l.Add('Functions newer than Excel 2016 that this workbook uses:')
            $byRank = @($needs.GetEnumerator() | Sort-Object -Property Value -Descending)
            foreach ($e in $byRank) {
                $l.Add('   ' + ([string]$e.Key).PadRight(18) + [FunctionTable]::LevelName([int]$e.Value) + '+   (used ' + [string]$res.Functions[$e.Key] + 'x)')
            }
        }
        else { $l.Add('No functions newer than Excel 2016 were found.') }
        $rank = [int]$res.MaxRank
        $l.Add('')
        $l.Add('Minimum edition for this template: ' + [FunctionTable]::LevelName($rank))
        if ($rank -le 3) { $l.Add('Any current Office edition runs it (2016 and newer).') }
        elseif ($rank -eq 4) { $l.Add('Office 2019 or newer. Prefer 2021 / 2024 / Microsoft 365 (2019 is out of support).') }
        elseif ($rank -eq 5) { $l.Add('Office 2021, Office 2024 or Microsoft 365. NOT Office 2019 or older.') }
        elseif ($rank -eq 6) { $l.Add('Office 2024 or Microsoft 365. NOT Office 2021 or older.') }
        else { $l.Add('Microsoft 365 (subscription) only. No one-time-purchase Office has these functions.') }
        $l.Add('Suggested -Product: ' + [TemplateScanner]::SuggestProduct($rank))
        return $l.ToArray()
    }
}

class ArgLine {
    # CommandLineToArgvW quoting, so paths with spaces, quotes or trailing backslashes survive.
    static [string] Quote([string]$value) {
        if ($null -eq $value) { $value = '' }
        $sb = [System.Text.StringBuilder]::new()
        [void]$sb.Append('"')
        $slashes = 0
        foreach ($ch in $value.ToCharArray()) {
            if ($ch -eq [char]'\') { $slashes++; continue }
            if ($ch -eq [char]'"') {
                [void]$sb.Append([string]::new([char]'\', ($slashes * 2 + 1)))
                [void]$sb.Append('"')
                $slashes = 0
                continue
            }
            if ($slashes -gt 0) { [void]$sb.Append([string]::new([char]'\', $slashes)); $slashes = 0 }
            [void]$sb.Append($ch)
        }
        if ($slashes -gt 0) { [void]$sb.Append([string]::new([char]'\', ($slashes * 2))) }
        [void]$sb.Append('"')
        return $sb.ToString()
    }

    static [string] Join([string[]]$parts) {
        $out = [System.Collections.Generic.List[string]]::new()
        foreach ($p in $parts) {
            if ($p -match '^-[A-Za-z]+$') { $out.Add($p) } else { $out.Add([ArgLine]::Quote($p)) }
        }
        return ($out.ToArray() -join ' ')
    }
}

class EventData {
    static [string] Text([hashtable]$h, [string]$key) {
        if ($null -eq $h -or -not $h.ContainsKey($key)) { return '' }
        $v = $h[$key]
        if ($null -eq $v) { return '' }
        if (($v -is [System.Collections.IEnumerable]) -and ($v -isnot [string])) {
            $parts = [System.Collections.Generic.List[string]]::new()
            foreach ($x in $v) { $parts.Add([string]$x) }
            return ($parts.ToArray() -join ', ')
        }
        return [string]$v
    }

    static [double] Number([hashtable]$h, [string]$key) {
        if ($null -eq $h -or -not $h.ContainsKey($key) -or $null -eq $h[$key]) { return 0.0 }
        try { return [double]$h[$key] } catch { return 0.0 }
        return 0.0   # not reached; keeps every code path returning
    }

    static [bool] Flag([hashtable]$h, [string]$key) {
        if ($null -eq $h -or -not $h.ContainsKey($key) -or $null -eq $h[$key]) { return $false }
        try { return [bool]$h[$key] } catch { return $false }
        return $false   # not reached; keeps every code path returning
    }

    static [object[]] List([hashtable]$h, [string]$key) {
        if ($null -eq $h -or -not $h.ContainsKey($key) -or $null -eq $h[$key]) { return @() }
        $v = $h[$key]
        if (($v -is [System.Collections.IEnumerable]) -and ($v -isnot [string]) -and ($v -isnot [hashtable])) { return [object[]]@($v) }
        return [object[]]@($v)
    }
}

class EventLine {
    static [object] Plain([object]$v) {
        if ($null -eq $v) { return $null }
        if ($v -is [System.Management.Automation.PSCustomObject]) {
            $h = @{}
            foreach ($p in $v.PSObject.Properties) { $h[[string]$p.Name] = [EventLine]::Plain($p.Value) }
            return $h
        }
        if ($v -is [string]) { return $v }
        if ($v -is [System.Collections.IDictionary]) {
            $h = @{}
            foreach ($k in $v.Keys) { $h[[string]$k] = [EventLine]::Plain($v[$k]) }
            return $h
        }
        if ($v -is [System.Collections.IEnumerable]) {
            $l = [System.Collections.Generic.List[object]]::new()
            foreach ($x in $v) { $l.Add([EventLine]::Plain($x)) }
            return $l.ToArray()
        }
        return $v
    }

    # A hashtable for a line that carries an engine event, otherwise $null.
    static [hashtable] Parse([string]$line) {
        if ([string]::IsNullOrEmpty($line)) { return $null }
        $prefix = [EventBus]::Prefix
        if (-not $line.StartsWith($prefix, [System.StringComparison]::Ordinal)) { return $null }
        try {
            $obj = ConvertFrom-Json -InputObject $line.Substring($prefix.Length)
            $h = [EventLine]::Plain($obj)
            if (($h -is [hashtable]) -and $h.ContainsKey('t')) { return [hashtable]$h }
        }
        catch { }
        return $null
    }
}

class StepRow {
    [string] $Id = ''
    [string] $Title = ''
    [string] $State = 'pending'
    [string] $Note = ''
}

class FindingRow {
    [string] $Id = ''
    [string] $Severity = 'Warn'
    [string] $Title = ''
    [string] $Detail = ''
    [string] $Fix = ''
    [bool] $Blocking = $false
}

class CauseRow {
    [string] $Id = ''
    [int] $Strength = 1
    [string] $Title = ''
    [string] $Detail = ''
    [string] $Fix = ''
    [bool] $NoRetry = $false
    [bool] $Restart = $false

    [string] StrengthText() {
        if ($this.Strength -ge 3) { return 'shown by evidence from this run' }
        if ($this.Strength -eq 2) { return 'likely' }
        return 'possible'
    }
}

class LogRow {
    [string] $Level = 'info'
    [string] $Text = ''
}

# A repair the engine offers after a check (see RepairCatalog).
class OfferRow {
    [string] $Id = ''
    [string] $Title = ''
    [string] $What = ''
    [string] $Time = ''
    [int] $Minutes = 1
    [bool] $Restart = $false
    [bool] $Internet = $false
    [bool] $Ticked = $true
    [string] $Caution = ''
    [string] $Reason = ''
}

# What one repair did.
class FixRow {
    [string] $Id = ''
    [string] $Title = ''
    [string] $State = ''
    [string] $Message = ''
    [bool] $Restart = $false

    [string] Tone() {
        switch ($this.State) {
            'fixed' { return 'good' }
            'clean' { return 'good' }
            'scheduled' { return 'good' }
            'partial' { return 'warn' }
            'skipped' { return 'info' }
        }
        return 'bad'
    }

    [string] Label() {
        switch ($this.State) {
            'fixed' { return 'Fixed' }
            'clean' { return 'Nothing needed fixing' }
            'scheduled' { return 'Finishes at the next restart' }
            'partial' { return 'Partly fixed' }
            'skipped' { return 'Not run' }
        }
        return 'Not fixed'
    }
}

# What the liveness badge should say right now.
class LiveInfo {
    [string] $Key = 'starting'
    [string] $Headline = 'STARTING'
    [string] $Detail = ''
    [string] $Tone = 'idle'
    [double] $Amplitude = 0.3
    [double] $Speed = 1.0
}

# Everything the run page shows, built only from engine events. No window code in here,
# so the whole thing can be tested without a screen.
class RunModel {
    [string] $Title = ''
    [string] $Action = ''
    [bool] $Demo = $false
    # "Preview only": the engine looked at this PC but changed nothing
    [bool] $Preview = $false
    # what the person's options did in this run ("choice" events), in the order they came
    [System.Collections.Generic.List[string]] $Choices
    [bool] $DirtyChoices = $false
    [bool] $Elevated = $false
    [bool] $Finished = $false
    [bool] $Ok = $false
    [bool] $Restart = $false
    [string] $Outcome = ''
    [int] $ExitCode = 0
    [string] $Message = ''
    [datetime] $StartedAt = [datetime]::Now
    [datetime] $FinishedAt = [datetime]::MinValue
    [datetime] $LastEventAt = [datetime]::Now
    [int] $EventCount = 0
    [bool] $CancelAsked = $false
    [string] $EngineVersion = ''
    [string] $WorkDir = ''
    [string] $OutDir = ''

    [System.Collections.Generic.List[StepRow]] $Steps
    [System.Collections.Generic.List[FindingRow]] $Findings
    [System.Collections.Generic.List[CauseRow]] $Causes
    [System.Collections.Generic.List[LogRow]] $Log
    [System.Collections.Generic.List[OfferRow]] $Offers
    [System.Collections.Generic.List[FixRow]] $Fixes
    [int] $LogSeq = 0
    # 'healthy', 'broken' or 'none' once the engine has looked at Office; '' before
    [string] $OfficeHealth = ''

    [string] $PhaseId = ''
    [string] $PhaseTitle = ''
    [string] $PhaseNote = ''
    [string] $ProgressText = ''
    [double] $ProgressDone = 0
    [double] $ProgressTotal = 0

    [bool] $HasPulse = $false
    [int] $PulseCount = 0
    [string] $PulseLabel = ''
    [string] $PulseState = ''
    [string] $PulseText = ''
    [string] $PulseWhy = ''
    [double] $PulseElapsed = 0
    [double] $PulseBytes = 0
    [double] $PulseFiles = 0
    [double] $PulseRate = 0
    [double] $PulseIo = 0
    [double] $PulseIdle = 0
    [datetime] $PulseAt = [datetime]::Now

    [string] $Product = ''
    [string] $ProductId = ''
    [string] $AppsText = ''
    [string] $Edition = ''
    [string] $Channel = ''
    [string] $Language = ''

    [bool] $HasCounts = $false
    [int] $CountCritical = 0
    [int] $CountFail = 0
    [int] $CountWarn = 0
    [int] $CountPass = 0

    [string] $ReportTxt = ''
    [string] $ReportJson = ''
    [string[]] $EngineErrors = @()

    [int] $Version = 0
    [bool] $DirtyHeader = $true
    [bool] $DirtySteps = $true
    [bool] $DirtyFindings = $true
    [bool] $DirtyCauses = $true
    [bool] $DirtyLog = $true
    [bool] $DirtyOffers = $true

    RunModel() {
        $this.Steps = [System.Collections.Generic.List[StepRow]]::new()
        $this.Findings = [System.Collections.Generic.List[FindingRow]]::new()
        $this.Causes = [System.Collections.Generic.List[CauseRow]]::new()
        $this.Log = [System.Collections.Generic.List[LogRow]]::new()
        $this.Offers = [System.Collections.Generic.List[OfferRow]]::new()
        $this.Fixes = [System.Collections.Generic.List[FixRow]]::new()
        $this.Choices = [System.Collections.Generic.List[string]]::new()
    }

    hidden [void] Touch() { $this.Version = $this.Version + 1 }

    hidden [void] AddLog([string]$level, [string]$text) {
        $row = [LogRow]::new()
        $row.Level = $level
        $row.Text = $text
        $this.Log.Add($row)
        $this.LogSeq = $this.LogSeq + 1
        if ($this.Log.Count -gt 3000) { $this.Log.RemoveRange(0, 500) }
        $this.DirtyLog = $true
    }

    # The newest $count log rows (fewer when older ones were dropped).
    [LogRow[]] LogTail([int]$count) {
        if ($count -le 0) { return [LogRow[]]@() }
        $n = [Math]::Min($count, $this.Log.Count)
        $out = [System.Collections.Generic.List[LogRow]]::new()
        for ($i = $this.Log.Count - $n; $i -lt $this.Log.Count; $i++) { $out.Add($this.Log[$i]) }
        return $out.ToArray()
    }

    # Title of a step the plan did not announce (a step the engine adds on its own).
    hidden [string] TitleFor([string]$id) {
        switch ($id) {
            'preflight' { return 'Check this PC' }
            'clean' { return 'Remove old Office' }
            'download' { return 'Download Office' }
            'install' { return 'Install Office' }
            'verify' { return 'Check the result' }
            'scan' { return 'Read the Excel file' }
            'diagnose' {
                if ($this.Action -eq 'Diagnose') { return 'Check this PC' }
                return 'Look for the reason'
            }
        }
        if ($id.StartsWith('fix-', [System.StringComparison]::Ordinal)) {
            $r = [RepairCatalog]::Find($id.Substring(4))
            if ($null -ne $r) { return $r.Title }
        }
        return $id
    }

    hidden [StepRow] FindStep([string]$id) {
        foreach ($s in $this.Steps) { if ($s.Id -eq $id) { return $s } }
        return $null
    }

    hidden [void] OnPlan([hashtable]$e) {
        $this.Steps.Clear()
        foreach ($p in [EventData]::List($e, 'phases')) {
            if ($p -isnot [hashtable]) { continue }
            $row = [StepRow]::new()
            $row.Id = [EventData]::Text($p, 'id')
            $row.Title = [EventData]::Text($p, 'title')
            $this.Steps.Add($row)
        }
        $this.DirtySteps = $true
    }

    hidden [void] OnPhase([hashtable]$e) {
        $id = [EventData]::Text($e, 'id')
        $state = [EventData]::Text($e, 'state')
        $note = [EventData]::Text($e, 'note')
        $row = $this.FindStep($id)
        if ($null -eq $row) {
            $row = [StepRow]::new()
            $row.Id = $id
            $row.Title = $this.TitleFor($id)
            # a repair "Fix Office for me" makes on its way goes right below the step that made it
            $at = -1
            if ($id.StartsWith('fix-', [System.StringComparison]::Ordinal)) {
                for ($i = 0; $i -lt $this.Steps.Count; $i++) { if ($this.Steps[$i].Id -eq $this.PhaseId) { $at = $i } }
                if ($at -ge 0) {
                    while (($at + 1) -lt $this.Steps.Count -and $this.Steps[$at + 1].Id.StartsWith('fix-', [System.StringComparison]::Ordinal)) { $at++ }
                }
            }
            if ($at -ge 0) { $this.Steps.Insert($at + 1, $row) } else { $this.Steps.Add($row) }
        }
        if ($state -eq 'note') {
            $row.Note = $note
            # a note from a step that is still running makes it the current step again
            if ($row.State -eq 'start' -and $this.PhaseId -ne $id) {
                $this.PhaseId = $id
                $this.PhaseTitle = $row.Title
            }
            if ($this.PhaseId -eq $id) { $this.PhaseNote = $note }
        }
        else {
            $row.State = $state
            if ($note.Length -gt 0) { $row.Note = $note }
            if ($state -eq 'start') {
                $this.PhaseId = $id
                $this.PhaseTitle = $row.Title
                $this.PhaseNote = $note
                $this.HasPulse = $false
                $this.ProgressText = ''
                $this.ProgressDone = 0
                $this.ProgressTotal = 0
            }
        }
        $this.DirtySteps = $true
        $this.DirtyHeader = $true
    }

    hidden [void] OnPulse([hashtable]$e, [datetime]$now) {
        $this.HasPulse = $true
        $this.PulseCount++
        $this.PulseLabel = [EventData]::Text($e, 'label')
        $this.PulseState = [EventData]::Text($e, 'state')
        $this.PulseText = [EventData]::Text($e, 'text')
        $this.PulseWhy = [EventData]::Text($e, 'why')
        $this.PulseElapsed = [EventData]::Number($e, 'elapsed')
        $this.PulseBytes = [EventData]::Number($e, 'bytes')
        $this.PulseFiles = [EventData]::Number($e, 'files')
        $this.PulseRate = [EventData]::Number($e, 'rate')
        $this.PulseIo = [EventData]::Number($e, 'io')
        $this.PulseIdle = [EventData]::Number($e, 'idle')
        $this.PulseAt = $now
        $this.DirtyHeader = $true
    }

    hidden [void] OnFinding([hashtable]$e) {
        $row = [FindingRow]::new()
        $row.Id = [EventData]::Text($e, 'id')
        $row.Severity = [EventData]::Text($e, 'severity')
        $row.Title = [EventData]::Text($e, 'title')
        $row.Detail = [EventData]::Text($e, 'detail')
        $row.Fix = [EventData]::Text($e, 'fix')
        $row.Blocking = [EventData]::Flag($e, 'blocking')
        for ($i = 0; $i -lt $this.Findings.Count; $i++) {
            if ($this.Findings[$i].Id -eq $row.Id -and $row.Id.Length -gt 0) { $this.Findings[$i] = $row; $this.DirtyFindings = $true; return }
        }
        $this.Findings.Add($row)
        $this.DirtyFindings = $true
    }

    hidden [void] OnCause([hashtable]$e) {
        $row = [CauseRow]::new()
        $row.Id = [EventData]::Text($e, 'id')
        $row.Strength = [int][EventData]::Number($e, 'strength')
        $row.Title = [EventData]::Text($e, 'title')
        $row.Detail = [EventData]::Text($e, 'detail')
        $row.Fix = [EventData]::Text($e, 'fix')
        $row.NoRetry = [EventData]::Flag($e, 'noRetry')
        $row.Restart = [EventData]::Flag($e, 'restart')
        for ($i = 0; $i -lt $this.Causes.Count; $i++) {
            if ($this.Causes[$i].Id -eq $row.Id) { $this.Causes[$i] = $row; $this.DirtyCauses = $true; return }
        }
        $this.Causes.Add($row)
        $this.DirtyCauses = $true
    }

    hidden [void] OnOffer([hashtable]$e) {
        $row = [OfferRow]::new()
        $row.Id = [EventData]::Text($e, 'id')
        $row.Title = [EventData]::Text($e, 'title')
        $row.What = [EventData]::Text($e, 'what')
        $row.Time = [EventData]::Text($e, 'time')
        $row.Minutes = [int][EventData]::Number($e, 'minutes')
        $row.Restart = [EventData]::Flag($e, 'restart')
        $row.Internet = [EventData]::Flag($e, 'internet')
        $row.Ticked = [EventData]::Flag($e, 'ticked')
        $row.Caution = [EventData]::Text($e, 'caution')
        $row.Reason = [EventData]::Text($e, 'reason')
        if ($row.Id.Length -eq 0) { return }
        for ($i = 0; $i -lt $this.Offers.Count; $i++) {
            if ($this.Offers[$i].Id -eq $row.Id) { $this.Offers[$i] = $row; $this.DirtyOffers = $true; return }
        }
        $this.Offers.Add($row)
        $this.DirtyOffers = $true
    }

    hidden [void] OnFixed([hashtable]$e) {
        $row = [FixRow]::new()
        $row.Id = [EventData]::Text($e, 'id')
        $row.Title = [EventData]::Text($e, 'title')
        $row.State = [EventData]::Text($e, 'state')
        $row.Message = [EventData]::Text($e, 'message')
        $row.Restart = [EventData]::Flag($e, 'restart')
        for ($i = 0; $i -lt $this.Fixes.Count; $i++) {
            if ($this.Fixes[$i].Id -eq $row.Id) { $this.Fixes[$i] = $row; $this.DirtyFindings = $true; return }
        }
        $this.Fixes.Add($row)
        $this.DirtyFindings = $true
    }

    hidden [void] OnDone([hashtable]$e, [datetime]$now) {
        $this.ExitCode = [int][EventData]::Number($e, 'code')
        $this.Ok = [EventData]::Flag($e, 'ok')
        $this.Restart = [EventData]::Flag($e, 'restart')
        $this.Message = [EventData]::Text($e, 'message')
        $this.Finish($now)
        if ($this.ExitCode -eq 3) { $this.Outcome = 'cancelled' }
        elseif ($this.Ok -and $this.Restart) { $this.Outcome = 'restart' }
        elseif ($this.Ok) { $this.Outcome = 'ok' }
        else { $this.Outcome = 'failed' }
        $this.CloseSteps()
    }

    hidden [void] Finish([datetime]$now) {
        $this.Finished = $true
        $this.FinishedAt = $now
        $this.DirtyHeader = $true
    }

    # A step that was running or never reached when the run ends must not stay "running".
    hidden [void] CloseSteps() {
        foreach ($s in $this.Steps) {
            if ($s.State -eq 'start') {
                if ($this.Ok) { $s.State = 'ok' } elseif ($this.Outcome -eq 'cancelled') { $s.State = 'skip' } else { $s.State = 'fail' }
            }
            elseif ($s.State -eq 'pending') {
                $s.State = 'skip'
                if ($s.Note.Length -eq 0) { $s.Note = 'not run' }
            }
        }
        $this.DirtySteps = $true
    }

    [void] Apply([hashtable]$e, [datetime]$now) {
        if ($null -eq $e) { return }
        $this.LastEventAt = $now
        $this.EventCount = $this.EventCount + 1
        $t = [EventData]::Text($e, 't')
        switch ($t) {
            'hello' {
                $this.EngineVersion = [EventData]::Text($e, 'version')
                $this.WorkDir = [EventData]::Text($e, 'workDir')
                $this.OutDir = [EventData]::Text($e, 'outDir')
                $this.Elevated = [EventData]::Flag($e, 'elevated')
                if ([EventData]::Flag($e, 'demo')) { $this.Demo = $true }
                $this.DirtyHeader = $true
            }
            'plan' { $this.OnPlan($e) }
            'phase' { $this.OnPhase($e) }
            'log' { $this.AddLog([EventData]::Text($e, 'level'), [EventData]::Text($e, 'text')) }
            'progress' {
                $this.ProgressText = [EventData]::Text($e, 'text')
                $this.ProgressDone = [EventData]::Number($e, 'done')
                $this.ProgressTotal = [EventData]::Number($e, 'total')
                $this.DirtyHeader = $true
            }
            'summary' {
                $this.Product = [EventData]::Text($e, 'product')
                $this.ProductId = [EventData]::Text($e, 'productId')
                $this.AppsText = [EventData]::Text($e, 'apps')
                $this.Edition = [EventData]::Text($e, 'edition')
                $this.Channel = [EventData]::Text($e, 'channel')
                $this.Language = [EventData]::Text($e, 'language')
                $this.DirtyHeader = $true
            }
            'finding' { $this.OnFinding($e) }
            'offer' { $this.OnOffer($e) }
            'fixed' { $this.OnFixed($e) }
            'choice' {
                $t = [EventData]::Text($e, 'text')
                if ($t.Length -gt 0 -and -not $this.Choices.Contains($t)) { $this.Choices.Add($t); $this.DirtyChoices = $true }
            }
            'health' {
                $this.OfficeHealth = [EventData]::Text($e, 'office')
                $this.DirtyOffers = $true
            }
            'counts' {
                $this.HasCounts = $true
                $this.CountCritical = [int][EventData]::Number($e, 'critical')
                $this.CountFail = [int][EventData]::Number($e, 'fail')
                $this.CountWarn = [int][EventData]::Number($e, 'warn')
                $this.CountPass = [int][EventData]::Number($e, 'pass')
                $this.DirtyFindings = $true
            }
            'pulse' { $this.OnPulse($e, $now) }
            'cause' { $this.OnCause($e) }
            'report' {
                $this.ReportTxt = [EventData]::Text($e, 'txt')
                $this.ReportJson = [EventData]::Text($e, 'json')
                $this.DirtyHeader = $true
            }
            'done' { $this.OnDone($e, $now) }
        }
        $this.Touch()
    }

    # A line of engine output that is not an event (stray text, an error from the host).
    [void] AddRaw([string]$line, [datetime]$now) {
        if ([string]::IsNullOrWhiteSpace($line)) { return }
        $this.LastEventAt = $now
        $this.AddLog('raw', $line)
        $this.Touch()
    }

    # The engine process ended and never said it was done: say so plainly, with what it printed.
    [void] Crash([string]$why, [int]$code, [string[]]$errors, [datetime]$now) {
        if ($this.Finished) { return }
        $this.Ok = $false
        $this.ExitCode = $code
        $this.Outcome = 'crashed'
        $this.Message = $why
        $this.EngineErrors = $errors
        $this.Finish($now)
        $this.CloseSteps()
        $this.AddLog('fail', $why)
        $this.Touch()
    }

    [void] Cancelled([string]$why, [datetime]$now) {
        if ($this.Finished) { return }
        $this.Ok = $false
        $this.ExitCode = 3
        $this.Outcome = 'cancelled'
        $this.Message = $why
        $this.Finish($now)
        $this.CloseSteps()
        $this.AddLog('warn', $why)
        $this.Touch()
    }

    [void] AskedToStop([datetime]$now) {
        $this.CancelAsked = $true
        $this.AddLog('warn', 'Stop requested. Waiting for the current step to end safely.')
        $this.DirtyHeader = $true
        $this.Touch()
    }

    [double] ElapsedSeconds([datetime]$now) {
        $end = $now
        if ($this.Finished -and $this.FinishedAt -gt [datetime]::MinValue) { $end = $this.FinishedAt }
        $s = ($end - $this.StartedAt).TotalSeconds
        if ($s -lt 0) { return 0.0 }
        return $s
    }

    [double] SilenceSeconds([datetime]$now) {
        $s = ($now - $this.LastEventAt).TotalSeconds
        if ($s -lt 0) { return 0.0 }
        return $s
    }

    # Seconds since setup last showed a sign of life, counting the time since the last report.
    [double] IdleNow([datetime]$now) {
        if (-not $this.HasPulse) { return 0.0 }
        $age = ($now - $this.PulseAt).TotalSeconds
        if ($age -lt 0) { $age = 0 }
        return ($this.PulseIdle + $age)
    }

    [LiveInfo] Live([datetime]$now) {
        $i = [LiveInfo]::new()
        if ($this.Finished) {
            $i.Key = 'finished'
            $i.Amplitude = 0.0
            switch ($this.Outcome) {
                'ok' { $i.Headline = 'DONE'; $i.Tone = 'good'; $i.Detail = 'Finished.' }
                'restart' { $i.Headline = 'RESTART'; $i.Tone = 'warn'; $i.Detail = 'Finished. Windows needs a restart.' }
                'cancelled' { $i.Headline = 'STOPPED'; $i.Tone = 'idle'; $i.Detail = 'Stopped before the end.' }
                default { $i.Headline = 'FAILED'; $i.Tone = 'bad'; $i.Detail = 'It did not finish.' }
            }
            return $i
        }
        if ($this.CancelAsked) {
            $i.Key = 'stopping'
            $i.Headline = 'STOPPING'
            $i.Tone = 'warn'
            $i.Amplitude = 0.15
            $i.Detail = 'Waiting for the current step to end safely.'
            return $i
        }
        $silence = $this.SilenceSeconds($now)
        if ($silence -ge 30) {
            $i.Key = 'silent'
            $i.Headline = 'NO NEWS'
            $i.Tone = 'warn'
            $i.Amplitude = 0.05
            $detail = 'OfficeRescue has heard nothing from its engine for ' + [Fmt]::Dur($silence) + '.'
            if ($this.ProgressText.Length -gt 0) { $detail = $detail + ' It was last doing: ' + $this.ProgressText + '. A slow check can take a minute; if this keeps growing, press Stop.' }
            else { $detail = $detail + ' If this keeps growing, press Stop and look at the details.' }
            $i.Detail = $detail
            return $i
        }
        if (-not $this.HasPulse) {
            $i.Key = 'working'
            $i.Headline = 'WORKING'
            $i.Tone = 'good'
            $i.Amplitude = 0.5
            $i.Speed = 0.8
            if ($this.ProgressText.Length -gt 0) { $i.Detail = $this.ProgressText + '.' }
            elseif ($this.PhaseTitle.Length -gt 0) { $i.Detail = $this.PhaseTitle + '.' }
            else { $i.Detail = 'Starting up.' }
            return $i
        }
        $idle = $this.IdleNow($now)
        $state = $this.PulseState
        $i.Detail = $this.PulseText
        if ($state -eq 'Active') { $i.Key = 'live'; $i.Headline = 'LIVE'; $i.Tone = 'good'; $i.Amplitude = 1.0; $i.Speed = 1.6 }
        elseif ($state -eq 'Busy') { $i.Key = 'working'; $i.Headline = 'WORKING'; $i.Tone = 'good'; $i.Amplitude = 0.6; $i.Speed = 1.1 }
        elseif ($state -eq 'Waiting') { $i.Key = 'waiting'; $i.Headline = 'WAITING'; $i.Tone = 'warn'; $i.Amplitude = 0.3; $i.Speed = 0.6 }
        elseif ($state -eq 'Quiet') { $i.Key = 'quiet'; $i.Headline = 'NO SIGN'; $i.Tone = 'warn'; $i.Amplitude = 0.06; $i.Speed = 0.3 }
        elseif ($state -eq 'Stalled') { $i.Key = 'stalled'; $i.Headline = 'STUCK'; $i.Tone = 'bad'; $i.Amplitude = 0.0; $i.Speed = 0.0 }
        else { $i.Key = 'starting'; $i.Headline = 'STARTING'; $i.Tone = 'idle'; $i.Amplitude = 0.3; $i.Speed = 0.8 }
        if ($this.PulseWhy.Length -gt 0) { $i.Detail = $i.Detail + ' (' + $this.PulseWhy + ')' }
        if ($state -eq 'Waiting' -or $state -eq 'Quiet' -or $state -eq 'Stalled') {
            $i.Detail = $i.Detail + ' Last sign of progress: ' + [Fmt]::Dur($idle) + ' ago.'
        }
        return $i
    }

    [double] ExpectedDownloadBytes() {
        $langs = 1
        if ($this.Language.Length -gt 0) { $langs = [Math]::Max(1, ($this.Language -split ',').Count) }
        return (2.7e9 + 0.45e9 * ($langs - 1))
    }

    # One honest sentence about how long this step usually takes. Only the download gets a number
    # derived from measurements; everything else is a usual range, not a promise.
    [string] Hint([datetime]$now) {
        if ($this.Finished) { return '' }
        switch ($this.PhaseId) {
            'preflight' { return 'The checks take about a minute. Nothing is changed in this step.' }
            'diagnose' { return 'The checks take one to three minutes. Nothing is changed in this step.' }
            'clean' { return 'Removing Office usually takes 5 to 15 minutes. Microsoft''s scrubber can add a few more.' }
            'download' {
                $exp = $this.ExpectedDownloadBytes()
                if ($this.HasPulse -and $this.PulseBytes -gt 0 -and $this.PulseRate -gt 65536) {
                    $left = $exp - $this.PulseBytes
                    if ($left -gt 0) {
                        $mins = [Math]::Max(1, [Math]::Ceiling(($left / $this.PulseRate) / 60.0))
                        return ('About ' + [string]$mins + ' min left at this speed. The usual download is about ' + [Fmt]::Bytes($exp) + '.')
                    }
                    return ('The usual download is about ' + [Fmt]::Bytes($exp) + ', so it should finish any moment.')
                }
                return ('The usual download is about ' + [Fmt]::Bytes($exp) + '. How long it takes depends on your internet speed.')
            }
            'install' { return 'Installing usually takes 10 to 40 minutes. Quiet stretches while setup checks its files are normal; the meter shows if it is really stuck.' }
            'verify' { return 'Almost done: checking that every app is really there.' }
            'fix-winhealth' { return 'Windows'' repair tools often stay at one percentage for many minutes. That is normal: let them finish, and do not turn the PC off.' }
            'fix-drive' { return 'The disk check reads the whole drive. On a big or slow disk that takes a while.' }
            'fix-officeonline' { return 'Online Repair downloads Office again and reinstalls it. It takes about as long as a fresh install.' }
            'fix-officequick' { return 'Quick Repair checks every Office file on this PC. It needs no internet.' }
            'fix-space' { return 'Deleting many small temporary files takes a moment.' }
        }
        return ''
    }

    # "Step 2 of 5" for the running step ('' when there is only one step or none is running).
    [string] StepOf() {
        $n = 0
        for ($i = 0; $i -lt $this.Steps.Count; $i++) {
            if ($this.Steps[$i].Id -eq $this.PhaseId) { $n = $i + 1 }
        }
        if ($n -eq 0 -or $this.Steps.Count -le 1) { return '' }
        return ('Step ' + [string]$n + ' of ' + [string]$this.Steps.Count)
    }

    [bool] CauseNeedsRestart() {
        foreach ($c in $this.Causes) { if ($c.Restart) { return $true } }
        return $false
    }

    [bool] CauseForbidsRetry() {
        foreach ($c in $this.Causes) { if ($c.NoRetry) { return $true } }
        return $false
    }

    [bool] HasBlockingFinding() {
        foreach ($f in $this.Findings) { if ($f.Blocking) { return $true } }
        return $false
    }

    # Windows must restart to finish or to clear what is in the way.
    [bool] NeedsRestart() {
        if ($this.Restart -or $this.CauseNeedsRestart()) { return $true }
        foreach ($x in $this.Fixes) { if ($x.Restart -and ($x.State -ne 'skipped')) { return $true } }
        foreach ($f in $this.Findings) {
            if ($f.Id -eq 'PEND.REBOOT' -or $f.Id -eq 'HW.VOLUME.DIRTY') { return $true }
            if ($f.Id -eq 'PEND.FILERENAME' -and $f.Blocking) { return $true }
        }
        return $false
    }

    [bool] FixesFailed() {
        foreach ($x in $this.Fixes) { if (@('failed', 'partial') -contains $x.State) { return $true } }
        return $false
    }

    # The action the person should take after this run: 'Auto' (Fix Office for me), 'Install', or ''.
    [string] NextAction() {
        if (-not $this.Finished -or $this.Demo -or $this.Preview) { return '' }
        if ($this.Outcome -eq 'cancelled' -or $this.Outcome -eq 'crashed') { return '' }
        if ($this.Action -eq 'Clean' -and (@('ok', 'restart') -contains $this.Outcome)) { return 'Install' }
        if ($this.Action -eq 'Auto' -and $this.Outcome -eq 'restart') {
            # a restart between removing the old Office and installing the new one: the fix is not finished yet
            foreach ($s in $this.Steps) { if ($s.Id -eq 'install' -and $s.State -eq 'ok') { return '' } }
            return 'Auto'
        }
        if (@('Diagnose', 'Repair', 'Verify') -notcontains $this.Action) { return '' }
        if (@('broken', 'none') -notcontains $this.OfficeHealth) { return '' }
        if ($this.HasBlockingFinding()) { return '' }
        if ($this.Action -eq 'Repair' -and $this.FixesFailed()) { return '' }
        return 'Auto'
    }

    # What the person should do now that the run has ended: always one plain next step.
    [string] Next() {
        if (-not $this.Finished) { return '' }
        $fix = ''
        foreach ($c in $this.Causes) {
            if ($fix.Length -eq 0 -and $c.Fix.Length -gt 0) { $fix = $c.Fix }
        }
        $tick = 'Tick what you want fixed above and press "Fix the ticked problems". Nothing changes until you do.'
        if ($this.Demo -and $this.NeedsRestart() -and $this.Fixes.Count -gt 0) { return 'In a real run, Windows would now restart to finish the repairs. This was a demo: nothing on this PC was changed.' }
        if ($this.Preview -and @('ok', 'failed') -contains $this.Outcome) {
            $real = 'This was only a preview: nothing on this PC was changed. To do it for real, untick "Preview only" under More options and press the button again.'
            if ($this.Outcome -eq 'failed') { $real = 'This was only a preview, and a real run would stop here too. Nothing on this PC was changed.' }
            return $real
        }
        $next = $this.NextAction()
        if ($this.Action -eq 'Repair') {
            if ($this.Outcome -eq 'restart' -or ($this.Outcome -eq 'ok' -and $this.NeedsRestart())) {
                if ($next -eq 'Auto') { return 'Save your work, then press "Restart Windows now". When Windows is back, open OfficeRescue again: it shows the next step (Fix Office for me).' }
                return 'Save your work, then press "Restart Windows now" to finish the repairs.'
            }
            if ($this.Outcome -eq 'ok') {
                if ($next -eq 'Auto') { return 'Your PC is ready. Next: press "Next: Fix Office for me".' }
                return 'Done. Nothing else is needed.'
            }
            if ($this.Outcome -eq 'failed') { return 'Some repairs did not work. The list says why; "Open report" has the details.' }
        }
        switch ($this.Outcome) {
            'ok' {
                if ($this.Offers.Count -gt 0 -and (@('Diagnose', 'Verify') -contains $this.Action)) { return $tick }
                if ($next -eq 'Auto') { return 'Nothing was changed. Next: press "Next: Fix Office for me".' }
                if ($this.Action -eq 'Diagnose' -or $this.Action -eq 'ScanTemplate') { return 'Nothing was changed. Open the report to read everything that was found.' }
                if ($this.Action -eq 'Verify') { return 'Everything you asked for is installed. Open the apps once to sign in or activate them.' }
                if ($this.Action -eq 'Clean') { return 'Office is removed. When you are ready, press "Next: Install Office".' }
                return 'Next: open Word or Excel and sign in or enter your product key to activate Office. OfficeRescue never activates Office for you.'
            }
            'restart' { return 'Windows must restart before Office is ready. Save your work, then press "Restart Windows now".' }
            'cancelled' { return 'Run OfficeRescue again to finish, or to clean up what was left behind.' }
            'crashed' { return 'Press "Copy summary" and send it, together with the details below, to whoever is helping you.' }
        }
        $lead = ''
        if ($this.CauseNeedsRestart()) { $lead = 'Restart Windows first. ' }
        $more = ''
        if ($this.Offers.Count -gt 0) { $more = ' OfficeRescue can fix some of the problems it found: tick them above and press "Fix the ticked problems".' }
        if ($fix.Length -gt 0) {
            if ($this.CauseForbidsRetry()) { return ($lead + 'Do not run it again before this is fixed: ' + $fix + $more) }
            return ($lead + $fix + $more)
        }
        if ($this.Offers.Count -gt 0) { return ($lead + 'OfficeRescue found problems it can fix. ' + $tick) }
        if ($lead.Length -gt 0) { return ($lead + 'Then run OfficeRescue again.') }
        return 'Open the report and send it to whoever is helping you. The details below show what happened.'
    }

    [string] SummaryText() {
        $lines = [System.Collections.Generic.List[string]]::new()
        $lines.Add('OfficeRescue ' + $this.EngineVersion + ' - ' + $this.Title)
        $lines.Add('Result: ' + $this.Outcome + ' (exit code ' + [string]$this.ExitCode + ')')
        if ($this.Message.Length -gt 0) { $lines.Add($this.Message) }
        foreach ($c in $this.Causes) { $lines.Add('Cause (' + $c.StrengthText() + '): ' + $c.Title + ' - ' + $c.Fix) }
        foreach ($f in $this.Findings) { $lines.Add('[' + $f.Severity + '] ' + $f.Title) }
        foreach ($x in $this.Fixes) { $lines.Add('[' + $x.Label() + '] ' + $x.Title + ': ' + $x.Message) }
        foreach ($o in $this.Offers) { $lines.Add('Can fix: ' + $o.Title) }
        foreach ($c in $this.Choices) { $lines.Add('Your options: ' + $c) }
        if ($this.ReportTxt.Length -gt 0) { $lines.Add('Report: ' + $this.ReportTxt) }
        return ($lines.ToArray() -join [Environment]::NewLine)
    }
}

class LaunchOptions {
    [string] $Action = 'Auto'
    [string] $Product = 'Auto'
    [string[]] $Apps = @('Word', 'Excel', 'PowerPoint')
    [string[]] $AddOns = @()
    [string] $Language = 'MatchOS'
    [string] $Architecture = 'Auto'
    [string] $TemplatePath = ''
    [bool] $DryRun = $false
    [bool] $KeepSource = $false
    [bool] $Deep = $false
    [bool] $NoRestorePoint = $false
    [bool] $NoEscalate = $false
    [bool] $Silent = $false
    [bool] $Force = $false
    [string] $Demo = ''
    [bool] $DemoFast = $false
    # Repair: the repair ids that were ticked
    [string[]] $Fix = @()
    # what "Choose for me" means on this PC (see OwnedOffice), and what is there now
    [string] $AutoProduct = 'M365-Home'
    [string] $AutoSource = ''
    [string[]] $Installed = @()
    # whether Office is on this PC (the window looks before each choice; assumed when unknown)
    [bool] $OfficeHere = $true
    [string[]] $OpenApps = @()

    [string] Headline() {
        switch ($this.Action) {
            'Auto' { return 'Fix Office' }
            'Diagnose' { return 'Check this PC' }
            'Repair' { return 'Fix this PC' }
            'Clean' { return 'Remove Office' }
            'Install' { return 'Install Office' }
            'Verify' { return 'Check my Office' }
            'ScanTemplate' { return 'Check an Excel file' }
        }
        return 'Run'
    }

    [bool] IsDemo() { return (-not [string]::IsNullOrEmpty($this.Demo)) }

    [bool] ChangesSystem() {
        if ($this.IsDemo() -or $this.DryRun) { return $false }
        return (@('Auto', 'Clean', 'Install', 'Repair') -contains $this.Action)
    }

    # One plain line on what the chosen action means for the Office on this PC ('' when there is nothing to say).
    [string] OfficeNote() {
        if ($this.IsDemo()) { return '' }
        switch ($this.Action) {
            'Auto' {
                if ($this.OfficeHere) { return 'Office is installed on this PC. Fix Office for me removes it and installs it again, so use it when Office is broken.' }
                return 'No Office was found on this PC, so Fix Office for me simply installs it.'
            }
            'Install' {
                if ($this.OfficeHere) { return 'Office is already installed on this PC. Install Office adds the apps you choose. If Office is broken, choose Step 2: Fix Office for me instead.' }
            }
            'Verify' {
                if (-not $this.OfficeHere) { return 'No Office was found on this PC, so there is nothing to check. Choose Step 2: Fix Office for me to install it.' }
            }
            'Clean' {
                if (-not $this.OfficeHere) { return 'No installed Office was found. Remove Office still clears what is left of an old Office, if anything is.' }
            }
        }
        return ''
    }

    # Whether the action can do anything on this PC: checking an Office that is not there cannot.
    [bool] Possible() { return -not ($this.Action -eq 'Verify' -and -not $this.OfficeHere -and -not $this.IsDemo()) }

    # Whether that line deserves a second look (an installed Office would be replaced or added to, or
    # nothing can be done) rather than being plain information.
    [bool] OfficeCaution() { return ((@('Auto', 'Install') -contains $this.Action) -and $this.OfficeHere) -or (-not $this.Possible()) }

    # The "More options" that do something for an action. The window shows only these.
    #   Preview: -DryRun                 Keep: -KeepSource (the download is removed after the install)
    #   Deep: -Deep (only the full check reads 90 days of events and runs sfc /verifyonly)
    #   NoRestore: -NoRestorePoint (made before Office is removed)
    #   NoEscalate: no removal of leftovers by hand    Silent: -Silent (Microsoft's setup window)
    #   Template: -TemplatePath (decides which Office is installed)
    static [string[]] OptionsFor([string]$action) {
        switch ($action) {
            'Diagnose' { return [string[]]@('Deep') }
            'Auto' { return [string[]]@('Preview', 'Keep', 'NoRestore', 'NoEscalate', 'Silent', 'Template') }
            'Install' { return [string[]]@('Preview', 'Keep', 'Silent', 'Template') }
            'Clean' { return [string[]]@('Preview', 'NoRestore', 'NoEscalate') }
            'ScanTemplate' { return [string[]]@('Template') }
        }
        return [string[]]@()
    }

    # Clears what does nothing for the chosen action: a box ticked under another action stays hidden and off.
    [void] DropUnused() {
        $use = [LaunchOptions]::OptionsFor($this.Action)
        if ($use -notcontains 'Preview') { $this.DryRun = $false }
        if ($use -notcontains 'Keep') { $this.KeepSource = $false }
        if ($use -notcontains 'Deep') { $this.Deep = $false }
        if ($use -notcontains 'NoRestore') { $this.NoRestorePoint = $false }
        if ($use -notcontains 'NoEscalate') { $this.NoEscalate = $false }
        if ($use -notcontains 'Silent') { $this.Silent = $false }
        if ($use -notcontains 'Template') { $this.TemplatePath = '' }
    }

    # The ticked repairs, in the order they run.
    [RepairInfo[]] FixList() {
        $out = [System.Collections.Generic.List[RepairInfo]]::new()
        foreach ($id in [RepairCatalog]::Parse(($this.Fix -join ','), $null)) { $out.Add([RepairCatalog]::Find($id)) }
        return $out.ToArray()
    }

    [bool] FixesOffice() {
        foreach ($r in $this.FixList()) { if ($r.Id -like 'OFFICE*') { return $true } }
        return $false
    }

    [bool] NeedsApps() { return (@('Auto', 'Install', 'Verify') -contains $this.Action) }

    [string] ProductKey() {
        $key = $this.Product
        if ([string]::IsNullOrWhiteSpace($key) -or $key -ieq 'Auto') {
            $key = $this.AutoProduct
            if ([string]::IsNullOrWhiteSpace($key)) { $key = 'M365-Home' }
        }
        return $key
    }

    [string] ProductLabel() {
        $key = $this.ProductKey()
        $p = [Catalog]::Find($key)
        if ($null -eq $p) { return $this.Product }
        return $p.Label
    }

    [string] AppsLabel() {
        $names = [System.Collections.Generic.List[string]]::new()
        foreach ($k in $this.Apps) {
            $a = [AppCatalog]::Find($k)
            if ($null -ne $a) { $names.Add($a.Label) } else { $names.Add($k) }
        }
        foreach ($k in $this.AddOns) { $names.Add($k) }
        if ($names.Count -eq 0) { return 'no apps chosen' }
        return ($names.ToArray() -join ', ')
    }

    # One line describing what will happen with the current choices.
    [string] Summary() {
        if ($this.IsDemo()) { return 'Plays a scripted demo. Nothing on this PC is changed.' }
        $what = ''
        switch ($this.Action) {
            'Auto' { $what = 'Check this PC (and fix small problems), remove the old Office if there is one, install ' + $this.AppsLabel() + ' from ' + $this.ProductLabel() + ', then check the result.' }
            'Diagnose' { $what = 'Check Windows, the disk, the network, security software and Office, and list what OfficeRescue can fix. Nothing is changed until you say yes.' }
            'Repair' {
                $names = [System.Collections.Generic.List[string]]::new()
                foreach ($r in $this.FixList()) { $names.Add($r.Title) }
                $what = 'Fix: ' + ($names.ToArray() -join ', ') + '.'
            }
            'Clean' {
                $what = 'Remove Microsoft Office and its leftovers. Nothing is installed.'
                if ($this.NoEscalate) { $what = 'Remove Microsoft Office with Microsoft''s own tools only. Nothing is installed.' }
            }
            'Install' { $what = 'Install ' + $this.AppsLabel() + ' from ' + $this.ProductLabel() + ', without removing anything first.' }
            'Verify' { $what = 'Check that ' + $this.AppsLabel() + ' are installed, and offer Microsoft''s own repair for Office.' }
            'ScanTemplate' { $what = 'Read the Excel file and report the Office version it needs.' }
        }
        if ($this.DryRun -and $this.ChangesSystemIgnoringPreview()) { $what = 'Preview only: ' + $what + ' (nothing will really be changed)' }
        return $what
    }

    hidden [bool] ChangesSystemIgnoringPreview() { return (@('Auto', 'Clean', 'Install', 'Repair') -contains $this.Action) }

    [string[]] Problems() {
        $p = [System.Collections.Generic.List[string]]::new()
        $prod = $null
        if (-not [string]::IsNullOrWhiteSpace($this.Product) -and $this.Product -ine 'Auto') {
            $prod = [Catalog]::Find($this.Product)
            if ($null -eq $prod) { $p.Add('The product "' + $this.Product + '" is not recognised.') }
        }
        if ($this.NeedsApps() -and $this.Apps.Length -eq 0) {
            if ($null -eq $prod -or -not $prod.Standalone) { $p.Add('Pick at least one app.') }
        }
        $lang = ([string]$this.Language -replace '\s', '')
        if ($lang.Length -eq 0) { $p.Add('Type a language such as en-us, or choose "Same as Windows".') }
        elseif ($lang -notmatch '^(?i)(MatchOS|[a-z]{2,3}(-[a-z0-9]{2,8}){0,2})(,(MatchOS|[a-z]{2,3}(-[a-z0-9]{2,8}){0,2}))*$') {
            $p.Add('"' + $this.Language + '" does not look like a language id. Examples: en-us, fr-fr, de-de, or several separated by commas.')
        }
        if (-not [string]::IsNullOrWhiteSpace($this.TemplatePath)) {
            if (-not [System.IO.File]::Exists($this.TemplatePath)) { $p.Add('The Excel file was not found: ' + $this.TemplatePath) }
        }
        if ($this.Action -eq 'ScanTemplate' -and [string]::IsNullOrWhiteSpace($this.TemplatePath)) { $p.Add('Choose the Excel file to check.') }
        if ($this.Action -eq 'Repair' -and $this.FixList().Length -eq 0 -and -not $this.IsDemo()) { $p.Add('Tick at least one problem to fix.') }
        return $p.ToArray()
    }

    # The plain-language question shown before anything is changed. Empty when nothing is changed.
    [string] Confirmation() {
        if (-not $this.ChangesSystem()) { return '' }
        $lines = [System.Collections.Generic.List[string]]::new()
        $lines.Add('OfficeRescue is about to:')
        if ($this.Action -eq 'Repair') {
            foreach ($l in [RepairCatalog]::Describe($this.FixList())) { $lines.Add($l) }
            foreach ($w in $this.Warnings()) { $lines.Add(''); $lines.Add($w) }
            $lines.Add('')
            $lines.Add('Save your work and close your programs first. Keep the PC plugged in and do not turn it off while it works.')
            $lines.Add('Copies are kept of every setting that is changed.')
            return ($lines.ToArray() -join [Environment]::NewLine)
        }
        $n = 1
        if ($this.Action -eq 'Auto') { $lines.Add('  ' + [string]$n + '. Check this PC, and fix small problems that would stop an install (switched-off services, the clock, network settings)'); $n++ }
        if ($this.Action -eq 'Auto' -or $this.Action -eq 'Clean') {
            if ($this.OfficeHere) { $lines.Add('  ' + [string]$n + '. Remove the Microsoft Office that is on this PC (your documents are not touched)') }
            else { $lines.Add('  ' + [string]$n + '. Clear what is left of an old Office, if anything is (no installed Office was found)') }
            $n++
        }
        if ($this.Action -eq 'Auto' -or $this.Action -eq 'Install') {
            $lines.Add('  ' + [string]$n + '. Download and install ' + $this.ProductLabel() + ': ' + $this.AppsLabel()); $n++
            $lines.Add('  ' + [string]$n + '. Check that the apps are really there'); $n++
        }
        foreach ($n in $this.Warnings()) { $lines.Add(''); $lines.Add($n) }
        $lines.Add('')
        if ($this.Action -eq 'Clean') { $lines.Add('This usually takes 10 to 30 minutes.') }
        else {
            $lines.Add('This usually takes 30 to 90 minutes, longer on a slow PC or connection.')
            $lines.Add('It downloads about 3 GB from Microsoft. If you pay for mobile data by the GB, use Wi-Fi.')
        }
        $lines.Add('Save and close your Office files first. Keep the PC plugged in and do not close the lid.')
        $lines.Add('OfficeRescue never activates or licenses Office; you do that yourself afterwards.')
        if ($this.Force) { $lines.Add(''); $lines.Add('"Try anyway" is on: safety checks that would normally stop the run are skipped.') }
        return ($lines.ToArray() -join [Environment]::NewLine)
    }

    # Things the person should know before saying yes, from what is on this PC right now.
    [string[]] Warnings() {
        $w = [System.Collections.Generic.List[string]]::new()
        if (-not $this.ChangesSystem()) { return $w.ToArray() }
        if ($this.Action -eq 'Repair') {
            if ($this.FixesOffice() -and $this.OpenApps.Length -gt 0) {
                $w.Add('Open now: ' + ($this.OpenApps -join ', ') + '. Office''s repair closes them, and anything not saved in them is lost. Save your work first.')
            }
            return $w.ToArray()
        }
        $removes = (@('Auto', 'Clean') -contains $this.Action)
        if ($removes -and $this.OpenApps.Length -gt 0) {
            $w.Add('Open now: ' + ($this.OpenApps -join ', ') + '. OfficeRescue closes them, and anything not saved in them is lost. Save your work first.')
        }
        $have = [Catalog]::Owned($this.Installed)
        if ($this.Action -eq 'Auto' -and $have -and ($have -ine $this.ProductKey())) {
            $old = [string]([Catalog]::Find($have)).Label
            $w.Add('This PC has ' + $old + ' now, and it is replaced by ' + $this.ProductLabel() + '. If ' + $old + ' was bought once (not a subscription), choose it under Product instead, or the new one may not activate.')
        }
        if ($removes) {
            foreach ($a in @('Visio', 'Project')) {
                $there = $false
                foreach ($id in $this.Installed) { if ($id -match ('^(?i)' + $a)) { $there = $true } }
                if (-not $there) { continue }
                if ($this.Action -eq 'Clean') { $w.Add($a + ' is on this PC and is removed too.') }
                elseif ($this.AddOns -notcontains $a) { $w.Add($a + ' is on this PC and is removed too. Tick ' + $a + ' under Extra products to install it again.') }
            }
        }
        return $w.ToArray()
    }

    [string[]] ToArgs([string]$scriptPath, [string]$cancelFile, [string]$workDir, [string]$outDir, [int]$parentPid) {
        $a = [System.Collections.Generic.List[string]]::new()
        foreach ($t in @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File')) { $a.Add($t) }
        $a.Add($scriptPath)
        $a.Add('-Mode'); $a.Add($this.Action)
        $a.Add('-EventStream'); $a.Add('-NoElevate'); $a.Add('-Yes')
        if ($cancelFile) { $a.Add('-CancelFile'); $a.Add($cancelFile) }
        if ($parentPid -gt 0) { $a.Add('-ParentPid'); $a.Add([string]$parentPid) }
        if ($workDir) { $a.Add('-WorkDir'); $a.Add($workDir) }
        if ($outDir) { $a.Add('-OutDir'); $a.Add($outDir) }
        if (-not [string]::IsNullOrWhiteSpace($this.Product)) { $a.Add('-Product'); $a.Add($this.Product) }
        if ($this.Apps.Length -gt 0) { $a.Add('-Apps'); $a.Add(($this.Apps -join ',')) }
        if ($this.AddOns.Length -gt 0) { $a.Add('-AddOns'); $a.Add(($this.AddOns -join ',')) }
        if (-not [string]::IsNullOrWhiteSpace($this.Language)) { $a.Add('-Language'); $a.Add(([string]$this.Language -replace '\s', '')) }
        if (-not [string]::IsNullOrWhiteSpace($this.Architecture)) { $a.Add('-Architecture'); $a.Add($this.Architecture) }
        if (-not [string]::IsNullOrWhiteSpace($this.TemplatePath)) { $a.Add('-TemplatePath'); $a.Add($this.TemplatePath) }
        if ($this.Fix.Length -gt 0) { $a.Add('-Fix'); $a.Add(($this.Fix -join ',')) }
        if ($this.DryRun) { $a.Add('-DryRun') }
        if ($this.KeepSource) { $a.Add('-KeepSource') }
        if ($this.Deep) { $a.Add('-Deep') }
        if ($this.NoRestorePoint) { $a.Add('-NoRestorePoint') }
        if ($this.NoEscalate) { $a.Add('-NoEscalate') }
        elseif ($this.Action -eq 'Clean' -and -not $this.IsDemo()) { $a.Add('-Aggressive') }
        if ($this.Silent) { $a.Add('-Silent') }
        if ($this.Force) { $a.Add('-Force') }
        if ($this.IsDemo()) {
            $a.Add('-Demo'); $a.Add($this.Demo)
            if ($this.DemoFast) { $a.Add('-DemoFast') }
        }
        return $a.ToArray()
    }
}

# Starts the engine as a child process and hands its output back without threads or events:
# one outstanding ReadLineAsync per stream, checked from the caller's timer.
class EngineRunner {
    [object] $Proc = $null
    [object] $OutTask = $null
    [object] $ErrTask = $null
    [bool] $OutEof = $false
    [bool] $ErrEof = $false
    [string] $StartError = ''
    [string] $Arguments = ''
    [int] $ExitCode = -1
    [datetime] $StartedAt = [datetime]::Now
    [datetime] $ExitSeenAt = [datetime]::MinValue
    [System.Collections.Generic.List[string]] $ErrTail

    EngineRunner() {
        $this.ErrTail = [System.Collections.Generic.List[string]]::new()
    }

    static [string] HostExe() {
        try { return [System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName } catch { }
        return 'powershell.exe'
    }

    [bool] Start([string[]]$engineArgs) {
        $this.Arguments = [ArgLine]::Join($engineArgs)
        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = [EngineRunner]::HostExe()
        $psi.Arguments = $this.Arguments
        $psi.UseShellExecute = $false
        $psi.CreateNoWindow = $true
        $psi.RedirectStandardOutput = $true
        $psi.RedirectStandardError = $true
        $psi.RedirectStandardInput = $true
        $psi.StandardOutputEncoding = [System.Text.Encoding]::UTF8
        $psi.StandardErrorEncoding = [System.Text.Encoding]::UTF8
        try {
            $this.Proc = [System.Diagnostics.Process]::Start($psi)
            # nothing the engine might ask for can be answered; closing stdin makes a stray prompt return at once
            $this.Proc.StandardInput.Close()
            $this.StartedAt = [datetime]::Now
            return $true
        }
        catch {
            $this.StartError = $_.Exception.Message
            $this.Proc = $null
            return $false
        }
        return $false   # not reached; keeps every code path returning
    }

    hidden [string[]] Drain([string]$which) {
        $got = [System.Collections.Generic.List[string]]::new()
        if ($null -eq $this.Proc) { return $got.ToArray() }
        $guard = 0
        while ($guard -lt 400) {
            $guard++
            if ($which -eq 'out') {
                if ($this.OutEof) { break }
                if ($null -eq $this.OutTask) { $this.OutTask = $this.Proc.StandardOutput.ReadLineAsync() }
                if (-not $this.OutTask.IsCompleted) { break }
                $line = $null
                try { $line = $this.OutTask.Result } catch { $line = $null }
                $this.OutTask = $null
                if ($null -eq $line) { $this.OutEof = $true; break }
                $got.Add([string]$line)
            }
            else {
                if ($this.ErrEof) { break }
                if ($null -eq $this.ErrTask) { $this.ErrTask = $this.Proc.StandardError.ReadLineAsync() }
                if (-not $this.ErrTask.IsCompleted) { break }
                $line = $null
                try { $line = $this.ErrTask.Result } catch { $line = $null }
                $this.ErrTask = $null
                if ($null -eq $line) { $this.ErrEof = $true; break }
                $got.Add([string]$line)
            }
        }
        return $got.ToArray()
    }

    # Lines the engine printed since the last call (stdout). Error output is kept in ErrTail.
    [string[]] Poll() {
        $err = $this.Drain('err')
        foreach ($l in $err) {
            if ([string]::IsNullOrWhiteSpace($l)) { continue }
            $this.ErrTail.Add($l)
            if ($this.ErrTail.Count -gt 40) { $this.ErrTail.RemoveAt(0) }
        }
        return $this.Drain('out')
    }

    [bool] Alive() {
        if ($null -eq $this.Proc) { return $false }
        try { return (-not $this.Proc.HasExited) } catch { return $false }
        return $false   # not reached; keeps every code path returning
    }

    # True once the process has ended and everything it printed has been read. A program the engine
    # started can keep the pipes open after the engine itself is gone, so a few seconds after the
    # exit that no longer counts.
    [bool] Finished() {
        if ($null -eq $this.Proc) { return $true }
        if ($this.Alive()) { return $false }
        try { $this.ExitCode = [int]$this.Proc.ExitCode } catch { }
        if ($this.ExitSeenAt -eq [datetime]::MinValue) { $this.ExitSeenAt = [datetime]::Now }
        if ($this.OutEof -and $this.ErrEof) { return $true }
        return (([datetime]::Now - $this.ExitSeenAt).TotalSeconds -gt 4)
    }

    [void] RequestStop([string]$cancelFile) {
        if ([string]::IsNullOrEmpty($cancelFile)) { return }
        try { [System.IO.File]::WriteAllText($cancelFile, 'stop') } catch { }
    }

    [void] Kill() {
        if ($null -eq $this.Proc) { return }
        if ([Environment]::OSVersion.Platform -eq [PlatformID]::Win32NT) {
            try {
                $psi = New-Object System.Diagnostics.ProcessStartInfo
                $psi.FileName = [NativeProc]::Sys32('taskkill.exe')
                $psi.Arguments = '/PID ' + [string]$this.Proc.Id + ' /T /F'
                $psi.UseShellExecute = $false
                $psi.CreateNoWindow = $true
                $k = [System.Diagnostics.Process]::Start($psi)
                [void]$k.WaitForExit(8000)
            }
            catch { }
        }
        try { if (-not $this.Proc.HasExited) { $this.Proc.Kill() } } catch { }
    }

    [void] Dispose() {
        if ($null -ne $this.Proc) {
            try { $this.Proc.Dispose() } catch { }
            $this.Proc = $null
        }
    }
}

# The window talks to this class and nothing else. Every method does nothing by default, so a
# test can use the base class (or RecordingView) in place of the real window.
class GuiView {
    [void] ShowHome() { }
    [void] ShowRun([RunModel]$m) { }
    [void] Render([RunModel]$m, [datetime]$now) { }
    [void] Clock([RunModel]$m, [datetime]$now) { }
    [void] Beat([RunModel]$m, [datetime]$now) { }
    [bool] Confirm([string]$title, [string]$text, [string]$yes, [string]$no) { return $true }
    [void] Notify([string]$title, [string]$text) { }
    [void] CloseWindow() { }
}

class RecordingView : GuiView {
    [System.Collections.Generic.List[string]] $Calls
    [bool] $ConfirmAnswer = $true
    [int] $Renders = 0

    RecordingView() {
        $this.Calls = [System.Collections.Generic.List[string]]::new()
    }

    [void] ShowHome() { $this.Calls.Add('home') }
    [void] ShowRun([RunModel]$m) { $this.Calls.Add('run') }
    [void] Render([RunModel]$m, [datetime]$now) { $this.Renders = $this.Renders + 1 }
    [bool] Confirm([string]$title, [string]$text, [string]$yes, [string]$no) { $this.Calls.Add('confirm:' + $title); return $this.ConfirmAnswer }
    [void] Notify([string]$title, [string]$text) { $this.Calls.Add('notify:' + $title) }
    [void] CloseWindow() { $this.Calls.Add('close') }
}

class GuiController {
    [Ctx] $Ctx
    [GuiView] $View
    [RunModel] $Model
    [EngineRunner] $Runner
    [LaunchOptions] $Last
    [string] $ScriptPath = ''
    [string] $CancelFile = ''
    [datetime] $StopAskedAt = [datetime]::MinValue
    [datetime] $DoneAt = [datetime]::MinValue
    [int] $RenderedVersion = -1
    [datetime] $ClockAt = [datetime]::MinValue
    [int] $StopGraceSeconds = 30
    [bool] $Ended = $true

    GuiController([Ctx]$ctx, [GuiView]$view, [string]$scriptPath) {
        $this.Ctx = $ctx
        $this.View = $view
        $this.ScriptPath = $scriptPath
        $this.Model = [RunModel]::new()
    }

    [bool] Running() { return (-not $this.Ended) }

    hidden [string] CancelPath() {
        $dir = $this.Ctx.WorkDir
        if ([string]::IsNullOrEmpty($dir) -or -not [System.IO.Directory]::Exists($dir)) { $dir = [System.IO.Path]::GetTempPath() }
        return [EnvUtil]::Join($dir, 'cancel-' + [Fmt]::Stamp() + '.flag')
    }

    [bool] Launch([LaunchOptions]$o, [datetime]$now) {
        if ($this.Running()) { return $false }
        $problems = $o.Problems()
        if ($problems.Length -gt 0) {
            $this.View.Notify('Please check your choices', ($problems -join [Environment]::NewLine))
            return $false
        }
        if ($o.ChangesSystem() -and (-not $this.Ctx.IsAdmin)) {
            $what = 'Removing or installing Office needs administrator rights.'
            if ($o.Action -eq 'Repair') { $what = 'Fixing these problems needs administrator rights.' }
            $this.View.Notify('Administrator rights needed', ($what + ' Close this window, start OfficeRescue again and answer Yes when Windows asks.'))
            return $false
        }
        if ($o.ChangesSystem() -and [EnvUtil]::OnWindows()) {
            try { $o.OpenApps = [ProcUtil]::Friendly([ProcUtil]::Running([ProcUtil]::AppNames())) } catch { }
        }
        $ask = $o.Confirmation()
        if ($ask.Length -gt 0) {
            if (-not $this.View.Confirm('Ready to start?', $ask, 'Start', 'Not yet')) { return $false }
        }
        $this.CancelFile = $this.CancelPath()
        try { if ([System.IO.File]::Exists($this.CancelFile)) { [System.IO.File]::Delete($this.CancelFile) } } catch { }
        $parent = 0
        try { $parent = [System.Diagnostics.Process]::GetCurrentProcess().Id } catch { }
        $engineArgs = $o.ToArgs($this.ScriptPath, $this.CancelFile, $this.Ctx.WorkDir, $this.Ctx.OutDir, $parent)
        $engine = [EngineRunner]::new()
        if (-not $engine.Start($engineArgs)) {
            $this.View.Notify('The engine could not be started', $engine.StartError)
            return $false
        }
        $m = [RunModel]::new()
        $m.Title = $o.Headline()
        $m.Action = $o.Action
        $m.Demo = $o.IsDemo()
        $m.Preview = ($o.DryRun -and -not $o.IsDemo())
        if ($m.Preview) { $m.Title = 'Preview: ' + $m.Title }
        $m.Elevated = $this.Ctx.IsAdmin
        $m.StartedAt = $now
        $m.LastEventAt = $now
        $m.PulseAt = $now
        $this.Model = $m
        $this.Runner = $engine
        $this.Last = $o
        $this.Ended = $false
        $this.StopAskedAt = [datetime]::MinValue
        $this.DoneAt = [datetime]::MinValue
        $this.RenderedVersion = -1
        $this.View.ShowRun($m)
        return $true
    }

    hidden [void] Conclude([datetime]$now) {
        $this.Ended = $true
        if ($null -ne $this.Runner) {
            foreach ($l in $this.Runner.ErrTail) { $this.Model.AddRaw($l, $now) }
            $this.Runner.Dispose()
        }
        try { if ($this.CancelFile -and [System.IO.File]::Exists($this.CancelFile)) { [System.IO.File]::Delete($this.CancelFile) } } catch { }
    }

    # Called from the window's timer a few times a second.
    [void] Tick([datetime]$now) {
        if ($null -ne $this.Runner -and (-not $this.Ended)) {
            $lines = $this.Runner.Poll()
            foreach ($l in $lines) {
                $e = [EventLine]::Parse($l)
                if ($null -ne $e) { $this.Model.Apply($e, $now) } else { $this.Model.AddRaw($l, $now) }
            }
            if ($this.Model.Finished) {
                # the engine said it was done; give it a moment to exit, then make sure it did
                if ($this.DoneAt -eq [datetime]::MinValue) { $this.DoneAt = $now }
                if ($this.Runner.Finished() -or (($now - $this.DoneAt).TotalSeconds -gt 10)) {
                    if ($this.Runner.Alive()) { $this.Runner.Kill() }
                    $this.Conclude($now)
                }
            }
            elseif ($this.Runner.Finished()) {
                $err = $this.Runner.ErrTail.ToArray()
                $why = 'The engine stopped without finishing (exit code ' + [string]$this.Runner.ExitCode + ').'
                if ($err.Length -gt 0) { $why = $why + ' Its last message: ' + $err[$err.Length - 1] }
                $this.Model.Crash($why, $this.Runner.ExitCode, $err, $now)
                $this.Conclude($now)
            }
            elseif ($this.StopAskedAt -gt [datetime]::MinValue -and (($now - $this.StopAskedAt).TotalSeconds -gt $this.StopGraceSeconds)) {
                $this.Runner.Kill()
                $this.Model.Cancelled('Stopped. The engine did not react in time, so it was ended. Run OfficeRescue again to finish or clean up.', $now)
                $this.Conclude($now)
            }
        }
        if ($this.Model.Version -ne $this.RenderedVersion) {
            $this.RenderedVersion = $this.Model.Version
            $this.View.Render($this.Model, $now)
        }
        if (($now - $this.ClockAt).TotalSeconds -ge 1) {
            $this.ClockAt = $now
            $this.View.Clock($this.Model, $now)
        }
        $this.View.Beat($this.Model, $now)
    }

    [void] Stop([datetime]$now) {
        if (-not $this.Running()) { return }
        if ($this.Model.CancelAsked) { return }
        $q = 'Stopping in the middle of an install can leave Office half-installed. OfficeRescue can clean that up the next time it runs. Stop now?'
        if ($this.Model.Action -eq 'Repair') { $q = 'The repair that is running now is left to finish (stopping Windows'' own repair tools half way can damage Windows). The repairs after it are skipped. Stop after this one?' }
        if (-not $this.View.Confirm('Stop OfficeRescue?', $q, 'Stop', 'Keep going')) { return }
        $this.AskStop($now)
    }

    hidden [void] AskStop([datetime]$now) {
        $this.StopAskedAt = $now
        $this.Model.AskedToStop($now)
        if ($null -ne $this.Runner) { $this.Runner.RequestStop($this.CancelFile) }
    }

    # The window is closing. $true lets it close.
    [bool] CanClose([datetime]$now) {
        if (-not $this.Running()) { return $true }
        $q = 'OfficeRescue is still working. If you close the window now it stops the work, and Office may be left half-installed. Close anyway?'
        if ($this.Model.Action -eq 'Repair') { $q = 'OfficeRescue is still repairing. If you close the window now, the repair that is running finishes in the background and the rest are skipped. Close anyway?' }
        if (-not $this.View.Confirm('Close OfficeRescue?', $q, 'Close', 'Keep going')) { return $false }
        $this.AskStop($now)
        $deadline = [datetime]::Now.AddSeconds(8)
        while ([datetime]::Now -lt $deadline -and $this.Running()) {
            $this.Tick([datetime]::Now)
            Start-Sleep -Milliseconds 150
        }
        if ($this.Running()) {
            if ($null -ne $this.Runner) { $this.Runner.Kill() }
            $this.Model.Cancelled('Stopped because the window was closed.', [datetime]::Now)
            $this.Conclude([datetime]::Now)
        }
        return $true
    }

    # Runs the repairs ticked on the result page of a check.
    [bool] LaunchFixes([string[]]$ids, [datetime]$now) {
        $o = [LaunchOptions]::new()
        if ($null -ne $this.Last) {
            $o.Apps = $this.Last.Apps
            $o.Language = $this.Last.Language
            $o.Product = $this.Last.Product
        }
        $o.Action = 'Repair'
        $o.Fix = $ids
        return $this.Launch($o, $now)
    }

    [bool] Retry([datetime]$now, [bool]$force) {
        if ($null -eq $this.Last) { return $false }
        $o = $this.Last
        if ($force) { $o.Force = $true }
        return $this.Launch($o, $now)
    }

    [void] Dispose() {
        if ($null -ne $this.Runner) {
            if ($this.Runner.Alive()) { $this.Runner.Kill() }
            $this.Runner.Dispose()
            $this.Runner = $null
        }
        $this.Ended = $true
    }
}

class BrandIcon {
    # 192 px PNG of the program icon (tools/make_icon.py builds it, the build script pastes it in)
    static [string] $Png64 = @'
iVBORw0KGgoAAAANSUhEUgAAAMAAAADACAMAAABlApw1AAAB4FBMVEUON04ORVoOTGL+W0n0+PsOK0Q89NEAAAANJDsKGjAvV2sV
VWY2ZXdDZ3gnRVsyyLHxZVFBWm0pTGIpOUsYY21Hc4Pa9/ROOkTm6u455seRRUTTU0cvuaVyR0m1xcpwhpE117uTp7CwSkVtPULG
TUPV5ecrqJkMNEfkcVzN1tsWU1xmeoh1kJmKmqUMM0cFQkonl4xSREzDytCuu8IMNEgsLDsNNUokioO0U0y21NYMNUk8boAge3g9
cYKSVlDW3eINITgLRlcecXALRlY0Mj1BboBIcH6qt74NITkMRlcign0OIjkNIjkMSFeZtboMNEk33sGCkZzMaVgPJDcMKUZzVFJ7
m6GEPkG1ZFjXcV0LM0cUGTIOIzoLR1fVeGMAAEANHzcNIDgAMzMUMj4MRlYAgIBFND6YwsIAAIAQKECjqbEAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAlq+lS
AAAAoHRSTlP+/v//////AP7///////////////////////////////////////+u////////zgz/////cP8s////F///////r63/
zf////9wb/8s0Sv/Vv///xkK//////+cDVhV/wTLnwX/mgL//wIg/wAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA
AAAAAAAAAAAAAAAAAAAAAAAAxvtyVQAAGUxJREFUeNqtXedi27iyBmgpIUGKtkQV9+44tuM4tuP0TS+bTdlNtpezp59z733/B7go
BIgyACE58yOWI5qcD9MHhehqG7374+un79+nNnUZkX7Jf3arAerahPr9Qdf931i6eXP/9rd3WtlDwW+///ppCpNkp/4J8lqVaHq+
bdq//WBWAL97uVf8Kyr7VTdEip+SlBp3JY6Sxe0fZgDwzs+9y3/DKCEoqDWk329+Gei/hOVwZ0oAQfbTwEj3DVGIpxts6hIo+yRe
le5MAeD7GdmnNNCtGQEAvFS2Xbb/IBLA/3wNsl11a/bLsttOCE1ruGU7ztsnMQDevQfHfdAfiNGvlJZA+q5soT+1vynLdnO+0w7g
D4/icAC1ndr6jlyr7ffLSzLrEUILgH/83av5rp+UuoT6xFF8gEMyUB9xv6850AHAKPGZ928nIQA/PJ3FdqlSRUQsQ8d1/kiPQBf7
ZLT/gx/A93+bzfeUlbLcgPTJwPP/vcEUEqCG8MAH4Pv3s7lOLQg4fPQHX9ySTQQagN//djn+u4DlTgug7PUisoubJxCAvz695PhT
qtAlCfeiYvP+PwAAfw+zr8LXAPL+8SwOmhHGkYmEmQAKX+QC+BrmHiHL6TM9sfI254mBFIfqSND9gFYOWPS3NoB3MP+NhyTyQ1ln
O+orwAfaDxw0Q6gxPSA46HUGxA8A3TEB/PV9G4CuL45RCUeYZtslvV7p2kNv0G7IKKhAdJyrVtuN8DSk9YoBgQIEbk8qBIDvZ/Y+
vlTgMhRXp6EHGoCnl+FfidwCgqcoVwxhtCuc8KUNgHdfgn+qSmWLLUO+FLKYIg7pHQXg6ZfgP8KYmzEmwMdGdLFVpgTwLoZ/6grl
BzRbp4Qor4kbvxgZCzCY3N2pATwN8S8zzVI6VNInszV6SA9K1HBUGkHAHGlfAPg9xH8TrkjduqKBXbDvqWFLr1fFbQCJ15PCEmCO
CIExoCkTzWrLUH5Pym4BwCTayxIMxDfSUmBSAGDfsx9otUXEIN20ySVCQvje6CYD8L/g+AcAuEUL+tI0iEzzqA4hQIO47leR7LNB
ninzJzhkDkVskwKZPqgqq3QK1x9isAzrOSkG/uEOojP9ELpqDD7YJo/k37RWWPUHBXESj2h9gZzZVWRGsbLv7xu2qYrJsqc6HwQ5
Chm8/M70tnfQH60JhCwmVW4zvV+JVAkMhCuMVU0xkPahXfQt+roNgHJIlXTw/f703nAQmW34qxqZiWCjQr6Nnvr4R3KCqK59XbcD
FNtfnMJlGbVi9N43/nXOE3KfIIAB/hKMJ8RSIV8oMwBY017lTO7T0JZBZIdl2oHXADgCAENYC88eL1cSWltVVQU7HaxcauLaOCli
BWnzDyYRbSZaOh3O3o2t8/WzgxsIra3s7m5v/7wzqSQqObYkcYKa5nymB9D1ApiyOZhmlLpbHUpbCC3P1bSyu8xRuLrRBDXJNsYC
AZ4eQBeh2fkvR8frfco9h7AhAGzPaURBTAINVFwIzcGCDDlg5UcLAgKI6pwEY1h/Y32vcyPLyrNO502VZef0hwWAEcXQAgDrRGpb
T5pIZoQ71QTte6bsxIy0HcMcPSiP3jyhQ76XZiXTnc4i/3De7ToAKG3veMSAHf5pk0WIoU0CFaT7rCEqULfY7eDofJHz/SbLzviH
znGW7XXWYQBUDGteTcImUaEwBLjFBsDpX2bQPm03R/9MsM/Zrj8dZNk6BZCuzMG065FCrTjFwAKC2wDY09QxCajoO/feSPZ1AGct
AKgirfnHn+acOA4ByL/qSbenX2X/+EmnofUs+z/x6Yip0P00AGBurjbnpEgc/XH59+hRShN3G0AVDwAdnXV0GlMf+qRGko47B2EA
cys7JgDcRpDz65eOC61i+R8cLxr8d/ZYFPh0dnaURQGgQqjMumFqAN1BvymDrSDWyn/vvGPR/UyjcedJK4C57YnGfxFAIL6jQjKD
EWU+dXUfBOBY9NGBzT/TnG8O2egPnzMb2EvTuTYSaiT0x+WfFLk0617zoe4bYGHEXQ8Ap36po1dZ/9xYdPgff8yya1eW5ueXrtzN
svtRAKQaecZduSMiP8iakhQFB6DrfgXwr6IvMfKJ8tjlvzPeyrLVK5xuMTcaBwBAoESREK8tiO5R2tpCgdt73R7Af2f8U5bNCwDX
suxjpxMHYG5i+aCgMUgAolUAr/ip27p+ohccQwA2smxTAFjNsq1xJIBl24sO4t0RUD56l240VE3oFVsAAOo+l6YGcI85tEFUHGgA
SAxQAd/uQpfnlkEE49dZJvi/Mp9lN8Yd/DKCf8rK8eIxnob/RghmC0U0slAbgJ+Z2LspcsLAuJelNYBNWtKMO2XVzj99Fh2KxU8D
kgTYzT0IwEUzLfzviAiUugjGfQVgKcuOxh3SCuAeXY/xkVcQGwQ7MlCYWEPOcqciOXKtlzWygvxP6uBKEVTrFoAyQzWAK1n2OgLA
yoUahoORYwUa2zIeqIBWY4huQg9kEXaqSpTdi7Q8sAFgCSDNeuNOMWnhv0pLNQjrxAaQNFqVmCmFhITK2C6QzECqZa0osRGMKx1A
f9zpTeL5pz0AYcgFibHhgosCEa2ALAH+S7svu2MpANHLgXGaHUoAKCu3fiLV8vL2boh/PR1fPBIZURQAcRmqtF5iH0Hz7yVoAJKF
lynZMwAMJQCcpVhWTC93wNK4Sompgme9qX2pMxcfDgDdZXcQ+3t6PfNcByBivaj6Jg6GiSk+TYlmAmCloHAmsQPkMWmTFtF65pEE
cFgD4I6CQ7hYtv5Qg17Tk9GXAwC1hytIEzQEtJ65KwEMsyw3UhYLAv2zPTcZOR8gwAUVRWI7ozYAsALteHLJI6kBWXYLBiAx/GcX
EJxuxxtNZ0J5I9qVS+zAoAHQ942ELaDy+JOddMSf/hPWADxiALCdxKbpWv0nryH+eTAAgoAbkDUAelMuMPFeghYgEVAZ7PUQZgVZ
TXcBABQCtWb6B2s15KAIwJTIEgUyFrUyAL5141RMldehU4Y2DtjQqYKMl2T0aVYnlcX+tFpZS486PjonKCqMFZANhFcO7ARi6lpK
MygGYF4DgHOwk0MftOHln0WzqDCGfQC8a6Wq7VBSkHbZ+GoArnkBUDrwA+i8wWhmNwo2D1UQDmU1L1MkAGxKAKshAGTPD+BJD5kJ
XXQkDqfR3Z9DVXkquvuqouQlmQcA7428Ob8/9iDYQHo+VzTeNIGKGn1iGEyf23wor8pTzlgeAYA99RDxSajqBgzhjCAtnyMqiBWv
SAiAlbY5NX3AhHfTrgQgCzJeUyIHAPeEh6lsPlagFBZHsBGAAPzLQEunkPdSJQF0m4KM1ZQ2AKz4T59fu/aI/VyHEBzDAJLc7jea
NjBbFOYKJPjHeaoBuMIAJAYCFodyelGWc0VbotlGeh+KxiWKCgIGgLZONCsEFjg5AC66DQDcAEgbAImcPc1zKqWmZqDpRgmI4KAX
BmBLABk7Hz1TqTs1+y6GWgACQN4AoAZhSIDrT05j3WFzDZXBaAylExEelDctkNpZ7rdeMb25vLDgQXDRVQqiDS6vaGwAVIGo1nzX
XLNE/RZgBrURFIXVDUrspkVPAdCs115Gz71TtULZfjx5eTF5/NlEsJ1KAEmu1TO8otEBCP5TLd2rw13lAjgTVUHeNKl5RZBYkUAC
oNunWk3g9PP1exfC96XL13UIE/m3mA3vXUM9cumG6lSSKVCtZLfqK5/zDl6bESSvXiWM/8Ru16FYGz79vMaYR4j9O/lVQ5A2LgYb
w/tIANDdYKNA8zJvXaIycaLB3qgOvYpIXn+w1AhFdII4cz8y/h/RRGfpFn3iy1+VNWyrEU5yPZsW+XSuPS7Ph11Z8DDdT5dk0leO
x7YVW/w3VIyILge9kSJm9XVv23w+PKUPrJnbpA+f/Hm9BrAmWjk5G1+ZTW9Kzg6ZCITsqQMdIuWBHjFBDpWq9WwEP3F5QfTVqMg1
BBoAahKvc11yhCT1k3OW5KTzuuuY/PnndU4lgyfuPcR1KrS6JNPRoXrwcMi+bhQoTZUS0dv19sYGfSwsvoeKxDcSAiJIRiHsXWBH
YTbjL2VwcfrjGiPdRmUqdG2+TobwcJirrCttBoHZMh14JJRok31DRhs3GhoF3T9HIG6M6hCAcZoFSedfIABJBOJvVmUuMTQuRPOq
XEZD9lXdBZtH2XSU5nkx4grPpjY4/21/UD96qa5Xlp7DgIVaD2/JUKzfA99dUol2yrRCKRH1DG0DaJMCIEyA/flwdd5DmyrHX8Ka
JWxal61S/yQYQmJkcw7pGr9Fcw+u81wLmFPdbP57c3M+jlZZEpiLKC0BGDmAl5bodd3NwPciCnwnNSmzwq66CaI6LLwWWroyAw2V
hxYmjEvDgXv5O+SKvNl23S1py0ZmoQ+CeDp3bu23A4jX21MD2GRuENn2DOCUpf2mVmCqRyNuAMKTH7LUKL12eQAxKrR0lz6s+u99
tqxyGBy150pz0kP7wcwsulp8/nFC/+Nw9bIq1GLE86vX7rKxyvos3Gxwd/nNNfvypaYfJFXnUCRszDhX6T2G3NOgPG9C6eNf14SX
o/dbnZ/KiHOsGzGO8FzdLR7wx+sl+LXs6nLfI4b++WpdmmmhgEdRCQA9Xlj4ZZLNQLkJoD2QZWRL5Svjj73UFwJ4JYnq0vjWZu32
ZShAuT789PGsyrj+ee3llOx3VTKhJuXlChDsWUj4XyPbGo/vf9w6/onGfNlLTmVDhbWDUL3gYFX1GEX8H1rsI1TXqdd//eWXx5RE
dkLpFJjPs1IJlczJbq6ZgecFqdMo8URoZQengt6O8DxuXjp/9gsf+yWZVg+H8l6J0ZRi0+BGqbogMsTrj50crqFcFyPSz+OA58jF
o250/H1ATHhUPazrk3SoN6l56mwNvbqrmOxYcGlZDLOPxECwKRzkXVajn5lAP3r74Vt1tUsT1m+WeFpGc2gjArNSP0/A5SZav9vs
GazV6uCwTjj34m49tvgsZnE9m+se+drJe7JjlYkwRw2MAbhldCd8ALy9stNaoYuHuV6O5aOR+F21hzQA4ZNCet6Ofq9uWdV+DIks
7Ru9P9TNc7A17m3Yr5zKxlCRmwXlV7lZ2msASHCNWXkW0KFai5hH4Ko71Oa7RYcub9Mgq1tcIeytik1H0G3ZVaVmB469ExJl0/UR
CsoADM0mb251pljPDVWBRXR4egDhHfjdjUUfgE/WslXevjrU2+xqbtHoiQT63WslCfCfaPeBAOjbSxtX1HvinZUrLR+cG11qPtEB
LRjzC2DlFA/svtBDogEgI+nkwa1qA207V6Nh614dOraiSF7oEx2rugTiBACYAK0gzd+arkTk7syAEXSImXYkOVKLF3kmkQMAAgJg
60gdDSK6O8pV1zf+VKnukdcIOuvm/oXEmCu7BQJAKLCsfQ0A4LHi+AN0Ao6U5RO6FvEe43f6kgMAwNpcnAblJAZAxEmNqPspMDnd
dwBsGj3eJDqGNRokAFix2HGjtrL79zB2/X6IeqKBoUJ6NvccSIVQcDXmqa5BpLB6u1pWSCdAgH2w3l3v5ZuACA7E9lrstqmHEkBC
ogxgbptrUEJA7R9pzekEOPijOaFFO6uljmwhM+5saNvwEmOi4NDJ5QZBC6hNuChyCAA3CW0hV+icImLv6Q+EghHddls1EwV6Oop5
G0XXH3KwgU5DJsyTQxLhg/B028f96cSID+lEAij0uSZkAUBsqdnIj2ANwYlcIxCczAgAEVgEi6PuqXx2PRus5dM8GW1yl7o08iKo
BeDw/3CUh7zQZUSw2EslM/cqBeA5CKAZAx8CXxD7SgeQNJEYOt7Lf5Ym5Ij2eunE2M9DAej5dNYAoDuHNNgggm2PAJJcs2lcjHo6
gH7koZp0/cfRXph/DoFP2R825QDm0zT0728sGoKDotmOwz/JXSMmrwsdgDqJpq/2SmPfKX12e+UJSR02Hp9qiybqcoDm41sOdHS6
AmwHMgGYaag0gQS2AXXiYXMCi7V/utszM6IDkrpBdWHh1wtVEPBygIy2AOvZowshTQS7E8cFGYVAmxtVotCOkLGOrzDt+KBMqxUA
wPWXCsAq3wzkWR1nI1hrBEA8gcxqL6GpTyQrNU04A/lnACaqomEb4sYdP4KXK6YH4F1ETxInFArPHMiECIja+bPeRxD/DMCpKgj4
lkR/CkVlcE/f2MoBWIHLBpBoHdMZzm3pyk2s58gYPgPAmioI+KZQP52VqrvCt7WGC5mEraeW/Oc0l8OzHPpSm8E53Zxxb84D4EeV
Tz9i23IDtK76Q2sIBbtBthHnRY8vj497C4DhjT4tsn6Wj3/W5nys8ukh2xjdhmBZ86Ag//lXD4FMQqxGKv2nXejnzujqRrfibtHt
DL7GmgBwTWXTYQBMFdnexioIYNRkEo4RD2zn32TSvsMoSY9OjHjbIhTALyqfxuCyPoM+sjWFVViBCEm8AJzTGhu2B66ViKNo6D72
wDrShYXPaoqYbydroS1oiqXunzjhgCl/0eJGg6fwiS+7oaqcWrFcv7jEdyS20OKoxFY3NHdVRwEoXvfy2eOA/JsqKIHrMpdYFef0
hPnfUuu7ZQmff1W4SahUoHYJRNHpcgDAwqRurOTBOCb4P272bEiNUQCC9eQUAKDGV7WzEnRDeImHsUGLBh1sqA0Pvvir1QR4NgAY
PlZ/J+BIX7IVQqlncbTuRJtNuG0BjBkEACBwWjHQ+LIWVC97AXyuV5lutah/L5p/HwA1tVSWNt9FLwmAYvTPnV0fgoXH/7m4QDgo
gLONEsUmEFyF9EkIBaCeWiplPdZ05wAAtt51J8srPgQ0nuEQgL2tHorivyichkreq1ds6UeN953D6jF0jJdlOcA2VYVgBSEvgMXz
I9ycadOmOnZDiBQOAJ+WmN/IVQu6ECqvHtETIzxOdHF9g6gzbXKY/1xG4UYCzvKJaYOYsROtEULl8Uc+ABr7YnKwXp6RGFMCxeir
cBCYAoB7flpzviA7JacLQ4ABPHmzQcwpHTN4PRzVa4bthoRmvFMC4OkddjYjGCeYXkx+djTpXukcPbG4fnxkrS6xO0CexnRSl2H5
jADaT4yiYljeXbEkoANYPKDcE7k/EGMc6z9nBdBk07GnXv2zmuggKIC6Gbm4d3C2tTEizv2SqfgPqxC220PaDMgUB3d1KYi1n7e3
d3dXaJl4fHB2dr71aePIrI2m5p/krQ9XIbmpbApHAqRIYg4fK8UhPhW7B/G7s4TE8l+MXoNHx9AzXwMAgEcWPRIjhjLGGbO+YREr
gFEBPfaFDqDpIuLAY4lvTxRuP+LXUX4VqnJ/FlEHYXDJFAWwP1sUM45DbKYfwaS1NAyp3ulvd00Kz3TASMQC31FDz+jJ0yjuGOUE
OfsBE+fUB2LnV86aybyAMh+iYphYkdU01YUErAc32vSWnv0dRT7Vx+Z+tZi98Dnkeuwa3pwVsEeu2eD3F3r6Ooo7fDzBX4haMv7E
NQr40EJOH+j597GvYpiaUwhzMgv5vAYl+v6B/dDrkIi+8gBeBuxXLGtbmjVrWkzNP6DGzyiA26FX41nvMDHPOYnRdj1/h4usaP7z
Xs8JBW8pgAfx7/aTNoQDMqUDn4DDXjxMZtMfbSO687wT9hqXm7E1mTvEzZDkJHFOUTDVBl774G9gaY3EwifjF/w9NLejXwfoDHYD
oACiWozJ5rLoclqIvDrgt/YDeMsBPIgtCQpHBgl2JTCly8llK1FWYdI41HRe7slDuQbxl0ntz1yURTh8u7ryGa9cy0G0UNb2gGf1
27DuxL1QBk95flfN8KvcN9MCRjAlgSRvdXYf5AvV9mNfgoGnCAVJAuaZhEzrPoMCEADuBF4wYb5Mwj7yKnDwQ3JJah+iD81LBfcD
r0MCDhfRt35rB2FpuQM9BaW1Prkk+0IANYAHca83Aw+nb+I7eVV4S0VbIkUYgBUac48Lal6seTvuHVeAHWunhJBXxOc/3QGXPSCS
tw5/YRzQqcUADcDJzdhpjqDdev2/6hq6yEZ25pDYA1/0AIf64t/my2WjyoKEpUiXTPidSFxopy0w/onLd+6zYP31vt/Gz5RFI3Bb
hHmgbVLwnRmsCA4MvKrE3Bcs/xa5TkJVukUrDNmk1cOYVxRq4FUymPvv/S/gDdEn+7FvhaxPQNfKCz2Bky4WSkC9cTjOcTYe9AR6
yfgPNyPfy+lGYw1M/upV7jeIHPI507KPX5zAr3l/cHPGDpFR7Jmq1Trp5Z65MxX/BoA4BBhK6pJwXpFgx3mqbs/U3Q6DfxNAyA5m
T6vFkv+a33oXWKFy/an5f2bwbwG4evJbTItryrqgKLxcNtVWHnmzf5n82wAi4kE9uddyDiKJPTvadvqkF3TPb21+HQBX79z0vWR1
AJyY2AMcqC8KQVVEDiDxC+PFh6vtAK7+G67yi6JwXZHufhIdDZBBklejJNBezfXmr2f4T67GAKDeCLJlAoVjS23CnbpegS9Dz04g
XkEAVI/2I1YjT93VtY9MnIr9DzCnHgAwBOS8nq2VZ0ghgq366dgPAKCpxW0/hkHBFaq9PQpUEIatREWutyd+LgMAmDH4MIh3z8E+
U3dGoATUfEhRtCvTsxD3rQC4Ln17e//mzWBWZPhMYk2lh6xavdUBwPnixbO3f/nQyt7/A73psYyNJ0rFAAAAAElFTkSuQmCC
'@

    static [byte[]] Png() {
        return [Convert]::FromBase64String(([BrandIcon]::Png64 -replace '\s', ''))
    }

    # An .ico file that holds the PNG as its only picture (Windows Vista and newer read this).
    static [byte[]] Ico() {
        $png = [BrandIcon]::Png()
        $w = ([int]$png[16] * 16777216) + ([int]$png[17] * 65536) + ([int]$png[18] * 256) + [int]$png[19]
        $h = ([int]$png[20] * 16777216) + ([int]$png[21] * 65536) + ([int]$png[22] * 256) + [int]$png[23]
        $dw = 0
        $dh = 0
        if ($w -lt 256) { $dw = $w }
        if ($h -lt 256) { $dh = $h }
        $ms = New-Object System.IO.MemoryStream
        $bw = New-Object System.IO.BinaryWriter($ms)
        $bw.Write([uint16]0)
        $bw.Write([uint16]1)
        $bw.Write([uint16]1)
        $bw.Write([byte]$dw)
        $bw.Write([byte]$dh)
        $bw.Write([byte]0)
        $bw.Write([byte]0)
        $bw.Write([uint16]1)
        $bw.Write([uint16]32)
        $bw.Write([uint32]$png.Length)
        $bw.Write([uint32]22)
        $bw.Write($png)
        $bw.Flush()
        return $ms.ToArray()
    }
}

# All markup of the window. Colours are written out (no theme), only standard WPF controls are used.
class GuiXaml {
    static [string[]] Names() {
        return [string[]]@(
            'Logo', 'Tagline', 'AdminBadge', 'AdminText', 'VersionText',
            'HomePage', 'AdminWarn', 'AdminWarnText', 'ElevateBtn', 'ResumeBar', 'ResumeText', 'ResumeBtn', 'ResumeHide',
            'ActAuto', 'ActDiagnose', 'ActClean', 'ActInstall', 'ActVerify',
            'InstallCard', 'InstallHead', 'ProductRow', 'ProductBox', 'ProductNote', 'AppsEss', 'AppsAll', 'AppsNone', 'AppsPanel',
            'ExtrasRow', 'AddVisio', 'AddProject', 'LangRow', 'LangBox', 'ArchBox',
            'OptionsCard', 'MoreOptions', 'OptPreview', 'OptKeep', 'OptDeep', 'OptNoRestore', 'OptNoEscalate', 'OptSilent',
            'TemplatePanel', 'TemplateBox', 'TemplateBrowse',
            'HomeSummary', 'HomeStatus', 'ToolsBtn', 'DemoBtn', 'StartBtn',
            'RunPage', 'RightScroll', 'Banner', 'BannerTitle', 'BannerSub', 'LiveHead', 'LiveDetail', 'BeatLine',
            'StepsPanel', 'PlanCard', 'PlanText', 'ChoiceCard', 'ChoiceText',
            'TileElapsed', 'TileData', 'TileSpeed', 'TileSign',
            'NowText', 'NowBar', 'HintText', 'FixCard', 'FixHead', 'FixIntro', 'FixList', 'FixNote', 'FixBtn',
            'CausesPanel', 'FindingsPanel', 'LogExpander', 'LogBox',
            'StopBtn', 'ReportBtn', 'FolderBtn', 'CopyBtn', 'RestartBtn', 'AgainBtn', 'ForceBtn', 'NextBtn', 'BackBtn'
        )
    }

    static [string] Window() {
        return @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="OfficeRescue" Width="1020" Height="720" MinWidth="860" MinHeight="540"
        WindowStartupLocation="CenterScreen" Background="#F3F6F9"
        FontFamily="Segoe UI" FontSize="13" UseLayoutRounding="True" SnapsToDevicePixels="True">
  <Window.Resources>
    <SolidColorBrush x:Key="Ink" Color="#17212B"/>
    <SolidColorBrush x:Key="Muted" Color="#5B6B7B"/>
    <SolidColorBrush x:Key="Line" Color="#DCE3EA"/>
    <SolidColorBrush x:Key="Teal" Color="#0B7A78"/>
    <SolidColorBrush x:Key="Navy" Color="#0A1A30"/>
    <Style x:Key="Card" TargetType="Border">
      <Setter Property="Background" Value="White"/>
      <Setter Property="BorderBrush" Value="{StaticResource Line}"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="CornerRadius" Value="10"/>
      <Setter Property="Padding" Value="16"/>
    </Style>
    <Style x:Key="H2" TargetType="TextBlock">
      <Setter Property="FontSize" Value="15"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Foreground" Value="{StaticResource Ink}"/>
      <Setter Property="Margin" Value="0,0,0,10"/>
    </Style>
    <Style x:Key="Small" TargetType="TextBlock">
      <Setter Property="FontSize" Value="12"/>
      <Setter Property="Foreground" Value="{StaticResource Muted}"/>
      <Setter Property="TextWrapping" Value="Wrap"/>
    </Style>
    <Style x:Key="BtnBase" TargetType="Button">
      <Setter Property="Foreground" Value="White"/>
      <Setter Property="Background" Value="{StaticResource Teal}"/>
      <Setter Property="BorderBrush" Value="Transparent"/>
      <Setter Property="BorderThickness" Value="1"/>
      <Setter Property="FontSize" Value="13"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Padding" Value="16,8"/>
      <Setter Property="Margin" Value="6,2,0,2"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="Bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="8" Padding="{TemplateBinding Padding}">
              <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="Bd" Property="Opacity" Value="0.88"/>
              </Trigger>
              <Trigger Property="IsPressed" Value="True">
                <Setter TargetName="Bd" Property="Opacity" Value="0.72"/>
              </Trigger>
              <Trigger Property="IsEnabled" Value="False">
                <Setter TargetName="Bd" Property="Opacity" Value="0.4"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="BtnPrimary" TargetType="Button" BasedOn="{StaticResource BtnBase}"/>
    <Style x:Key="BtnGhost" TargetType="Button" BasedOn="{StaticResource BtnBase}">
      <Setter Property="Foreground" Value="{StaticResource Ink}"/>
      <Setter Property="Background" Value="White"/>
      <Setter Property="BorderBrush" Value="#C5D0DA"/>
    </Style>
    <Style x:Key="BtnDanger" TargetType="Button" BasedOn="{StaticResource BtnBase}">
      <Setter Property="Background" Value="#C73E31"/>
    </Style>
    <Style x:Key="BtnLink" TargetType="Button">
      <Setter Property="Foreground" Value="{StaticResource Teal}"/>
      <Setter Property="FontSize" Value="12"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Margin" Value="10,0,0,0"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <TextBlock x:Name="Tx" Text="{TemplateBinding Content}" Foreground="{TemplateBinding Foreground}"/>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="Tx" Property="TextDecorations" Value="Underline"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <Style x:Key="Choice" TargetType="RadioButton">
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="RadioButton">
            <Border x:Name="Bd" BorderBrush="{StaticResource Line}" BorderThickness="1" CornerRadius="8" Padding="12,10" Background="White" Margin="0,0,0,8">
              <Grid>
                <Grid.ColumnDefinitions>
                  <ColumnDefinition Width="Auto"/>
                  <ColumnDefinition Width="*"/>
                </Grid.ColumnDefinitions>
                <Ellipse x:Name="Dot" Width="16" Height="16" Stroke="#8FA1B3" StrokeThickness="2" Fill="White" VerticalAlignment="Top" Margin="0,2,10,0"/>
                <ContentPresenter Grid.Column="1"/>
              </Grid>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsMouseOver" Value="True">
                <Setter TargetName="Bd" Property="BorderBrush" Value="#0B7A78"/>
              </Trigger>
              <Trigger Property="IsChecked" Value="True">
                <Setter TargetName="Bd" Property="BorderBrush" Value="#0B7A78"/>
                <Setter TargetName="Bd" Property="Background" Value="#EAF6F5"/>
                <Setter TargetName="Dot" Property="Stroke" Value="#0B7A78"/>
                <Setter TargetName="Dot" Property="Fill" Value="#0B7A78"/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
  </Window.Resources>

  <Grid Background="#F3F6F9">
    <Grid.RowDefinitions>
      <RowDefinition Height="Auto"/>
      <RowDefinition Height="*"/>
    </Grid.RowDefinitions>

    <Border Grid.Row="0" Background="{StaticResource Navy}" Padding="20,12">
      <Grid>
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="Auto"/>
          <ColumnDefinition Width="*"/>
          <ColumnDefinition Width="Auto"/>
        </Grid.ColumnDefinitions>
        <Image x:Name="Logo" Width="48" Height="48" Margin="0,0,14,0" RenderOptions.BitmapScalingMode="HighQuality"/>
        <StackPanel Grid.Column="1" VerticalAlignment="Center">
          <TextBlock Text="OfficeRescue" FontSize="22" FontWeight="Bold" Foreground="White"/>
          <TextBlock x:Name="Tagline" Text="Diagnose, clean and install Microsoft Office the official way" FontSize="12" Foreground="#A9C4D6"/>
        </StackPanel>
        <StackPanel Grid.Column="2" Orientation="Horizontal" VerticalAlignment="Center">
          <Border x:Name="AdminBadge" CornerRadius="10" Padding="10,3" Background="#1F6F5C" Margin="0,0,10,0">
            <TextBlock x:Name="AdminText" Text="Administrator" Foreground="White" FontSize="12" FontWeight="SemiBold"/>
          </Border>
          <TextBlock x:Name="VersionText" Foreground="#7FA3BC" FontSize="12" VerticalAlignment="Center"/>
        </StackPanel>
      </Grid>
    </Border>

    <Grid x:Name="HomePage" Grid.Row="1">
      <Grid.RowDefinitions>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="*"/>
        <RowDefinition Height="Auto"/>
      </Grid.RowDefinitions>

      <StackPanel Grid.Row="0">
        <Border x:Name="AdminWarn" Visibility="Collapsed" Background="#FFF4DB" BorderBrush="#E7C36A" BorderThickness="0,0,0,1" Padding="20,8">
          <Grid>
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="*"/>
              <ColumnDefinition Width="Auto"/>
            </Grid.ColumnDefinitions>
            <TextBlock x:Name="AdminWarnText" TextWrapping="Wrap" VerticalAlignment="Center" Foreground="#6B4A00"/>
            <Button x:Name="ElevateBtn" Grid.Column="1" Content="Restart as administrator" Style="{StaticResource BtnGhost}"/>
          </Grid>
        </Border>
        <Border x:Name="ResumeBar" Visibility="Collapsed" Background="#E6F4EA" BorderBrush="#9BCBA6" BorderThickness="0,0,0,1" Padding="20,8">
          <Grid>
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width="*"/>
              <ColumnDefinition Width="Auto"/>
              <ColumnDefinition Width="Auto"/>
            </Grid.ColumnDefinitions>
            <TextBlock x:Name="ResumeText" TextWrapping="Wrap" VerticalAlignment="Center" Foreground="#17462A" FontWeight="SemiBold"/>
            <Button x:Name="ResumeBtn" Grid.Column="1" Content="Continue" Style="{StaticResource BtnPrimary}"/>
            <Button x:Name="ResumeHide" Grid.Column="2" Content="Not now" Style="{StaticResource BtnGhost}"/>
          </Grid>
        </Border>
      </StackPanel>

      <ScrollViewer Grid.Row="1" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled">
        <Grid Margin="20,16,20,8">
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="*" MinWidth="300"/>
            <ColumnDefinition Width="16"/>
            <ColumnDefinition Width="1.2*" MinWidth="360"/>
          </Grid.ColumnDefinitions>

          <Border Grid.Column="0" Style="{StaticResource Card}" VerticalAlignment="Top">
            <StackPanel>
              <TextBlock Text="What do you want to do?" Style="{StaticResource H2}"/>
              <RadioButton x:Name="ActDiagnose" GroupName="act" IsChecked="True" Style="{StaticResource Choice}">
                <StackPanel>
                  <TextBlock Text="Step 1: Check and fix this PC" FontWeight="SemiBold"/>
                  <TextBlock Text="Start here. Finds what can stop Office from installing or working, and fixes it for you. Nothing is changed until you say yes." Style="{StaticResource Small}"/>
                </StackPanel>
              </RadioButton>
              <RadioButton x:Name="ActAuto" GroupName="act" Style="{StaticResource Choice}">
                <StackPanel>
                  <TextBlock Text="Step 2: Fix Office for me" FontWeight="SemiBold"/>
                  <TextBlock Text="Removes a broken Office, installs it fresh and checks the result. Small Windows problems are fixed on the way." Style="{StaticResource Small}"/>
                </StackPanel>
              </RadioButton>
              <RadioButton x:Name="ActVerify" GroupName="act" Style="{StaticResource Choice}">
                <StackPanel>
                  <TextBlock Text="Check and repair my Office" FontWeight="SemiBold"/>
                  <TextBlock Text="For an Office that is installed but crashes or will not open: checks the apps and offers Microsoft's own repair." Style="{StaticResource Small}"/>
                </StackPanel>
              </RadioButton>
              <RadioButton x:Name="ActInstall" GroupName="act" Style="{StaticResource Choice}">
                <StackPanel>
                  <TextBlock Text="Install Office" FontWeight="SemiBold"/>
                  <TextBlock Text="Downloads and installs the apps you choose. Nothing is removed first." Style="{StaticResource Small}"/>
                </StackPanel>
              </RadioButton>
              <RadioButton x:Name="ActClean" GroupName="act" Style="{StaticResource Choice}">
                <StackPanel>
                  <TextBlock Text="Remove Office" FontWeight="SemiBold"/>
                  <TextBlock Text="Removes Office and its leftovers the official way. Nothing is installed." Style="{StaticResource Small}"/>
                </StackPanel>
              </RadioButton>
            </StackPanel>
          </Border>

          <StackPanel Grid.Column="2">
            <Border x:Name="InstallCard" Style="{StaticResource Card}" Margin="0,0,0,12">
              <StackPanel>
                <TextBlock x:Name="InstallHead" Text="What to install" Style="{StaticResource H2}"/>
                <StackPanel x:Name="ProductRow">
                  <TextBlock Text="Product" Style="{StaticResource Small}" Margin="0,0,0,3"/>
                  <ComboBox x:Name="ProductBox" Padding="8,6"/>
                  <TextBlock x:Name="ProductNote" Style="{StaticResource Small}" Margin="0,3,0,12"/>
                </StackPanel>
                <Grid Margin="0,0,0,4">
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="*"/>
                    <ColumnDefinition Width="Auto"/>
                  </Grid.ColumnDefinitions>
                  <TextBlock Text="Apps" Style="{StaticResource Small}" VerticalAlignment="Center"/>
                  <StackPanel Grid.Column="1" Orientation="Horizontal">
                    <Button x:Name="AppsEss" Content="Word, Excel, PowerPoint" Style="{StaticResource BtnLink}"/>
                    <Button x:Name="AppsAll" Content="All" Style="{StaticResource BtnLink}"/>
                    <Button x:Name="AppsNone" Content="None" Style="{StaticResource BtnLink}"/>
                  </StackPanel>
                </Grid>
                <WrapPanel x:Name="AppsPanel"/>
                <StackPanel x:Name="ExtrasRow">
                  <TextBlock Text="Extra products (they need their own licence)" Style="{StaticResource Small}" Margin="0,10,0,3"/>
                  <WrapPanel>
                    <CheckBox x:Name="AddVisio" Content="Visio" Margin="0,2,18,2"/>
                    <CheckBox x:Name="AddProject" Content="Project" Margin="0,2,18,2"/>
                  </WrapPanel>
                </StackPanel>
                <StackPanel x:Name="LangRow">
                  <Grid Margin="0,12,0,0">
                    <Grid.ColumnDefinitions>
                      <ColumnDefinition Width="*"/>
                      <ColumnDefinition Width="12"/>
                      <ColumnDefinition Width="*"/>
                    </Grid.ColumnDefinitions>
                    <StackPanel>
                      <TextBlock Text="Language" Style="{StaticResource Small}" Margin="0,0,0,3"/>
                      <ComboBox x:Name="LangBox" IsEditable="True" Padding="8,6"/>
                    </StackPanel>
                    <StackPanel Grid.Column="2">
                      <TextBlock Text="Version" Style="{StaticResource Small}" Margin="0,0,0,3"/>
                      <ComboBox x:Name="ArchBox" Padding="8,6"/>
                    </StackPanel>
                  </Grid>
                  <TextBlock Text="Most people keep Same as Windows. For another language, pick it or type its code, such as fr-fr." Style="{StaticResource Small}" Margin="0,4,0,0" TextWrapping="Wrap"/>
                </StackPanel>
              </StackPanel>
            </Border>

            <Border x:Name="OptionsCard" Style="{StaticResource Card}">
              <Expander x:Name="MoreOptions" Header="More options" FontWeight="SemiBold" IsExpanded="False">
                <StackPanel Margin="0,10,0,0" TextElement.FontWeight="Normal">
                  <CheckBox x:Name="OptPreview" Content="Preview only: show what would happen, change nothing" Margin="0,0,0,6"/>
                  <CheckBox x:Name="OptKeep" Content="Keep the downloaded Office files (to install on a second PC)" Margin="0,0,0,6"/>
                  <CheckBox x:Name="OptDeep" Content="Deeper checks (slower: 90 days of events and a check of every Windows system file, often 10 minutes or more)" Margin="0,0,0,6"/>
                  <CheckBox x:Name="OptNoRestore" Content="Do not create a Windows restore point before Office is removed" Margin="0,0,0,6"/>
                  <CheckBox x:Name="OptNoEscalate" Content="Do not remove stubborn leftovers by hand (official removal only)" Margin="0,0,0,6"/>
                  <CheckBox x:Name="OptSilent" Content="Hide Microsoft's own setup window while installing" Margin="0,0,0,6"/>
                  <StackPanel x:Name="TemplatePanel" Margin="0,4,0,0">
                    <TextBlock Text="An Excel file this PC must open (optional): OfficeRescue makes sure the Office it installs can use the file's formulas, and stops before changing anything if it cannot" Style="{StaticResource Small}" Margin="0,0,0,3" TextWrapping="Wrap"/>
                    <Grid>
                      <Grid.ColumnDefinitions>
                        <ColumnDefinition Width="*"/>
                        <ColumnDefinition Width="Auto"/>
                      </Grid.ColumnDefinitions>
                      <TextBox x:Name="TemplateBox" Padding="6,5" VerticalContentAlignment="Center"/>
                      <Button x:Name="TemplateBrowse" Grid.Column="1" Content="Browse" Style="{StaticResource BtnGhost}" Padding="14,5"/>
                    </Grid>
                  </StackPanel>
                </StackPanel>
              </Expander>
            </Border>
          </StackPanel>
        </Grid>
      </ScrollViewer>

      <Border Grid.Row="2" Background="White" BorderBrush="{StaticResource Line}" BorderThickness="0,1,0,0" Padding="20,12">
        <Grid>
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="*"/>
            <ColumnDefinition Width="Auto"/>
          </Grid.ColumnDefinitions>
          <StackPanel VerticalAlignment="Center" Margin="0,0,16,0">
            <TextBlock x:Name="HomeSummary" TextWrapping="Wrap" Foreground="{StaticResource Ink}"/>
            <TextBlock x:Name="HomeStatus" Style="{StaticResource Small}" Margin="0,2,0,0"/>
          </StackPanel>
          <StackPanel Grid.Column="1" Orientation="Horizontal" VerticalAlignment="Center">
            <Button x:Name="ToolsBtn" Content="Tools" Style="{StaticResource BtnGhost}"/>
            <Button x:Name="DemoBtn" Content="Demo" Style="{StaticResource BtnGhost}"/>
            <Button x:Name="StartBtn" Content="Start" Style="{StaticResource BtnPrimary}" Padding="30,10" FontSize="15"/>
          </StackPanel>
        </Grid>
      </Border>
    </Grid>

    <Grid x:Name="RunPage" Grid.Row="1" Visibility="Collapsed">
      <Grid.RowDefinitions>
        <RowDefinition Height="Auto"/>
        <RowDefinition Height="*"/>
        <RowDefinition Height="Auto"/>
      </Grid.RowDefinitions>

      <Border x:Name="Banner" Grid.Row="0" Background="#E8F1FA" Padding="20,14">
        <Grid>
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width="*"/>
            <ColumnDefinition Width="Auto"/>
          </Grid.ColumnDefinitions>
          <StackPanel VerticalAlignment="Center" Margin="0,0,16,0">
            <TextBlock x:Name="BannerTitle" FontSize="20" FontWeight="Bold" Foreground="{StaticResource Ink}" TextWrapping="Wrap"/>
            <TextBlock x:Name="BannerSub" Margin="0,3,0,0" Foreground="{StaticResource Muted}" TextWrapping="Wrap"/>
          </StackPanel>
          <StackPanel Grid.Column="1" Orientation="Horizontal" VerticalAlignment="Center">
            <StackPanel Margin="0,0,14,0" VerticalAlignment="Center" MaxWidth="300">
              <TextBlock x:Name="LiveHead" FontSize="18" FontWeight="Bold" HorizontalAlignment="Right"/>
              <TextBlock x:Name="LiveDetail" FontSize="12" Foreground="{StaticResource Muted}" TextWrapping="Wrap" TextAlignment="Right"/>
            </StackPanel>
            <Canvas Width="200" Height="56" VerticalAlignment="Center" ClipToBounds="True">
              <Polyline x:Name="BeatLine" StrokeThickness="2.6" StrokeLineJoin="Round" StrokeStartLineCap="Round" StrokeEndLineCap="Round"/>
            </Canvas>
          </StackPanel>
        </Grid>
      </Border>

      <Grid Grid.Row="1" Margin="20,16,20,8">
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="270"/>
          <ColumnDefinition Width="16"/>
          <ColumnDefinition Width="*"/>
        </Grid.ColumnDefinitions>

        <ScrollViewer Grid.Column="0" VerticalScrollBarVisibility="Auto">
          <StackPanel>
            <Border Style="{StaticResource Card}" Margin="0,0,0,12">
              <StackPanel>
                <TextBlock Text="Steps" Style="{StaticResource H2}"/>
                <StackPanel x:Name="StepsPanel"/>
              </StackPanel>
            </Border>
            <Border x:Name="PlanCard" Style="{StaticResource Card}" Visibility="Collapsed">
              <StackPanel>
                <TextBlock Text="This run" Style="{StaticResource H2}"/>
                <TextBlock x:Name="PlanText" Style="{StaticResource Small}"/>
              </StackPanel>
            </Border>
            <Border x:Name="ChoiceCard" Style="{StaticResource Card}" Visibility="Collapsed" Margin="0,12,0,0">
              <StackPanel>
                <TextBlock Text="Your options" Style="{StaticResource H2}"/>
                <TextBlock x:Name="ChoiceText" Style="{StaticResource Small}"/>
              </StackPanel>
            </Border>
          </StackPanel>
        </ScrollViewer>

        <ScrollViewer x:Name="RightScroll" Grid.Column="2" VerticalScrollBarVisibility="Auto">
          <StackPanel>
            <Grid Margin="0,0,0,12">
              <Grid.ColumnDefinitions>
                <ColumnDefinition Width="*"/>
                <ColumnDefinition Width="*"/>
                <ColumnDefinition Width="*"/>
                <ColumnDefinition Width="*"/>
              </Grid.ColumnDefinitions>
              <Border Grid.Column="0" Style="{StaticResource Card}" Padding="14,10" Margin="0,0,8,0">
                <StackPanel>
                  <TextBlock Text="Time so far" Style="{StaticResource Small}"/>
                  <TextBlock x:Name="TileElapsed" FontSize="19" FontWeight="SemiBold" Text="0s"/>
                </StackPanel>
              </Border>
              <Border Grid.Column="1" Style="{StaticResource Card}" Padding="14,10" Margin="0,0,8,0">
                <StackPanel>
                  <TextBlock Text="Data written" Style="{StaticResource Small}"/>
                  <TextBlock x:Name="TileData" FontSize="19" FontWeight="SemiBold" Text="-"/>
                </StackPanel>
              </Border>
              <Border Grid.Column="2" Style="{StaticResource Card}" Padding="14,10" Margin="0,0,8,0">
                <StackPanel>
                  <TextBlock Text="Speed" Style="{StaticResource Small}"/>
                  <TextBlock x:Name="TileSpeed" FontSize="19" FontWeight="SemiBold" Text="-"/>
                </StackPanel>
              </Border>
              <Border Grid.Column="3" Style="{StaticResource Card}" Padding="14,10">
                <StackPanel>
                  <TextBlock Text="Last sign of life" Style="{StaticResource Small}"/>
                  <TextBlock x:Name="TileSign" FontSize="19" FontWeight="SemiBold" Text="-"/>
                </StackPanel>
              </Border>
            </Grid>

            <Border Style="{StaticResource Card}" Margin="0,0,0,12">
              <StackPanel>
                <TextBlock x:Name="NowText" FontWeight="SemiBold" TextWrapping="Wrap"/>
                <ProgressBar x:Name="NowBar" Height="8" Margin="0,8,0,8" Minimum="0" Maximum="100" Foreground="#0B7A78"/>
                <TextBlock x:Name="HintText" Style="{StaticResource Small}"/>
              </StackPanel>
            </Border>

            <Border x:Name="FixCard" Style="{StaticResource Card}" Margin="0,0,0,12" Visibility="Collapsed" BorderBrush="#0B7A78" BorderThickness="2">
              <StackPanel>
                <TextBlock x:Name="FixHead" Text="OfficeRescue can fix these for you" Style="{StaticResource H2}"/>
                <TextBlock x:Name="FixIntro" Style="{StaticResource Small}" TextWrapping="Wrap" Margin="0,0,0,10"/>
                <StackPanel x:Name="FixList"/>
                <TextBlock x:Name="FixNote" Style="{StaticResource Small}" TextWrapping="Wrap" Margin="0,4,0,10"/>
                <Button x:Name="FixBtn" Content="Fix the ticked problems" Style="{StaticResource BtnPrimary}" HorizontalAlignment="Left" Padding="22,9"/>
              </StackPanel>
            </Border>

            <StackPanel x:Name="CausesPanel"/>
            <StackPanel x:Name="FindingsPanel"/>

            <Border Style="{StaticResource Card}">
              <Expander x:Name="LogExpander" Header="Details: what the engine is doing" FontWeight="SemiBold">
                <TextBox x:Name="LogBox" IsReadOnly="True" FontFamily="Consolas" FontSize="12" FontWeight="Normal" Height="240" Margin="0,8,0,0" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" TextWrapping="NoWrap"/>
              </Expander>
            </Border>
          </StackPanel>
        </ScrollViewer>
      </Grid>

      <Border Grid.Row="2" Background="White" BorderBrush="{StaticResource Line}" BorderThickness="0,1,0,0" Padding="20,8,14,8">
        <WrapPanel HorizontalAlignment="Right">
          <Button x:Name="StopBtn" Content="Stop" Style="{StaticResource BtnDanger}"/>
          <Button x:Name="ReportBtn" Content="Open report" Style="{StaticResource BtnGhost}"/>
          <Button x:Name="FolderBtn" Content="Reports folder" Style="{StaticResource BtnGhost}"/>
          <Button x:Name="CopyBtn" Content="Copy summary" Style="{StaticResource BtnGhost}"/>
          <Button x:Name="RestartBtn" Content="Restart Windows now" Style="{StaticResource BtnDanger}"/>
          <Button x:Name="AgainBtn" Content="Try again" Style="{StaticResource BtnGhost}"/>
          <Button x:Name="ForceBtn" Content="Try anyway" Style="{StaticResource BtnGhost}"/>
          <Button x:Name="NextBtn" Content="Next: Fix Office for me" Style="{StaticResource BtnPrimary}"/>
          <Button x:Name="BackBtn" Content="Back to start" Style="{StaticResource BtnPrimary}"/>
        </WrapPanel>
      </Border>
    </Grid>
  </Grid>
</Window>
'@
    }

    # Small pieces that are built per row. They carry no text; the window fills the text in from code,
    # so a "{" or "<" inside a message can never be taken for markup.
    static [string] Ns() { return 'xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"' }

    static [string] StepRow([string]$state) {
        $ns = [GuiXaml]::Ns()
        $icon = ''
        $weight = 'Normal'
        if ($state -eq 'start') { $weight = 'SemiBold' }
        switch ($state) {
            'ok' { $icon = '<Ellipse Fill="#1E8E4E"/><Path Data="M6,11.5 L9.6,15 L16.2,7.6" Stroke="White" StrokeThickness="2.4" StrokeStartLineCap="Round" StrokeEndLineCap="Round" StrokeLineJoin="Round"/>' }
            'warn' { $icon = '<Ellipse Fill="#D98A00"/><Path Data="M11,6 L11,12.5" Stroke="White" StrokeThickness="2.4" StrokeStartLineCap="Round" StrokeEndLineCap="Round"/><Ellipse Width="2.8" Height="2.8" Fill="White" Margin="0,13,0,0" VerticalAlignment="Top" HorizontalAlignment="Center"/>' }
            'fail' { $icon = '<Ellipse Fill="#C73E31"/><Path Data="M7.3,7.3 L14.7,14.7 M14.7,7.3 L7.3,14.7" Stroke="White" StrokeThickness="2.4" StrokeStartLineCap="Round" StrokeEndLineCap="Round"/>' }
            'skip' { $icon = '<Ellipse Fill="#B8C4CF"/><Path Data="M6.5,11 L15.5,11" Stroke="White" StrokeThickness="2.4" StrokeStartLineCap="Round" StrokeEndLineCap="Round"/>' }
            'start' { $icon = '<Ellipse Stroke="#0B7A78" StrokeThickness="2.5" Fill="#EAF6F5"><Ellipse.Triggers><EventTrigger RoutedEvent="Loaded"><BeginStoryboard><Storyboard RepeatBehavior="Forever" AutoReverse="True"><DoubleAnimation Storyboard.TargetProperty="Opacity" From="1" To="0.3" Duration="0:0:0.7"/></Storyboard></BeginStoryboard></EventTrigger></Ellipse.Triggers></Ellipse><Ellipse Width="8" Height="8" Fill="#0B7A78"/>' }
            default { $icon = '<Ellipse Stroke="#B8C4CF" StrokeThickness="2" Fill="White"/>' }
        }
        return ('<Grid ' + $ns + ' Margin="0,0,0,12"><Grid.ColumnDefinitions><ColumnDefinition Width="32"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>' +
            '<Grid Width="22" Height="22" VerticalAlignment="Top">' + $icon + '</Grid>' +
            '<StackPanel Grid.Column="1"><TextBlock TextWrapping="Wrap" FontWeight="' + $weight + '"/><TextBlock FontSize="12" Foreground="#5B6B7B" TextWrapping="Wrap" Margin="0,1,0,0"/></StackPanel></Grid>')
    }

    # tone: info | warn | bad
    static [string] FindingCard([string]$tone) {
        $bg = '#E8F1FA'
        $bar = '#2F6FB0'
        if ($tone -eq 'warn') { $bg = '#FFF4DB'; $bar = '#D98A00' }
        if ($tone -eq 'bad') { $bg = '#FDECEA'; $bar = '#C73E31' }
        if ($tone -eq 'good') { $bg = '#E6F4EA'; $bar = '#1E8E4E' }
        return ('<Border ' + [GuiXaml]::Ns() + ' Background="' + $bg + '" BorderBrush="' + $bar + '" BorderThickness="4,0,0,0" CornerRadius="6" Padding="12,9" Margin="0,0,0,8">' +
            '<StackPanel><TextBlock FontWeight="SemiBold" TextWrapping="Wrap" Foreground="#17212B"/>' +
            '<TextBlock FontSize="12" Foreground="#44546A" TextWrapping="Wrap" Margin="0,3,0,0"/>' +
            '<TextBlock FontSize="12" Foreground="#17212B" TextWrapping="Wrap" Margin="0,3,0,0"/></StackPanel></Border>')
    }

    # One repair in the "can fix" list: a tick box with the title, what it does, and why and how long.
    static [string] FixRow() {
        return ('<CheckBox ' + [GuiXaml]::Ns() + ' Margin="0,0,0,12" VerticalContentAlignment="Top">' +
            '<StackPanel Margin="6,0,0,0"><TextBlock FontWeight="SemiBold" TextWrapping="Wrap" Foreground="#17212B"/>' +
            '<TextBlock FontSize="12" Foreground="#44546A" TextWrapping="Wrap" Margin="0,2,0,0"/>' +
            '<TextBlock FontSize="12" Foreground="#0B5F5E" TextWrapping="Wrap" Margin="0,2,0,0"/></StackPanel></CheckBox>')
    }

    static [string] CauseCard() {
        return ('<Border ' + [GuiXaml]::Ns() + ' Background="#FDECEA" BorderBrush="#E5A6A0" BorderThickness="1" CornerRadius="10" Padding="16" Margin="0,0,0,12">' +
            '<StackPanel><TextBlock FontSize="12" FontWeight="Bold" Foreground="#A03226"/>' +
            '<TextBlock FontSize="17" FontWeight="Bold" Foreground="#17212B" TextWrapping="Wrap" Margin="0,2,0,6"/>' +
            '<TextBlock Foreground="#17212B" TextWrapping="Wrap"/>' +
            '<TextBlock FontWeight="SemiBold" Foreground="#17212B" TextWrapping="Wrap" Margin="0,10,0,0"/>' +
            '<TextBlock Foreground="#A03226" FontWeight="SemiBold" TextWrapping="Wrap" Margin="0,8,0,0"/></StackPanel></Border>')
    }
}

# Small helpers for the window. Nothing in here names a WPF type directly (Windows PowerShell 5.1 cannot
# parse a script whose classes mention a type that is not loaded yet), so WPF objects travel as [object]
# and types are looked up by name at run time.
class WpfKit {
    static [hashtable] $BrushCache = @{}
    static [bool] $Loaded = $false
    static [string] $LoadError = ''

    static [bool] Load() {
        if ([WpfKit]::Loaded) { return $true }
        try {
            Add-Type -AssemblyName PresentationFramework -ErrorAction Stop
            Add-Type -AssemblyName PresentationCore -ErrorAction Stop
            Add-Type -AssemblyName WindowsBase -ErrorAction Stop
            Add-Type -AssemblyName System.Xaml -ErrorAction Stop
            [WpfKit]::Loaded = $true
            return $true
        }
        catch {
            [WpfKit]::LoadError = $_.Exception.Message
            return $false
        }
        return $false   # not reached; keeps every code path returning
    }

    static [bool] IsSta() {
        return ([System.Threading.Thread]::CurrentThread.GetApartmentState() -eq [System.Threading.ApartmentState]::STA)
    }

    static [object] TypeOf([string]$name) { return ($name -as [type]) }

    # A frozen brush from "#RRGGBB" (cached).
    static [object] Brush([string]$hex) {
        if ([WpfKit]::BrushCache.ContainsKey($hex)) { return [WpfKit]::BrushCache[$hex] }
        $conv = New-Object System.Windows.Media.BrushConverter
        $b = $conv.ConvertFromString($hex)
        try { $b.Freeze() } catch { }
        [WpfKit]::BrushCache[$hex] = $b
        return $b
    }

    static [object] Parse([string]$xaml) {
        $t = [WpfKit]::TypeOf('System.Windows.Markup.XamlReader')
        return $t::Parse($xaml)
    }

    static [object] ImageFromPng([byte[]]$png) {
        $bi = New-Object System.Windows.Media.Imaging.BitmapImage
        $ms = [System.IO.MemoryStream]::new($png)
        $bi.BeginInit()
        $bi.CacheOption = 'OnLoad'
        $bi.StreamSource = $ms
        $bi.EndInit()
        $bi.Freeze()
        return $bi
    }

    static [object] PointsFrom([string]$text) {
        $t = [WpfKit]::TypeOf('System.Windows.Media.PointCollection')
        return $t::Parse($text)
    }

    static [string] Tone([string]$tone, [string]$part) {
        # part: ink (text and line), bg (banner background)
        $ink = '#3E6A99'
        $bg = '#E8F1FA'
        switch ($tone) {
            'good' { $ink = '#1E8E4E'; $bg = '#E6F4EA' }
            'warn' { $ink = '#B26A00'; $bg = '#FFF4DB' }
            'bad' { $ink = '#C73E31'; $bg = '#FDECEA' }
            'idle' { $ink = '#5B6B7B'; $bg = '#EEF2F6' }
        }
        if ($part -eq 'bg') { return $bg }
        return $ink
    }
}

# The moving trace beside the status word. Pure arithmetic, so it can be tested without a window:
# the taller and faster the beat, the more the engine is really doing; a flat line means nothing is happening.
class Heartbeat {
    static [double] Gauss([double]$u, [double]$center, [double]$sigma, [double]$height) {
        $d = ($u - $center) / $sigma
        return ($height * [Math]::Exp(-0.5 * $d * $d))
    }

    # One beat, u from 0 to 1: P wave, Q, R (the spike), S, T wave.
    static [double] Signal([double]$u) {
        $x = $u - [Math]::Floor($u)
        $v = 0.0
        $v = $v + [Heartbeat]::Gauss($x, 0.18, 0.030, 0.14)
        $v = $v + [Heartbeat]::Gauss($x, 0.385, 0.010, -0.16)
        $v = $v + [Heartbeat]::Gauss($x, 0.42, 0.012, 1.0)
        $v = $v + [Heartbeat]::Gauss($x, 0.465, 0.013, -0.30)
        $v = $v + [Heartbeat]::Gauss($x, 0.70, 0.045, 0.26)
        return $v
    }

    # "x,y x,y ..." for a Polyline. Two beats fit across the width; phase moves the trace to the left.
    static [string] Points([double]$phase, [double]$amplitude, [double]$width, [double]$height, [int]$samples) {
        if ($samples -lt 2) { $samples = 2 }
        $inv = [System.Globalization.CultureInfo]::InvariantCulture
        $mid = $height * 0.62
        $scale = $height * 0.5
        $sb = [System.Text.StringBuilder]::new()
        for ($i = 0; $i -le $samples; $i++) {
            $f = $i / [double]$samples
            $x = $f * $width
            $y = $mid - ($amplitude * [Heartbeat]::Signal(($f * 2.0) + $phase) * $scale)
            if ($i -gt 0) { [void]$sb.Append(' ') }
            [void]$sb.Append($x.ToString('0.0', $inv))
            [void]$sb.Append(',')
            [void]$sb.Append($y.ToString('0.0', $inv))
        }
        return $sb.ToString()
    }
}

# Desktop shortcut that opens the window. Next to an installed copy it points at OfficeRescue.exe (the launcher with the
# loading screen). Otherwise it points at Windows PowerShell directly, so it works from any folder the script was copied
# to, and its icon is written next to the user's profile so it survives moving the script.
class ShortcutMaker {
    static [string] $LastError = ''

    static [string] IconPath() {
        $base = [Environment]::GetFolderPath('LocalApplicationData')
        if ([string]::IsNullOrEmpty($base)) { $base = [System.IO.Path]::GetTempPath() }
        return [EnvUtil]::Join([EnvUtil]::Join($base, 'OfficeRescue'), 'officerescue.ico')
    }

    static [string] EnsureIcon() {
        try {
            $path = [ShortcutMaker]::IconPath()
            $dir = [System.IO.Path]::GetDirectoryName($path)
            if (-not [System.IO.Directory]::Exists($dir)) { [void][System.IO.Directory]::CreateDirectory($dir) }
            $bytes = [BrandIcon]::Ico()
            $write = $true
            if ([System.IO.File]::Exists($path)) {
                if ((New-Object System.IO.FileInfo($path)).Length -eq $bytes.Length) { $write = $false }
            }
            if ($write) { [System.IO.File]::WriteAllBytes($path, $bytes) }
            return $path
        }
        catch {
            [ShortcutMaker]::LastError = $_.Exception.Message
            return ''
        }
        return ''   # not reached; keeps every code path returning
    }

    # The launcher that sits next to the script once OfficeRescue is installed, or '' when there is none.
    static [string] LauncherExe([string]$scriptPath) {
        if ([string]::IsNullOrEmpty($scriptPath)) { return '' }
        $dir = [System.IO.Path]::GetDirectoryName($scriptPath)
        if ([string]::IsNullOrEmpty($dir)) { return '' }
        $exe = [EnvUtil]::Join($dir, 'OfficeRescue.exe')
        if ([System.IO.File]::Exists($exe)) { return $exe }
        return ''
    }

    static [string] PowerShellExe() {
        $win = [Environment]::GetFolderPath('Windows')
        if (-not [string]::IsNullOrEmpty($win)) {
            $p = [EnvUtil]::Join($win, 'System32\WindowsPowerShell\v1.0\powershell.exe')
            if ([System.IO.File]::Exists($p)) { return $p }
        }
        return [EngineRunner]::HostExe()
    }

    # Arguments the shortcut passes to PowerShell.
    static [string] Arguments([string]$scriptPath) {
        return ('-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File ' + [ArgLine]::Quote($scriptPath) + ' -Mode Gui -HideConsole')
    }

    # Returns the path of the shortcut, or '' (see LastError).
    static [string] Create([Ctx]$ctx) {
        [ShortcutMaker]::LastError = ''
        try {
            $script = [string]$ctx.ScriptPath
            if ([string]::IsNullOrEmpty($script) -or -not [System.IO.File]::Exists($script)) {
                throw 'OfficeRescue was not started from a saved .ps1 file, so there is nothing to point the shortcut at.'
            }
            $desktop = [Environment]::GetFolderPath('Desktop')
            if ([string]::IsNullOrEmpty($desktop) -or -not [System.IO.Directory]::Exists($desktop)) {
                throw 'The desktop folder was not found.'
            }
            $lnkPath = [EnvUtil]::Join($desktop, 'OfficeRescue.lnk')
            $launcher = [ShortcutMaker]::LauncherExe($script)
            $shell = New-Object -ComObject WScript.Shell
            $lnk = $shell.CreateShortcut($lnkPath)
            if ($launcher.Length -gt 0) {
                $lnk.TargetPath = $launcher
                $lnk.IconLocation = ($launcher + ',0')
            }
            else {
                $icon = [ShortcutMaker]::EnsureIcon()
                $lnk.TargetPath = [ShortcutMaker]::PowerShellExe()
                $lnk.Arguments = [ShortcutMaker]::Arguments($script)
                $lnk.WindowStyle = 7
                if ($icon.Length -gt 0) { $lnk.IconLocation = ($icon + ',0') }
            }
            $lnk.WorkingDirectory = [System.IO.Path]::GetDirectoryName($script)
            $lnk.Description = 'OfficeRescue: diagnose, clean and install Microsoft Office the official way'
            $lnk.Save()
            try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($lnk) } catch { }
            try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($shell) } catch { }
            if (-not [System.IO.File]::Exists($lnkPath)) { throw 'Windows did not create the shortcut file.' }
            return $lnkPath
        }
        catch {
            [ShortcutMaker]::LastError = $_.Exception.Message
            return ''
        }
        return ''   # not reached; keeps every code path returning
    }
}

# Gives OfficeRescue's window a taskbar button of its own. Without this the window belongs to Windows
# PowerShell: the taskbar shows PowerShell's icon, and "Pin to taskbar" pins PowerShell. The installer puts
# the same id on its shortcuts, so the running window also joins a pinned OfficeRescue button.
class TaskbarIdentity {
    static [string] $LastError = ''
    static [bool] $Ready = $false

    static [string] Id() { return 'pyzain.OfficeRescue' }

    static [string] Source() {
        return @'
using System;
using System.Runtime.InteropServices;

namespace OfficeRescueShell
{
    public static class AppId
    {
        [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
        private static extern int SetCurrentProcessExplicitAppUserModelID(string appId);

        [DllImport("shell32.dll")]
        private static extern int SHGetPropertyStoreForWindow(IntPtr window, ref Guid riid, [MarshalAs(UnmanagedType.Interface)] out IPropertyStore store);

        [DllImport("ole32.dll")]
        private static extern int PropVariantClear(ref PropVariant value);

        [StructLayout(LayoutKind.Sequential, Pack = 4)]
        private struct PropertyKey
        {
            public Guid Format;
            public uint Id;

            public PropertyKey(Guid format, uint id)
            {
                Format = format;
                Id = id;
            }
        }

        // PROPVARIANT: 16 bytes on 32-bit Windows, 24 on 64-bit; only the type and a string pointer are used.
        [StructLayout(LayoutKind.Explicit, Size = 24)]
        private struct PropVariant
        {
            [FieldOffset(0)] public ushort Type;
            [FieldOffset(8)] public IntPtr Pointer;
        }

        [ComImport, Guid("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IPropertyStore
        {
            [PreserveSig] int GetCount(out uint count);
            [PreserveSig] int GetAt(uint index, out PropertyKey key);
            [PreserveSig] int GetValue(ref PropertyKey key, out PropVariant value);
            [PreserveSig] int SetValue(ref PropertyKey key, ref PropVariant value);
            [PreserveSig] int Commit();
        }

        private const ushort StringType = 31;
        private const uint RelaunchCommand = 2;
        private const uint RelaunchIcon = 3;
        private const uint RelaunchName = 4;
        private const uint AppUserModelId = 5;
        private static readonly Guid AppUserModel = new Guid("9F4C2855-9F79-4B39-A8D0-E1D42DE1D5F3");

        public static int ForProcess(string id)
        {
            return SetCurrentProcessExplicitAppUserModelID(id);
        }

        // The id of one window, and what "Pin to taskbar" should start and show for it. The relaunch details
        // are set before the id, because the taskbar reads them when the id changes.
        public static int ForWindow(IntPtr window, string id, string command, string name, string icon)
        {
            Guid iid = new Guid("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99");
            IPropertyStore store;
            int hr = SHGetPropertyStoreForWindow(window, ref iid, out store);
            if (hr != 0) return hr;
            try
            {
                if (!string.IsNullOrEmpty(command))
                {
                    hr = Set(store, RelaunchCommand, command);
                    if (hr == 0) hr = Set(store, RelaunchName, name);
                    if (hr == 0 && !string.IsNullOrEmpty(icon)) hr = Set(store, RelaunchIcon, icon);
                    if (hr != 0) return hr;
                }
                hr = Set(store, AppUserModelId, id);
                if (hr == 0) hr = store.Commit();
                return hr;
            }
            finally
            {
                Marshal.ReleaseComObject(store);
            }
        }

        private static int Set(IPropertyStore store, uint pid, string text)
        {
            PropertyKey key = new PropertyKey(AppUserModel, pid);
            PropVariant value = new PropVariant();
            value.Type = StringType;
            value.Pointer = Marshal.StringToCoTaskMemUni(text);
            try
            {
                return store.SetValue(ref key, ref value);
            }
            finally
            {
                PropVariantClear(ref value);
            }
        }
    }
}
'@
    }

    static [bool] Load() {
        if ([TaskbarIdentity]::Ready) { return $true }
        try {
            if (-not ('OfficeRescueShell.AppId' -as [type])) { Add-Type -TypeDefinition ([TaskbarIdentity]::Source()) -Language CSharp -ErrorAction Stop }
            [TaskbarIdentity]::Ready = $true
        }
        catch { [TaskbarIdentity]::LastError = $_.Exception.Message }
        return [TaskbarIdentity]::Ready
    }

    # What a pinned OfficeRescue button starts: the launcher when OfficeRescue is installed, else the script.
    static [string] RelaunchCommand([string]$scriptPath) {
        $exe = [ShortcutMaker]::LauncherExe($scriptPath)
        if ($exe.Length -gt 0) { return ('"' + $exe + '"') }
        if ([string]::IsNullOrEmpty($scriptPath)) { return '' }
        return ('"' + [ShortcutMaker]::PowerShellExe() + '" ' + [ShortcutMaker]::Arguments($scriptPath))
    }

    static [string] RelaunchIcon([string]$scriptPath) {
        $exe = [ShortcutMaker]::LauncherExe($scriptPath)
        if ($exe.Length -gt 0) { return ($exe + ',0') }
        $ico = [ShortcutMaker]::EnsureIcon()
        if ($ico.Length -gt 0) { return ($ico + ',0') }
        return ''
    }

    # Must run before the first window of the process exists.
    static [bool] ForProcess() {
        if (-not [TaskbarIdentity]::Load()) { return $false }
        try {
            $t = 'OfficeRescueShell.AppId' -as [type]
            $hr = [int]$t::ForProcess([TaskbarIdentity]::Id())
            if ($hr -eq 0) { return $true }
            [TaskbarIdentity]::LastError = 'HRESULT 0x' + ('{0:X8}' -f $hr)
        }
        catch { [TaskbarIdentity]::LastError = $_.Exception.Message }
        return $false
    }

    static [bool] ForWindow([object]$window, [string]$scriptPath) {
        if (-not [TaskbarIdentity]::Load()) { return $false }
        try {
            $helper = New-Object System.Windows.Interop.WindowInteropHelper($window)
            $hwnd = $helper.EnsureHandle()
            $t = 'OfficeRescueShell.AppId' -as [type]
            $hr = [int]$t::ForWindow($hwnd, [TaskbarIdentity]::Id(), [TaskbarIdentity]::RelaunchCommand($scriptPath), 'OfficeRescue', [TaskbarIdentity]::RelaunchIcon($scriptPath))
            if ($hr -eq 0) { return $true }
            [TaskbarIdentity]::LastError = 'HRESULT 0x' + ('{0:X8}' -f $hr)
        }
        catch { [TaskbarIdentity]::LastError = $_.Exception.Message }
        return $false
    }
}

# The real window. It only draws what the RunModel says and forwards button presses to the GuiController;
# every WPF object is held as [object] (see WpfKit for why).
class WpfView : GuiView {
    [Ctx] $Ctx
    [object] $Win = $null
    [hashtable] $N
    [GuiController] $Ctl = $null
    [hashtable] $AppBoxes
    [string[]] $AppOrder = @()
    [string] $Page = 'home'
    [bool] $Shown = $false
    [bool] $Quiet = $false
    [string] $LastProduct = '?'
    [int] $LogShown = 0
    [int] $CauseCount = 0
    [double] $BeatPhase = 0.0
    [datetime] $BeatAt = [datetime]::MinValue
    [string] $BeatTone = ''
    [double] $BarValue = -1.0
    [object] $Taskbar = $null
    [object] $ToolsMenu = $null
    [object] $DemoMenu = $null
    [bool] $RelaunchRequested = $false
    [string] $LastFault = ''
    [datetime] $LastFaultAt = [datetime]::MinValue
    [OwnedOffice] $Owned = $null
    # whether Office is on this PC, looked at each time the start page opens
    [bool] $OfficeHere = $true
    # the tick boxes of the "can fix" list, by repair id, and the run they were drawn for
    [hashtable] $FixBoxes
    [object] $OffersModel = $null
    [int] $OffersCount = -1
    # the note left before a restart ("next: Fix Office for me"), read once when the window opens
    [bool] $ResumeChecked = $false
    [string] $ResumeAction = ''
    [string] $BackStyle = 'BtnPrimary'

    WpfView([Ctx]$ctx) {
        $this.Ctx = $ctx
        $this.N = @{}
        $this.AppBoxes = @{}
        $this.FixBoxes = @{}
    }

    [object] El([string]$name) { return $this.N[$name] }

    hidden [void] Vis([string]$name, [bool]$on) {
        $el = $this.N[$name]
        if ($on) { $el.Visibility = 'Visible' } else { $el.Visibility = 'Collapsed' }
    }

    hidden [void] SetText([string]$name, [string]$text) {
        $el = $this.N[$name]
        if ($el.Text -ne $text) { $el.Text = $text }
    }

    hidden [void] Paint([string]$name, [string]$hex) {
        $this.N[$name].Foreground = [WpfKit]::Brush($hex)
    }

    # building the window

    [void] Build() {
        if (-not [WpfKit]::Load()) { throw ('The window toolkit (WPF) could not be loaded: ' + [WpfKit]::LoadError) }
        if (-not [WpfKit]::IsSta()) { throw 'The window needs a single-threaded PowerShell session. Start PowerShell with the -STA option.' }
        $this.Quiet = $true
        $this.Win = [WpfKit]::Parse([GuiXaml]::Window())
        $missing = [System.Collections.Generic.List[string]]::new()
        foreach ($n in [GuiXaml]::Names()) {
            $el = $this.Win.FindName($n)
            if ($null -eq $el) { $missing.Add($n) } else { $this.N[$n] = $el }
        }
        if ($missing.Count -gt 0) { throw ('The window layout is missing: ' + ($missing.ToArray() -join ', ')) }
        $this.FitToScreen()
        $this.Decorate()
        $this.FillChoices()
        $this.BuildMenus()
        $this.Wire()
        $this.N['VersionText'].Text = ('v' + [string]$this.Ctx.Version)
        $this.ShowAdmin()
        $this.Quiet = $false
    }

    [void] Attach([GuiController]$controller) { $this.Ctl = $controller }

    hidden [void] FitToScreen() {
        try {
            $sp = [WpfKit]::TypeOf('System.Windows.SystemParameters')
            $wa = $sp::WorkArea
            $w = [Math]::Min([double]$this.Win.Width, [double]$wa.Width - 24.0)
            $h = [Math]::Min([double]$this.Win.Height, [double]$wa.Height - 24.0)
            $this.Win.MinWidth = [Math]::Min([double]$this.Win.MinWidth, $w)
            $this.Win.MinHeight = [Math]::Min([double]$this.Win.MinHeight, $h)
            $this.Win.Width = $w
            $this.Win.Height = $h
        }
        catch { }
    }

    # Icon, taskbar progress: nice to have, so a failure here never stops the window.
    hidden [void] Decorate() {
        try {
            $img = [WpfKit]::ImageFromPng([BrandIcon]::Png())
            $this.N['Logo'].Source = $img
            $this.Win.Icon = $img
        }
        catch { }
        try {
            $ti = New-Object System.Windows.Shell.TaskbarItemInfo
            $this.Win.TaskbarItemInfo = $ti
            $this.Taskbar = $ti
        }
        catch { $this.Taskbar = $null }
    }

    hidden [object] MakeItem([string]$text, [string]$tag, [bool]$enabled) {
        $it = New-Object System.Windows.Controls.ComboBoxItem
        $it.Content = $text
        $it.Tag = $tag
        $it.IsEnabled = $enabled
        return $it
    }

    # Office apps on the disk, or Click-to-Run products registered: either means Office is here.
    [void] SenseOffice() {
        $apps = @()
        try { $apps = @([OfficeState]::AppsOnDisk()) } catch { }
        $this.OfficeHere = ($apps.Count -gt 0) -or ($null -ne $this.Owned -and @($this.Owned.Installed).Count -gt 0)
    }

    hidden [void] FillChoices() {
        # products, grouped
        $box = $this.N['ProductBox']
        $this.Owned = [OwnedOffice]::Read($this.Ctx.WorkDir)
        [void]$box.Items.Add($this.MakeItem([WpfView]::AutoLabel($this.Owned), 'Auto', $true))
        $group = ''
        foreach ($p in [Catalog]::All()) {
            if ($p.Group -ne $group) {
                $group = $p.Group
                [void]$box.Items.Add($this.MakeItem(('  ' + $group.ToUpper()), '', $false))
            }
            [void]$box.Items.Add($this.MakeItem(('    ' + $p.Label), $p.Key, $true))
        }
        $box.SelectedIndex = 0

        # apps
        $order = [System.Collections.Generic.List[string]]::new()
        foreach ($a in [AppCatalog]::All()) {
            $cb = New-Object System.Windows.Controls.CheckBox
            $cb.Content = $a.Label
            $cb.Tag = $a.Key
            $cb.Margin = (New-Object System.Windows.Thickness(0, 3, 18, 3))
            if ($a.Note.Length -gt 0) { $cb.ToolTip = $a.Note }
            if ($a.Group -eq 'Core') { $cb.IsChecked = $true }
            [void]$this.N['AppsPanel'].Children.Add($cb)
            $this.AppBoxes[$a.Key] = $cb
            $order.Add($a.Key)
        }
        $this.AppOrder = $order.ToArray()

        # language: any id can be typed, these are the common ones
        $lb = $this.N['LangBox']
        foreach ($l in @([WpfView]::SameAsWindows(), 'en-us', 'en-gb', 'fr-fr', 'de-de', 'es-es', 'es-mx', 'it-it', 'pt-br', 'pt-pt', 'nl-nl', 'pl-pl', 'sv-se', 'tr-tr', 'ru-ru', 'ar-sa', 'he-il', 'hi-in', 'ur-pk', 'ja-jp', 'ko-kr', 'zh-cn', 'zh-tw')) {
            [void]$lb.Items.Add($l)
        }
        $lb.Text = [WpfView]::SameAsWindows()

        # version (bitness)
        $ab = $this.N['ArchBox']
        [void]$ab.Items.Add($this.MakeItem('Choose for me (recommended)', 'Auto', $true))
        [void]$ab.Items.Add($this.MakeItem('64-bit', 'x64', $true))
        [void]$ab.Items.Add($this.MakeItem('32-bit', 'x86', $true))
        $ab.SelectedIndex = 0
    }

    # The first entry of the product list says what "Choose for me" will install on this PC.
    static [string] AutoLabel([OwnedOffice]$owned) {
        if ($null -eq $owned) { return 'Choose for me: Microsoft 365 apps (recommended)' }
        $src = $owned.ChoiceSource()
        if (-not $src) { return 'Choose for me: Microsoft 365 apps (recommended)' }
        $label = [string]([Catalog]::Find($owned.Choice())).Label
        if ($src -eq 'installed') { return ('Choose for me: ' + $label + ', the Office on this PC') }
        return ('Choose for me: ' + $label + ', the Office this PC had')
    }

    # What the language box shows for MatchOS, the Office Deployment Tool's word for "same as Windows".
    static [string] SameAsWindows() { return 'Same as Windows' }

    static [string] LanguageId([string]$shown) {
        $t = ([string]$shown).Trim()
        if ($t -ieq [WpfView]::SameAsWindows() -or $t -ieq 'Same as Windows (recommended)') { return 'MatchOS' }
        return $t
    }

    hidden [object] MenuEntry([string]$header, [string]$key) {
        $mi = New-Object System.Windows.Controls.MenuItem
        $mi.Header = $header
        $self = $this
        $k = $key
        $h = {
            param($sender, $e)
            try { $self.MenuAction($k) } catch { $self.Fault($_.Exception.Message) }
        }.GetNewClosure()
        $mi.Add_Click($h)
        return $mi
    }

    hidden [void] BuildMenus() {
        $tools = New-Object System.Windows.Controls.ContextMenu
        [void]$tools.Items.Add($this.MenuEntry('Create a desktop shortcut', 'shortcut'))
        [void]$tools.Items.Add($this.MenuEntry('Check which Office an Excel file needs...', 'excel'))
        [void]$tools.Items.Add($this.MenuEntry('Open the reports folder', 'reports'))
        [void]$tools.Items.Add((New-Object System.Windows.Controls.Separator))
        [void]$tools.Items.Add($this.MenuEntry('About OfficeRescue', 'about'))
        $this.ToolsMenu = $tools

        $demo = New-Object System.Windows.Controls.ContextMenu
        [void]$demo.Items.Add($this.MenuEntry('Everything works (about 1 minute)', 'demo:Success'))
        [void]$demo.Items.Add($this.MenuEntry('Security program blocks the download', 'demo:Quiet'))
        [void]$demo.Items.Add($this.MenuEntry('The disk has errors', 'demo:DiskErrors'))
        [void]$demo.Items.Add($this.MenuEntry('A blocking problem is found before anything changes', 'demo:Locked'))
        [void]$demo.Items.Add($this.MenuEntry('OfficeRescue repairs the PC (about 1 minute)', 'demo:Fixes'))
        $this.DemoMenu = $demo
    }

    # Connects a control's event to a method of this class by name.
    hidden [void] Hook([string]$name, [string]$evt, [string]$method) {
        $self = $this
        $m = $method
        $h = {
            param($sender, $e)
            try { $self.$m() } catch { $self.Fault($_.Exception.Message) }
        }.GetNewClosure()
        $el = $this.N[$name]
        switch ($evt) {
            'click' { $el.Add_Click($h) }
            'checked' { $el.Add_Checked($h); $el.Add_Unchecked($h) }
            'selected' { $el.Add_SelectionChanged($h) }
        }
    }

    hidden [void] Wire() {
        foreach ($n in @('ActAuto', 'ActDiagnose', 'ActClean', 'ActInstall', 'ActVerify')) { $this.Hook($n, 'checked', 'SyncHome') }
        foreach ($n in @('AddVisio', 'AddProject', 'OptPreview', 'OptKeep', 'OptDeep', 'OptNoRestore', 'OptNoEscalate', 'OptSilent')) { $this.Hook($n, 'checked', 'SyncHome') }
        foreach ($k in $this.AppOrder) {
            $self = $this
            $h = { param($sender, $e) try { $self.SyncHome() } catch { $self.Fault($_.Exception.Message) } }.GetNewClosure()
            $this.AppBoxes[$k].Add_Checked($h)
            $this.AppBoxes[$k].Add_Unchecked($h)
        }
        $this.Hook('ProductBox', 'selected', 'SyncHome')
        $this.Hook('LangBox', 'selected', 'SyncHome')
        $this.Hook('ArchBox', 'selected', 'SyncHome')
        $this.Hook('AppsEss', 'click', 'PresetEssentials')
        $this.Hook('AppsAll', 'click', 'PresetAll')
        $this.Hook('AppsNone', 'click', 'PresetNone')
        $this.Hook('TemplateBrowse', 'click', 'BrowseTemplate')
        $this.Hook('ElevateBtn', 'click', 'Elevate')
        $this.Hook('StartBtn', 'click', 'OnStart')
        $this.Hook('ToolsBtn', 'click', 'OpenTools')
        $this.Hook('DemoBtn', 'click', 'OpenDemo')
        $this.Hook('StopBtn', 'click', 'OnStop')
        $this.Hook('ReportBtn', 'click', 'OnReport')
        $this.Hook('FolderBtn', 'click', 'OnFolder')
        $this.Hook('CopyBtn', 'click', 'OnCopy')
        $this.Hook('RestartBtn', 'click', 'OnRestart')
        $this.Hook('AgainBtn', 'click', 'OnAgain')
        $this.Hook('ForceBtn', 'click', 'OnForce')
        $this.Hook('NextBtn', 'click', 'OnNext')
        $this.Hook('BackBtn', 'click', 'OnBack')
        $this.Hook('FixBtn', 'click', 'OnFix')
        $this.Hook('ResumeBtn', 'click', 'OnResume')
        $this.Hook('ResumeHide', 'click', 'OnResumeHide')

        $self2 = $this
        $closing = {
            param($sender, $e)
            try { $self2.OnClosing($e) } catch { }
        }.GetNewClosure()
        $this.Win.Add_Closing($closing)
        $onShown = {
            param($sender, $e)
            try { $self2.OnShown() } catch { }
        }.GetNewClosure()
        $this.Win.Add_ContentRendered($onShown)
    }

    hidden [void] ShowAdmin() {
        $admin = [bool]$this.Ctx.IsAdmin
        $this.Vis('AdminWarn', (-not $admin))
        if ($admin) {
            $this.N['AdminText'].Text = 'Administrator'
            $this.N['AdminBadge'].Background = [WpfKit]::Brush('#1F6F5C')
        }
        else {
            $this.N['AdminText'].Text = 'Not administrator'
            $this.N['AdminBadge'].Background = [WpfKit]::Brush('#9A6700')
            $this.N['AdminWarnText'].Text = 'OfficeRescue is not running as administrator. It can check this PC, but removing or installing Office needs administrator rights.'
        }
    }

    # home page

    hidden [string] SelectedAction() {
        if ($this.N['ActDiagnose'].IsChecked -eq $true) { return 'Diagnose' }
        if ($this.N['ActClean'].IsChecked -eq $true) { return 'Clean' }
        if ($this.N['ActInstall'].IsChecked -eq $true) { return 'Install' }
        if ($this.N['ActVerify'].IsChecked -eq $true) { return 'Verify' }
        return 'Auto'
    }

    hidden [string] TagOf([string]$boxName, [string]$fallback) {
        $it = $this.N[$boxName].SelectedItem
        if ($null -eq $it) { return $fallback }
        $t = $it.Tag
        if ($null -eq $t) { return $fallback }
        $s = [string]$t
        if ($s.Length -eq 0) { return $fallback }
        return $s
    }

    [LaunchOptions] ReadOptions() {
        $o = [LaunchOptions]::new()
        $o.Action = $this.SelectedAction()
        $o.Product = $this.TagOf('ProductBox', 'Auto')
        $apps = [System.Collections.Generic.List[string]]::new()
        foreach ($k in $this.AppOrder) {
            if ($this.AppBoxes[$k].IsChecked -eq $true) { $apps.Add($k) }
        }
        $o.Apps = $apps.ToArray()
        $add = [System.Collections.Generic.List[string]]::new()
        if ($this.N['AddVisio'].IsChecked -eq $true) { $add.Add('Visio') }
        if ($this.N['AddProject'].IsChecked -eq $true) { $add.Add('Project') }
        $o.AddOns = $add.ToArray()
        $o.Language = [WpfView]::LanguageId([string]$this.N['LangBox'].Text)
        if ($null -ne $this.Owned) {
            $o.AutoProduct = $this.Owned.Choice()
            $o.AutoSource = $this.Owned.ChoiceSource()
            $o.Installed = $this.Owned.Installed
        }
        $o.Architecture = $this.TagOf('ArchBox', 'Auto')
        $o.TemplatePath = ([string]$this.N['TemplateBox'].Text).Trim().Trim([char]'"')
        $o.DryRun = ($this.N['OptPreview'].IsChecked -eq $true)
        $o.KeepSource = ($this.N['OptKeep'].IsChecked -eq $true)
        $o.Deep = ($this.N['OptDeep'].IsChecked -eq $true)
        $o.NoRestorePoint = ($this.N['OptNoRestore'].IsChecked -eq $true)
        $o.NoEscalate = ($this.N['OptNoEscalate'].IsChecked -eq $true)
        $o.Silent = ($this.N['OptSilent'].IsChecked -eq $true)
        $o.OfficeHere = $this.OfficeHere
        $o.DropUnused()
        return $o
    }

    hidden [string] LicenceLine([OfficeProduct]$p) {
        if ($null -eq $p) { return 'Microsoft 365 needs a subscription to stay activated. Every Excel function is included.' }
        $t = ''
        switch ($p.Licensing) {
            'Subscription' { $t = 'Needs a Microsoft 365 subscription to stay activated.' }
            'Retail' { $t = 'One-time purchase: activate it with the product key or the account you bought it with.' }
            'Volume' { $t = 'Volume licence: it only activates with your organisation''s licence.' }
        }
        if ($p.Note.Length -gt 0) { $t = $t + ' ' + $p.Note }
        if (-not $p.Verified) { $t = $t + ' (This product id has not been checked by the author of this tool.)' }
        return $t.Trim()
    }

    # Apps that are not part of the chosen product are switched off, a single-app product ticks its own app.
    hidden [void] ApplyProduct([string]$key) {
        $p = $null
        if ($key -ine 'Auto') { $p = [Catalog]::Find($key) }
        elseif ($null -ne $this.Owned -and $this.Owned.ChoiceSource()) { $p = [Catalog]::Find($this.Owned.Choice()) }
        $this.Quiet = $true
        try {
            foreach ($k in $this.AppOrder) {
                $cb = $this.AppBoxes[$k]
                $has = -1
                if ($null -ne $p) { $has = $p.Has($k) }
                $a = [AppCatalog]::Find($k)
                if ($has -eq 0) {
                    $cb.IsChecked = $false
                    $cb.IsEnabled = $false
                    $cb.ToolTip = 'This product does not include it.'
                }
                elseif ($null -ne $p -and $p.Standalone -and $has -eq 1) {
                    $cb.IsChecked = $true
                    $cb.IsEnabled = $false
                }
                else {
                    $cb.IsEnabled = $true
                    if ($null -ne $a -and $a.Note.Length -gt 0) { $cb.ToolTip = $a.Note } else { $cb.ToolTip = $null }
                }
            }
        }
        finally { $this.Quiet = $false }
        $this.N['ProductNote'].Text = $this.LicenceLine($p)
    }

    [void] SyncHome() {
        if ($this.Quiet -or $null -eq $this.Win -or $this.Page -ne 'home') { return }
        $action = $this.SelectedAction()
        $needsApps = (@('Auto', 'Install') -contains $action) -or ($action -eq 'Verify' -and $this.OfficeHere)
        $this.Vis('InstallCard', $needsApps)
        $full = ($action -ne 'Verify')
        $this.Vis('ProductRow', $full)
        $this.Vis('ExtrasRow', $full)
        $this.Vis('LangRow', $full)
        if ($full) { $this.SetText('InstallHead', 'What to install') } else { $this.SetText('InstallHead', 'Apps to check') }
        $prod = $this.TagOf('ProductBox', 'Auto')
        if ($prod -ne $this.LastProduct) {
            $this.LastProduct = $prod
            $this.ApplyProduct($prod)
        }
        $use = [LaunchOptions]::OptionsFor($action)
        $this.Vis('OptionsCard', ($use.Length -gt 0))
        $this.Vis('OptPreview', ($use -contains 'Preview'))
        $this.Vis('OptKeep', ($use -contains 'Keep'))
        $this.Vis('OptDeep', ($use -contains 'Deep'))
        $this.Vis('OptNoRestore', ($use -contains 'NoRestore'))
        $this.Vis('OptNoEscalate', ($use -contains 'NoEscalate'))
        $this.Vis('OptSilent', ($use -contains 'Silent'))
        $this.Vis('TemplatePanel', ($use -contains 'Template'))

        $o = $this.ReadOptions()
        $label = $o.Headline()
        if ($o.DryRun -and (@('Auto', 'Clean', 'Install') -contains $action)) { $label = 'Preview: ' + $label }
        if ($this.N['StartBtn'].Content -ne $label) { $this.N['StartBtn'].Content = $label }
        $this.SetText('HomeSummary', $o.Summary())

        $problems = $o.Problems()
        $status = ''
        $color = '#5B6B7B'
        if ($problems.Length -gt 0) {
            $status = $problems[0]
            $color = '#C73E31'
        }
        elseif ($o.ChangesSystem() -and (-not $this.Ctx.IsAdmin)) {
            $status = 'Administrator rights are needed for this. Use the "Restart as administrator" button at the top.'
            $color = '#9A6700'
        }
        else {
            $note = $o.OfficeNote()
            if ($note.Length -gt 0) {
                $status = $note
                if ($o.OfficeCaution()) { $color = '#9A6700' }
            }
            if ($o.ChangesSystem() -and (@('Auto', 'Install') -contains $action)) {
                $status = ($status + ' Have about 10 GB of free disk space and a working internet connection ready.').Trim()
            }
            elseif ($o.ChangesSystem() -and $action -eq 'Clean') {
                $status = ($status + ' Keep the internet connected: Microsoft''s removal tool is downloaded first.').Trim()
            }
        }
        $this.SetText('HomeStatus', $status)
        $this.Paint('HomeStatus', $color)
        $ready = ($problems.Length -eq 0) -and ((-not $o.ChangesSystem()) -or $this.Ctx.IsAdmin) -and $o.Possible()
        $this.N['StartBtn'].IsEnabled = $ready
    }

    hidden [void] SetApps([string]$preset) {
        $this.Quiet = $true
        try {
            foreach ($k in $this.AppOrder) {
                $cb = $this.AppBoxes[$k]
                if (-not $cb.IsEnabled) { continue }
                $on = $false
                if ($preset -eq 'all') { $on = $true }
                if ($preset -eq 'essentials') { $on = (@('Word', 'Excel', 'PowerPoint') -contains $k) }
                $cb.IsChecked = $on
            }
        }
        finally { $this.Quiet = $false }
        $this.SyncHome()
    }

    [void] PresetEssentials() { $this.SetApps('essentials') }
    [void] PresetAll() { $this.SetApps('all') }
    [void] PresetNone() { $this.SetApps('none') }

    [void] BrowseTemplate() {
        $f = $this.ChooseExcelFile()
        if ($f.Length -gt 0) { $this.N['TemplateBox'].Text = $f }
    }

    hidden [string] ChooseExcelFile() {
        $dlg = New-Object Microsoft.Win32.OpenFileDialog
        $dlg.Title = 'Choose an Excel file'
        $dlg.Filter = 'Excel files|*.xlsx;*.xlsm;*.xltx;*.xltm|All files|*.*'
        $r = $dlg.ShowDialog($this.Win)
        if ($r -eq $true) { return [string]$dlg.FileName }
        return ''
    }

    [void] OpenTools() { $this.OpenMenu('ToolsBtn', $this.ToolsMenu) }
    [void] OpenDemo() { $this.OpenMenu('DemoBtn', $this.DemoMenu) }

    hidden [void] OpenMenu([string]$anchor, [object]$menu) {
        $menu.PlacementTarget = $this.N[$anchor]
        $menu.Placement = 'Top'
        $menu.IsOpen = $true
    }

    [void] MenuAction([string]$key) {
        if ($key.StartsWith('demo:')) { $this.StartDemo($key.Substring(5)); return }
        switch ($key) {
            'shortcut' { $this.MakeShortcut() }
            'excel' { $this.CheckExcel() }
            'reports' { $this.OpenFolder('') }
            'about' { $this.About() }
        }
    }

    hidden [void] StartDemo([string]$name) {
        if ($this.Ctl.Running()) { return }
        $o = [LaunchOptions]::new()
        $o.Action = 'Auto'
        if ($name -eq 'Fixes') { $o.Action = 'Repair' }
        $o.Demo = $name
        [void]$this.Ctl.Launch($o, [datetime]::Now)
    }

    hidden [void] CheckExcel() {
        if ($this.Ctl.Running()) { return }
        $f = $this.ChooseExcelFile()
        if ($f.Length -eq 0) { return }
        $o = [LaunchOptions]::new()
        $o.Action = 'ScanTemplate'
        $o.TemplatePath = $f
        [void]$this.Ctl.Launch($o, [datetime]::Now)
    }

    hidden [void] MakeShortcut() {
        $made = [ShortcutMaker]::Create($this.Ctx)
        if ($made.Length -gt 0) { $this.Notify('Shortcut created', ('A shortcut named OfficeRescue is now on your desktop.' + [Environment]::NewLine + $made)) }
        else { $this.Notify('The shortcut could not be created', [ShortcutMaker]::LastError) }
    }

    hidden [void] About() {
        $t = 'OfficeRescue ' + [string]$this.Ctx.Version + [Environment]::NewLine + 'Diagnoses, cleans and installs Microsoft Office the official way.' + [Environment]::NewLine + [Environment]::NewLine +
        'It never activates, cracks or licenses Office; you do that yourself with your own licence.' + [Environment]::NewLine + [Environment]::NewLine +
        'Author: pyzain (github.com/pyzain)   License: MIT'
        $this.Notify('About OfficeRescue', $t)
    }

    # Opens a second, administrator copy of the window and closes this one.
    [void] Elevate() {
        $script = [string]$this.Ctx.ScriptPath
        if ([string]::IsNullOrEmpty($script) -or -not [System.IO.File]::Exists($script)) {
            $this.Notify('Cannot restart', 'OfficeRescue was not started from a saved .ps1 file. Close it, right-click Windows PowerShell, choose "Run as administrator", and start it again.')
            return
        }
        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = [EngineRunner]::HostExe()
        $psi.Arguments = [ArgLine]::Join([string[]]@('-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA', '-WindowStyle', 'Hidden', '-File', $script, '-Mode', 'Gui', '-HideConsole'))
        $psi.UseShellExecute = $true
        $psi.Verb = 'runas'
        $psi.WorkingDirectory = [System.IO.Path]::GetDirectoryName($script)
        try { [void][System.Diagnostics.Process]::Start($psi) }
        catch {
            $this.Notify('Administrator rights were not given', 'Windows did not allow it (the prompt was closed or refused). Checking this PC still works without them.')
            return
        }
        $this.RelaunchRequested = $true
        $this.Win.Close()
    }

    # button actions

    [void] OnStart() {
        $o = $this.ReadOptions()
        if ($this.Ctl.Launch($o, [datetime]::Now)) { $this.ForgetResume() }
    }

    # "Fix the ticked problems" on the result page of a check.
    [void] OnFix() {
        if ($this.Ctl.Running()) { return }
        $ids = [System.Collections.Generic.List[string]]::new()
        foreach ($r in $this.Ctl.Model.Offers) {
            $cb = $this.FixBoxes[$r.Id]
            if ($null -ne $cb -and $cb.IsChecked -eq $true) { $ids.Add($r.Id) }
        }
        if ($ids.Count -eq 0) {
            $this.Notify('Nothing is ticked', 'Tick the problems you want OfficeRescue to fix, then press the button again.')
            return
        }
        # a demo never repairs anything for real: it plays the scripted repair run instead
        if ($this.Ctl.Model.Demo) { $this.StartDemo('Fixes'); return }
        [void]$this.Ctl.LaunchFixes($ids.ToArray(), [datetime]::Now)
    }

    # "Next: ..." after a run: back to the start page with the next action chosen.
    [void] OnNext() {
        if ($this.Ctl.Running()) { return }
        $next = $this.Ctl.Model.NextAction()
        $this.ShowHome()
        $this.Choose($next)
    }

    hidden [void] Choose([string]$action) {
        $name = ''
        switch ($action) {
            'Auto' { $name = 'ActAuto' }
            'Install' { $name = 'ActInstall' }
            'Diagnose' { $name = 'ActDiagnose' }
            'Verify' { $name = 'ActVerify' }
        }
        if ($name.Length -gt 0) { $this.N[$name].IsChecked = $true }
        $this.SyncHome()
    }

    [void] OnResume() {
        $a = $this.ResumeAction
        $this.ForgetResume()
        $this.Choose($a)
    }

    [void] OnResumeHide() { $this.ForgetResume() }

    hidden [void] ForgetResume() {
        $this.ResumeAction = ''
        [ResumeNote]::Clear([string]$this.Ctx.WorkDir)
        $this.Vis('ResumeBar', $false)
    }

    # The first time the start page shows: if OfficeRescue asked for a restart before, say what comes next.
    hidden [void] ShowResume() {
        if ($this.ResumeChecked) { return }
        $this.ResumeChecked = $true
        $note = [ResumeNote]::Read([string]$this.Ctx.WorkDir)
        if ($null -eq $note) { return }
        # the note waits until Windows has really restarted
        if (-not [ResumeNote]::RestartedSince([datetime]$note.When)) { $this.ResumeChecked = $false; return }
        $text = ''
        switch ([string]$note.Action) {
            'Auto' { $text = 'Welcome back. Windows has restarted. Next step: Fix Office for me.' }
            'Install' { $text = 'Welcome back. Windows has restarted. Next step: Install Office.' }
            'Diagnose' { $text = 'Welcome back. Windows has restarted. Next step: check this PC again to see that everything is fixed.' }
        }
        if ($text.Length -eq 0) { [ResumeNote]::Clear([string]$this.Ctx.WorkDir); return }
        $this.ResumeAction = [string]$note.Action
        $this.SetText('ResumeText', $text)
        $this.Vis('ResumeBar', $true)
    }

    [void] OnStop() { $this.Ctl.Stop([datetime]::Now) }
    [void] OnAgain() { [void]$this.Ctl.Retry([datetime]::Now, $false) }
    [void] OnForce() { [void]$this.Ctl.Retry([datetime]::Now, $true) }

    [void] OnBack() {
        if ($this.Ctl.Running()) { return }
        $this.ShowHome()
    }

    [void] OnReport() {
        $p = [string]$this.Ctl.Model.ReportTxt
        if ($p.Length -gt 0 -and [System.IO.File]::Exists($p)) {
            try { Start-Process -FilePath $p }
            catch { $this.Notify('The report could not be opened', ($_.Exception.Message + [Environment]::NewLine + $p)) }
        }
        else { $this.Notify('No report yet', 'This run did not write a report.') }
    }

    [void] OnFolder() {
        $this.OpenFolder([string]$this.Ctl.Model.ReportTxt)
    }

    hidden [void] OpenFolder([string]$file) {
        try {
            if ($file.Length -gt 0 -and [System.IO.File]::Exists($file)) {
                Start-Process -FilePath ([EnvUtil]::Join([EnvUtil]::Get('SystemRoot'), 'explorer.exe')) -ArgumentList ('/select,"' + $file + '"')
                return
            }
            $dir = [string]$this.Ctl.Model.OutDir
            if ($dir.Length -eq 0) { $dir = [string]$this.Ctx.OutDir }
            if ($dir.Length -eq 0 -or -not [System.IO.Directory]::Exists($dir)) {
                $this.Notify('No reports folder yet', 'OfficeRescue has not written a report on this PC yet.')
                return
            }
            Start-Process -FilePath ([EnvUtil]::Join([EnvUtil]::Get('SystemRoot'), 'explorer.exe')) -ArgumentList ('"' + $dir + '"')
        }
        catch { $this.Notify('The folder could not be opened', $_.Exception.Message) }
    }

    [void] OnCopy() {
        $text = $this.Ctl.Model.SummaryText()
        $clip = [WpfKit]::TypeOf('System.Windows.Clipboard')
        $ok = $false
        for ($i = 0; $i -lt 4 -and (-not $ok); $i++) {
            try { $clip::SetText($text); $ok = $true }
            catch { Start-Sleep -Milliseconds 120 }
        }
        if ($ok) { $this.N['CopyBtn'].Content = 'Copied' }
        else { $this.Notify('Could not copy', 'Windows would not let OfficeRescue use the clipboard. Try again in a moment.') }
    }

    [void] OnRestart() {
        $q = 'Windows will restart 15 seconds after you press Yes. Save your work first.' + [Environment]::NewLine + 'To cancel after pressing Yes: press the Windows key and R, type  shutdown /a  and press Enter.'
        if (-not $this.Confirm('Restart Windows now?', $q, 'Restart', 'Not now')) { return }
        # when the window is opened again after the restart, it says what comes next
        $m = $this.Ctl.Model
        $next = $m.NextAction()
        if ($next.Length -eq 0 -and (@('Diagnose', 'Repair') -contains $m.Action)) { $next = 'Diagnose' }
        if ($next.Length -gt 0) { [ResumeNote]::Write([string]$this.Ctx.WorkDir, $next, $m.Title) }
        try { [void][System.Diagnostics.Process]::Start('shutdown.exe', '/r /t 15 /c "OfficeRescue: restarting to finish the changes"') }
        catch { $this.Notify('Windows could not be restarted from here', 'Restart it yourself from the Start menu.') }
    }

    [void] OnClosing([object]$e) {
        if ($null -eq $this.Ctl) { return }
        if (-not $this.Ctl.CanClose([datetime]::Now)) { $e.Cancel = $true }
    }

    # Shown for the first time: bring the window to the front (a window started through a UAC prompt often opens behind others).
    [void] OnShown() {
        $this.Shown = $true
        try {
            $this.Win.Topmost = $true
            [void]$this.Win.Activate()
            $this.Win.Topmost = $false
        }
        catch { }
    }

    [void] Fault([string]$message) {
        $now = [datetime]::Now
        try { $this.Ctx.Log.Error('window: ' + $message) } catch { }
        if ($message -eq $this.LastFault -and ($now - $this.LastFaultAt).TotalSeconds -lt 10) { return }
        $this.LastFault = $message
        $this.LastFaultAt = $now
        try { $this.Notify('Something went wrong in the window', ($message + [Environment]::NewLine + [Environment]::NewLine + 'The work itself is not affected. If this keeps happening, copy this message and send it to the author.')) } catch { }
    }

    # GuiView overrides

    [void] ShowHome() {
        $this.Page = 'home'
        $this.Vis('RunPage', $false)
        $this.Vis('HomePage', $true)
        $this.Win.Title = 'OfficeRescue'
        $this.LastProduct = '?'
        # a run may have removed or installed Office, so look again at what "Choose for me" means now
        try {
            $this.Owned = [OwnedOffice]::Read($this.Ctx.WorkDir)
            $first = $this.N['ProductBox'].Items[0]
            if ($null -ne $first) { $first.Content = [WpfView]::AutoLabel($this.Owned) }
        }
        catch { }
        $this.SenseOffice()
        $this.UpdateTaskbar('None', 0.0)
        $this.SyncHome()
        $this.ShowResume()
    }

    [void] ShowRun([RunModel]$m) {
        $this.Page = 'run'
        $this.Vis('HomePage', $false)
        $this.Vis('RunPage', $true)
        $this.Win.Title = 'OfficeRescue - ' + $m.Title
        $this.LogShown = 0
        $this.CauseCount = 0
        $this.BeatAt = [datetime]::MinValue
        $this.BeatTone = ''
        $this.BarValue = -1.0
        $this.N['LogBox'].Clear()
        $this.N['StepsPanel'].Children.Clear()
        $this.N['CausesPanel'].Children.Clear()
        $this.N['FindingsPanel'].Children.Clear()
        $this.N['FixList'].Children.Clear()
        $this.FixBoxes = @{}
        $this.OffersModel = $null
        $this.OffersCount = -1
        $this.Vis('FixCard', $false)
        $this.Vis('PlanCard', $false)
        $this.Vis('ChoiceCard', $false)
        $this.N['LogExpander'].IsExpanded = $false
        $this.N['CopyBtn'].Content = 'Copy summary'
        $this.N['RightScroll'].ScrollToTop()
        $now = [datetime]::Now
        $this.RenderLive($m, $now)
        $this.RenderButtons($m)
    }

    [void] Render([RunModel]$m, [datetime]$now) {
        if ($this.Page -ne 'run') { return }
        if ($m.DirtySteps) { $this.RenderSteps($m); $m.DirtySteps = $false }
        if ($m.DirtyCauses) { $this.RenderCauses($m); $m.DirtyCauses = $false }
        if ($m.DirtyFindings) { $this.RenderFindings($m); $m.DirtyFindings = $false }
        if ($m.DirtyLog) { $this.RenderLog($m); $m.DirtyLog = $false }
        $this.RenderOffers($m)
        $m.DirtyOffers = $false
        $m.DirtyHeader = $false
        $this.RenderPlan($m)
        if ($m.DirtyChoices) { $this.RenderChoices($m); $m.DirtyChoices = $false }
        $this.RenderButtons($m)
        $this.RenderLive($m, $now)
        $this.RenderNow($m, $now)
    }

    # once a second
    [void] Clock([RunModel]$m, [datetime]$now) {
        if ($this.Page -ne 'run') { return }
        $this.RenderLive($m, $now)
        $this.RenderNow($m, $now)
    }

    # every tick: the trace on the run page, the choices on the home page
    [void] Beat([RunModel]$m, [datetime]$now) {
        if ($this.Page -eq 'home') { $this.SyncHome(); return }
        if ($this.Page -ne 'run') { return }
        $live = $m.Live($now)
        $dt = 0.0
        if ($this.BeatAt -gt [datetime]::MinValue) { $dt = ($now - $this.BeatAt).TotalSeconds }
        $this.BeatAt = $now
        if ($dt -gt 0.5) { $dt = 0.5 }
        $this.BeatPhase = $this.BeatPhase + ($dt * $live.Speed * 0.9)
        $pts = [Heartbeat]::Points($this.BeatPhase, $live.Amplitude, 200.0, 56.0, 100)
        $line = $this.N['BeatLine']
        $line.Points = [WpfKit]::PointsFrom($pts)
        if ($this.BeatTone -ne $live.Tone) {
            $this.BeatTone = $live.Tone
            $line.Stroke = [WpfKit]::Brush([WpfKit]::Tone($live.Tone, 'ink'))
        }
    }

    # The plain four-argument MessageBox: Windows puts it in front of the active window by itself.
    [bool] Confirm([string]$title, [string]$text, [string]$yes, [string]$no) {
        $mb = [WpfKit]::TypeOf('System.Windows.MessageBox')
        $body = $text + [Environment]::NewLine + [Environment]::NewLine + 'Yes = ' + $yes + '      No = ' + $no
        $r = $mb::Show($body, $title, 'YesNo', 'Question')
        return ([string]$r -eq 'Yes')
    }

    [void] Notify([string]$title, [string]$text) {
        $mb = [WpfKit]::TypeOf('System.Windows.MessageBox')
        [void]$mb::Show($text, $title, 'OK', 'Information')
    }

    [void] CloseWindow() {
        if ($null -ne $this.Win) { $this.Win.Close() }
    }

    # drawing the run page

    hidden [void] UpdateTaskbar([string]$state, [double]$value) {
        if ($null -eq $this.Taskbar) { return }
        try {
            $this.Taskbar.ProgressState = $state
            $this.Taskbar.ProgressValue = $value
        }
        catch { $this.Taskbar = $null }
    }

    hidden [void] RenderLive([RunModel]$m, [datetime]$now) {
        $live = $m.Live($now)
        $ink = [WpfKit]::Tone($live.Tone, 'ink')
        $this.N['Banner'].Background = [WpfKit]::Brush([WpfKit]::Tone($live.Tone, 'bg'))
        $this.SetText('LiveHead', $live.Headline)
        $this.Paint('LiveHead', $ink)
        $this.SetText('LiveDetail', $live.Detail)

        $title = ''
        $sub = ''
        if ($m.Finished) {
            switch ($m.Outcome) {
                'ok' {
                    $title = 'All done'
                    if ($m.Action -eq 'Diagnose' -or $m.Action -eq 'ScanTemplate') { $title = 'Check finished' }
                    if ($m.Preview) { $title = 'Preview finished' }
                    $sub = $m.Message
                }
                'restart' { $title = 'Almost done: Windows must restart'; $sub = $m.Message }
                'cancelled' { $title = 'Stopped'; $sub = $m.Message }
                'crashed' { $title = 'The engine stopped unexpectedly'; $sub = $m.Message }
                default {
                    $title = 'It did not finish'
                    if ($m.Preview) { $title = 'Preview: a real run would stop here' }
                    $sub = $m.Message
                }
            }
        }
        else {
            $title = $m.Title
            if ($m.Demo) { $title = $title + ' (demo)' }
            $step = $m.StepOf()
            if ($m.PhaseTitle.Length -gt 0) {
                $sub = $m.PhaseTitle
                if ($step.Length -gt 0) { $sub = $step + ': ' + $sub }
                if ($m.PhaseNote.Length -gt 0) { $sub = $sub + ' - ' + $m.PhaseNote }
            }
            else { $sub = 'Starting up...' }
        }
        $this.SetText('BannerTitle', $title)
        $this.SetText('BannerSub', $sub)
        $this.Vis('BannerSub', ($sub.Length -gt 0))
    }

    hidden [void] RenderNow([RunModel]$m, [datetime]$now) {
        $live = $m.Live($now)
        $this.SetText('TileElapsed', [Fmt]::Dur($m.ElapsedSeconds($now)))
        $data = '-'
        $speed = '-'
        if ($m.HasPulse -and $m.PulseBytes -gt 0) { $data = [Fmt]::Bytes($m.PulseBytes) }
        if ($m.HasPulse -and $m.PulseRate -gt 0 -and (-not $m.Finished)) { $speed = [Fmt]::Bytes($m.PulseRate) + '/s' }
        $this.SetText('TileData', $data)
        $this.SetText('TileSpeed', $speed)
        $sign = '-'
        if (-not $m.Finished) {
            $age = $m.SilenceSeconds($now)
            if ($m.HasPulse) { $age = $m.IdleNow($now) }
            if ($age -lt 5) { $sign = 'just now' } else { $sign = [Fmt]::Dur($age) + ' ago' }
        }
        $this.SetText('TileSign', $sign)

        $now1 = ''
        if ($m.Finished) { $now1 = 'Finished after ' + [Fmt]::Dur($m.ElapsedSeconds($now)) + '.' }
        elseif ($m.HasPulse) {
            $now1 = $m.PulseLabel
            if ($m.PulseText.Length -gt 0) { $now1 = $now1 + ': ' + $m.PulseText }
        }
        elseif ($m.ProgressText.Length -gt 0) {
            $now1 = $m.ProgressText
            # a total of 100 is a percentage, and the text already says it
            if ($m.ProgressTotal -gt 0 -and $m.ProgressTotal -ne 100) { $now1 = $now1 + '  (' + [string][int]$m.ProgressDone + ' of ' + [string][int]$m.ProgressTotal + ')' }
        }
        elseif ($m.PhaseTitle.Length -gt 0) { $now1 = $m.PhaseTitle }
        else { $now1 = 'Starting up...' }
        $this.SetText('NowText', $now1)

        $bar = $this.N['NowBar']
        $value = -1.0
        if ($m.Finished) {
            if ($m.Ok) { $value = 100.0 } else { $value = 0.0 }
        }
        elseif ($m.ProgressTotal -gt 0 -and (-not $m.HasPulse)) {
            $value = [Math]::Min(100.0, (100.0 * $m.ProgressDone / $m.ProgressTotal))
        }
        elseif ($m.PhaseId -eq 'download' -and $m.HasPulse -and $m.PulseBytes -gt 0) {
            $value = [Math]::Min(99.0, (100.0 * $m.PulseBytes / $m.ExpectedDownloadBytes()))
        }
        elseif (@('stalled', 'quiet', 'silent', 'stopping') -contains $live.Key) {
            $value = [Math]::Max(0.0, $this.BarValue)
            if ($value -lt 0) { $value = 0.0 }
        }
        if ($value -lt 0) {
            if (-not $bar.IsIndeterminate) { $bar.IsIndeterminate = $true }
        }
        else {
            if ($bar.IsIndeterminate) { $bar.IsIndeterminate = $false }
            $bar.Value = $value
            $this.BarValue = $value
        }
        $bar.Foreground = [WpfKit]::Brush([WpfKit]::Tone($live.Tone, 'ink'))

        $hint = ''
        if ($m.Finished) { $hint = $m.Next() } else { $hint = $m.Hint($now) }
        $this.SetText('HintText', $hint)

        if ($m.Finished) {
            if ($m.Ok) { $this.UpdateTaskbar('None', 0.0) } else { $this.UpdateTaskbar('Error', 1.0) }
        }
        elseif ($live.Tone -eq 'bad') { $this.UpdateTaskbar('Error', 1.0) }
        elseif ($live.Tone -eq 'warn') { $this.UpdateTaskbar('Paused', 1.0) }
        elseif ($value -ge 0) { $this.UpdateTaskbar('Normal', ($value / 100.0)) }
        else { $this.UpdateTaskbar('Indeterminate', 0.0) }
    }

    # What the person's options did, one line each.
    hidden [void] RenderChoices([RunModel]$m) {
        if ($m.Choices.Count -eq 0) { $this.Vis('ChoiceCard', $false); return }
        $lines = [System.Collections.Generic.List[string]]::new()
        foreach ($c in $m.Choices) { $lines.Add('- ' + $c) }
        $this.SetText('ChoiceText', ($lines.ToArray() -join ([Environment]::NewLine + [Environment]::NewLine)))
        $this.Vis('ChoiceCard', $true)
    }

    hidden [void] RenderPlan([RunModel]$m) {
        if ($m.Product.Length -eq 0) { $this.Vis('PlanCard', $false); return }
        $lines = [System.Collections.Generic.List[string]]::new()
        $lines.Add('Product: ' + $m.Product)
        if ($m.AppsText.Length -gt 0) { $lines.Add('Apps: ' + $m.AppsText) }
        if ($m.Language.Length -gt 0) { $lines.Add('Language: ' + $m.Language) }
        if ($m.Edition.Length -gt 0) { $lines.Add('Version: ' + $m.Edition + '-bit') }
        if ($m.Channel.Length -gt 0) { $lines.Add('Update channel: ' + $m.Channel) }
        $this.SetText('PlanText', ($lines.ToArray() -join [Environment]::NewLine))
        $this.Vis('PlanCard', $true)
    }

    hidden [void] RenderSteps([RunModel]$m) {
        $panel = $this.N['StepsPanel']
        $panel.Children.Clear()
        foreach ($s in $m.Steps) {
            $row = [WpfKit]::Parse([GuiXaml]::StepRow($s.State))
            $texts = $row.Children[1].Children
            $texts[0].Text = $s.Title
            if ($s.Note.Length -gt 0) { $texts[1].Text = $s.Note } else { $texts[1].Visibility = 'Collapsed' }
            [void]$panel.Children.Add($row)
        }
    }

    hidden [void] RenderCauses([RunModel]$m) {
        $panel = $this.N['CausesPanel']
        $panel.Children.Clear()
        foreach ($c in $m.Causes) {
            $card = [WpfKit]::Parse([GuiXaml]::CauseCard())
            $kids = $card.Child.Children
            $kids[0].Text = 'CAUSE - ' + $c.StrengthText().ToUpper()
            $kids[1].Text = $c.Title
            if ($c.Detail.Length -gt 0) { $kids[2].Text = $c.Detail } else { $kids[2].Visibility = 'Collapsed' }
            if ($c.Fix.Length -gt 0) { $kids[3].Text = 'What to do: ' + $c.Fix } else { $kids[3].Visibility = 'Collapsed' }
            $extra = ''
            if ($c.Restart) { $extra = 'Restart Windows first. ' }
            if ($c.NoRetry) { $extra = $extra + 'Running it again will not help until this is fixed.' }
            $extra = $extra.Trim()
            if ($extra.Length -gt 0) { $kids[4].Text = $extra } else { $kids[4].Visibility = 'Collapsed' }
            [void]$panel.Children.Add($card)
        }
        if ($m.Causes.Count -gt $this.CauseCount) { $this.N['RightScroll'].ScrollToTop() }
        $this.CauseCount = $m.Causes.Count
    }

    # The "can fix" list: shown when a check or a run has ended and the engine offered repairs.
    hidden [void] RenderOffers([RunModel]$m) {
        $show = ($m.Finished -and $m.Offers.Count -gt 0 -and $m.Action -ne 'Repair')
        if (-not $show) { $this.Vis('FixCard', $false); return }
        if ([object]::ReferenceEquals($this.OffersModel, $m) -and $this.OffersCount -eq $m.Offers.Count -and -not $m.DirtyOffers) { return }
        $this.OffersModel = $m
        $this.OffersCount = $m.Offers.Count
        $list = $this.N['FixList']
        $list.Children.Clear()
        $this.FixBoxes = @{}
        foreach ($r in $m.Offers) {
            $cb = [WpfKit]::Parse([GuiXaml]::FixRow())
            $texts = $cb.Content.Children
            $texts[0].Text = $r.Title
            $texts[1].Text = $r.What
            $meta = [System.Collections.Generic.List[string]]::new()
            if ($r.Reason) { $meta.Add('For: ' + $r.Reason + '.') }
            $meta.Add('Takes ' + $r.Time + '.')
            if ($r.Restart) { $meta.Add('May need a restart.') }
            if ($r.Internet) { $meta.Add('Needs the internet.') }
            if ($r.Caution) { $meta.Add($r.Caution) }
            $texts[2].Text = ($meta.ToArray() -join ' ')
            $cb.IsChecked = $r.Ticked
            $self = $this
            $h = { param($sender, $e) try { $self.UpdateFixNote() } catch { $self.Fault($_.Exception.Message) } }.GetNewClosure()
            $cb.Add_Checked($h)
            $cb.Add_Unchecked($h)
            $this.FixBoxes[$r.Id] = $cb
            [void]$list.Children.Add($cb)
        }
        $this.SetText('FixIntro', 'Tick what you want fixed. Nothing changes until you press the button below.')
        if ($m.Demo) { $this.SetText('FixIntro', 'This is a demo: pressing the button plays a scripted repair. Nothing on this PC is changed.') }
        $this.Vis('FixCard', $true)
        $this.UpdateFixNote()
    }

    [void] UpdateFixNote() {
        $m = $this.Ctl.Model
        $minutes = 0
        $count = 0
        $restart = $false
        foreach ($r in $m.Offers) {
            $cb = $this.FixBoxes[$r.Id]
            if ($null -eq $cb -or $cb.IsChecked -ne $true) { continue }
            $count++
            $minutes += $r.Minutes
            if ($r.Restart) { $restart = $true }
        }
        $t = 'Nothing is ticked yet.'
        if ($count -gt 0) {
            $t = [string]$count + ' ticked: '
            if ($minutes -le 2) { $t = $t + 'about a minute.' } else { $t = $t + 'up to about ' + [string]$minutes + ' minutes.' }
            if ($restart) { $t = $t + ' Windows may need a restart at the end (OfficeRescue asks first).' }
        }
        $this.SetText('FixNote', $t)
        $this.N['FixBtn'].IsEnabled = ($count -gt 0)
    }

    # What each repair did, after a repair run.
    hidden [void] RenderFixes([RunModel]$m) {
        $panel = $this.N['FindingsPanel']
        $panel.Children.Clear()
        if ($m.Fixes.Count -eq 0) { return }
        $head = New-Object System.Windows.Controls.TextBlock
        $head.Text = 'What was done'
        $head.Style = $this.Win.FindResource('H2')
        [void]$panel.Children.Add($head)
        foreach ($x in $m.Fixes) {
            $card = [WpfKit]::Parse([GuiXaml]::FindingCard($x.Tone()))
            $kids = $card.Child.Children
            $kids[0].Text = $x.Label() + ': ' + $x.Title
            if ($x.Message.Length -gt 0) { $kids[1].Text = $x.Message } else { $kids[1].Visibility = 'Collapsed' }
            if ($x.Restart -and $x.State -ne 'skipped') { $kids[2].Text = 'Restart Windows to finish this one.' } else { $kids[2].Visibility = 'Collapsed' }
            [void]$panel.Children.Add($card)
        }
    }

    hidden [void] RenderFindings([RunModel]$m) {
        if ($m.Action -eq 'Repair') { $this.RenderFixes($m); return }
        $panel = $this.N['FindingsPanel']
        $panel.Children.Clear()
        if ($m.Findings.Count -eq 0 -and (-not $m.HasCounts)) { return }
        $head = New-Object System.Windows.Controls.TextBlock
        $head.Text = 'What was found'
        $head.Style = $this.Win.FindResource('H2')
        [void]$panel.Children.Add($head)
        foreach ($sev in @('Critical', 'Fail', 'Warn', 'Info', 'Pass')) {
            foreach ($f in $m.Findings) {
                if ($f.Severity -ne $sev) { continue }
                $tone = 'info'
                if ($sev -eq 'Critical' -or $sev -eq 'Fail') { $tone = 'bad' }
                elseif ($sev -eq 'Warn') { $tone = 'warn' }
                $card = [WpfKit]::Parse([GuiXaml]::FindingCard($tone))
                $kids = $card.Child.Children
                $title = $f.Title
                if ($f.Blocking) { $title = 'Stops the install: ' + $title }
                $kids[0].Text = $title
                if ($f.Detail.Length -gt 0) { $kids[1].Text = $f.Detail } else { $kids[1].Visibility = 'Collapsed' }
                if ($f.Fix.Length -gt 0) { $kids[2].Text = 'What to do: ' + $f.Fix } else { $kids[2].Visibility = 'Collapsed' }
                [void]$panel.Children.Add($card)
            }
        }
        if ($m.HasCounts) {
            $note = New-Object System.Windows.Controls.TextBlock
            $note.Text = [string]$m.CountPass + ' checks passed, ' + [string]$m.CountWarn + ' warnings, ' + [string]($m.CountFail + $m.CountCritical) + ' failures. The report lists every check.'
            $note.Style = $this.Win.FindResource('Small')
            $note.Margin = (New-Object System.Windows.Thickness(0, 0, 0, 12))
            [void]$panel.Children.Add($note)
        }
        else {
            $gap = New-Object System.Windows.Controls.Border
            $gap.Height = 4
            [void]$panel.Children.Add($gap)
        }
    }

    hidden [void] RenderLog([RunModel]$m) {
        $new = $m.LogSeq - $this.LogShown
        if ($new -le 0) { return }
        $take = [Math]::Min($new, $m.Log.Count)
        $rows = $m.LogTail($take)
        $sb = [System.Text.StringBuilder]::new()
        foreach ($r in $rows) {
            $mark = '   '
            switch ($r.Level) {
                'ok' { $mark = 'OK ' }
                'warn' { $mark = '!  ' }
                'fail' { $mark = 'X  ' }
                'step' { $mark = '>> ' }
                'head' { $mark = '== ' }
                'raw' { $mark = '?  ' }
            }
            [void]$sb.Append($mark)
            [void]$sb.AppendLine($r.Text)
        }
        $this.LogShown = $m.LogSeq
        $box = $this.N['LogBox']
        if ($box.LineCount -gt 6000) {
            $t = [string]$box.Text
            $box.Text = $t.Substring([int]($t.Length / 2))
        }
        $box.AppendText($sb.ToString())
        if ($this.N['LogExpander'].IsExpanded) { $box.ScrollToEnd() }
    }

    hidden [void] RenderButtons([RunModel]$m) {
        $fin = $m.Finished
        $this.Vis('StopBtn', (-not $fin))
        $stop = $this.N['StopBtn']
        if ($m.CancelAsked) { $stop.IsEnabled = $false; $stop.Content = 'Stopping...' }
        else { $stop.IsEnabled = $true; $stop.Content = 'Stop' }
        $hasReport = ($m.ReportTxt.Length -gt 0)
        $this.Vis('ReportBtn', ($fin -and $hasReport))
        $this.Vis('FolderBtn', ($fin -and ($hasReport -or $m.OutDir.Length -gt 0)))
        $this.Vis('CopyBtn', $fin)
        $this.Vis('RestartBtn', ($fin -and $m.NeedsRestart() -and -not $m.Demo))
        $again = ($fin -and ($m.Outcome -ne 'ok') -and ($m.Outcome -ne 'restart') -and (-not $m.CauseForbidsRetry()) -and $m.Action -ne 'Repair')
        $this.Vis('AgainBtn', $again)
        $this.Vis('ForceBtn', ($fin -and $m.Outcome -eq 'failed' -and $m.HasBlockingFinding()))
        $next = $m.NextAction()
        # while Windows must restart, the restart is the next step; the window says what follows when it opens again
        $nextOn = ($fin -and $next.Length -gt 0 -and -not $m.NeedsRestart())
        $this.Vis('NextBtn', $nextOn)
        if ($nextOn) {
            $label = 'Next: Fix Office for me'
            if ($next -eq 'Install') { $label = 'Next: Install Office' }
            if ($this.N['NextBtn'].Content -ne $label) { $this.N['NextBtn'].Content = $label }
        }
        $style = 'BtnPrimary'
        if ($nextOn) { $style = 'BtnGhost' }
        if ($style -ne $this.BackStyle) {
            $this.BackStyle = $style
            $this.N['BackBtn'].Style = $this.Win.FindResource($style)
        }
        $this.Vis('BackBtn', $fin)
    }

    # used by GuiCheck

    # Draws the visible page to a PNG file; returns '' or the error text.
    [string] Snapshot([string]$path, [double]$width, [double]$height) {
        try {
            $root = $this.Win.Content
            $size = New-Object System.Windows.Size($width, $height)
            $root.Measure($size)
            $root.Arrange((New-Object System.Windows.Rect(0, 0, $width, $height)))
            $root.UpdateLayout()
            $fmt = [WpfKit]::TypeOf('System.Windows.Media.PixelFormats')
            $rtb = New-Object System.Windows.Media.Imaging.RenderTargetBitmap([int]$width, [int]$height, 96, 96, $fmt::Pbgra32)
            $rtb.Render($root)
            $enc = New-Object System.Windows.Media.Imaging.PngBitmapEncoder
            $frame = [WpfKit]::TypeOf('System.Windows.Media.Imaging.BitmapFrame')
            $enc.Frames.Add($frame::Create($rtb))
            $fs = [System.IO.File]::Create($path)
            try { $enc.Save($fs) } finally { $fs.Dispose() }
            return ''
        }
        catch { return $_.Exception.Message }
        return ''   # not reached; keeps every code path returning
    }
}

# Opens the window and keeps it alive: one window per user session, a timer that drives the controller,
# and a safety net so a mistake in drawing can never take the running work down with it.
class GuiApp {
    [Ctx] $Ctx
    [WpfView] $View = $null
    [GuiController] $Controller = $null
    [object] $Timer = $null
    [object] $Lock = $null
    [int] $TickFaults = 0

    GuiApp([Ctx]$ctx) {
        $this.Ctx = $ctx
    }

    # Only one window per Windows session. A second copy started by "Restart as administrator" waits a few
    # seconds for the first one to close before it gives up.
    hidden [object] TakeWindowLock() {
        try {
            $m = New-Object System.Threading.Mutex($false, 'Local\OfficeRescue.Window')
            $got = $false
            try { $got = $m.WaitOne(8000) }
            catch [System.Threading.AbandonedMutexException] { $got = $true }
            if ($got) { return $m }
            $m.Dispose()
            return $null
        }
        catch { return [object]'none' }
        return [object]'none'   # not reached; keeps every code path returning
    }

    hidden [void] ReleaseWindowLock() {
        if ($this.Lock -is [System.Threading.Mutex]) {
            try { $this.Lock.ReleaseMutex() } catch { }
            try { $this.Lock.Dispose() } catch { }
        }
        $this.Lock = $null
    }

    [void] OnTick() {
        try {
            $this.Controller.Tick([datetime]::Now)
            $this.TickFaults = 0
        }
        catch {
            $this.TickFaults = $this.TickFaults + 1
            try { $this.View.Fault('Updating the window failed: ' + $_.Exception.Message) } catch { }
            if ($this.TickFaults -ge 30 -and $null -ne $this.Timer) {
                try { $this.Timer.Stop() } catch { }
                try { $this.View.Notify('The window stopped updating', 'The work itself is still running. Close this window and start OfficeRescue again to see it.') } catch { }
            }
        }
    }

    [int] Run() {
        $script = [string]$this.Ctx.ScriptPath
        if ([string]::IsNullOrEmpty($script) -or -not [System.IO.File]::Exists($script)) {
            throw 'OfficeRescue must be started from its .ps1 file: the window runs a second copy of the file as its engine.'
        }
        if (-not [WpfKit]::Load()) { throw ('The window toolkit (WPF) could not be loaded: ' + [WpfKit]::LoadError) }
        # before any window exists, so every window of this process gets OfficeRescue's own taskbar button
        if (-not [TaskbarIdentity]::ForProcess()) { $this.Ctx.Log.Warn('taskbar identity (process): ' + [TaskbarIdentity]::LastError) }
        $this.Lock = $this.TakeWindowLock()
        if ($null -eq $this.Lock) {
            $mb = [WpfKit]::TypeOf('System.Windows.MessageBox')
            [void]$mb::Show('OfficeRescue is already open. Look for its window in the taskbar.', 'OfficeRescue', 'OK', 'Information')
            return [int][ExitCode]::Success
        }
        try {
            $win = [WpfView]::new($this.Ctx)
            $win.Build()
            if (-not [TaskbarIdentity]::ForWindow($win.Win, $script)) { $this.Ctx.Log.Warn('taskbar identity (window): ' + [TaskbarIdentity]::LastError) }
            $ctl = [GuiController]::new($this.Ctx, $win, $script)
            $win.Attach($ctl)
            $this.View = $win
            $this.Controller = $ctl

            $self = $this
            $clock = New-Object System.Windows.Threading.DispatcherTimer
            $clock.Interval = [TimeSpan]::FromMilliseconds(100)
            $tick = { param($sender, $e) $self.OnTick() }.GetNewClosure()
            $clock.Add_Tick($tick)
            $this.Timer = $clock

            $unhandled = {
                param($sender, $e)
                try { $self.View.Fault([string]$e.Exception.Message) } catch { }
                $e.Handled = $true
            }.GetNewClosure()
            $win.Win.Dispatcher.Add_UnhandledException($unhandled)

            $win.ShowHome()
            $clock.Start()
            # the console only exists to catch a start-up failure: once the window is built it is no longer needed
            if ($this.Ctx.HideConsole) { [void][NativeProbe]::ShowConsole($false) }
            [void]$win.Win.ShowDialog()
            return [int][ExitCode]::Success
        }
        finally {
            try { if ($null -ne $this.Timer) { $this.Timer.Stop() } } catch { }
            try { if ($null -ne $this.Controller) { $this.Controller.Dispose() } } catch { }
            $this.ReleaseWindowLock()
        }
        return [int][ExitCode]::Success   # not reached; keeps every code path returning
    }
}

# A window that never asks and never blocks: used by GuiCheck, which plays scripted runs through it.
class CheckView : WpfView {
    [System.Collections.Generic.List[string]] $Notes

    CheckView([Ctx]$ctx) : base($ctx) {
        $this.Notes = [System.Collections.Generic.List[string]]::new()
    }

    [bool] Confirm([string]$title, [string]$text, [string]$yes, [string]$no) {
        $this.Notes.Add('asked: ' + $title)
        return $true
    }

    [void] Notify([string]$title, [string]$text) {
        $this.Notes.Add('told: ' + $title + ' - ' + $text)
    }
}

# -Mode GuiCheck: builds the window without showing it, plays scripted runs through the real engine and
# window code, saves a picture of every page and says what worked. Nothing on the PC is changed.
class GuiCheck {
    [Ctx] $Ctx
    [System.Collections.Generic.List[string]] $Lines
    [int] $Passed = 0
    [int] $Failed = 0
    [string] $Folder = ''

    GuiCheck([Ctx]$ctx) {
        $this.Ctx = $ctx
        $this.Lines = [System.Collections.Generic.List[string]]::new()
    }

    hidden [void] Say([string]$line) {
        $this.Lines.Add($line)
        [Ui]::Line($line, 'Gray')
    }

    hidden [void] Expect([bool]$cond, [string]$what, [string]$why) {
        if ($cond) { $this.Passed = $this.Passed + 1; $this.Say('  ok    ' + $what) }
        else { $this.Failed = $this.Failed + 1; $this.Say('  FAIL  ' + $what + '  -  ' + $why) }
    }

    hidden [void] Picture([CheckView]$view, [string]$name) {
        $path = [EnvUtil]::Join($this.Folder, $name + '.png')
        $err = $view.Snapshot($path, 1020.0, 720.0)
        $this.Expect(($err.Length -eq 0 -and [System.IO.File]::Exists($path)), ('picture ' + $name + '.png'), $err)
    }

    hidden [bool] Play([CheckView]$view, [GuiController]$ctl, [string]$scenario, [bool]$fast, [int]$seconds) {
        $o = [LaunchOptions]::new()
        $o.Action = 'Auto'
        if ($scenario -eq 'Fixes') { $o.Action = 'Repair' }
        $o.Demo = $scenario
        $o.DemoFast = $fast
        $started = $ctl.Launch($o, [datetime]::Now)
        $this.Expect($started, ('demo "' + $scenario + '" starts'), 'the engine could not be started')
        if (-not $started) { return $false }
        $until = [datetime]::Now.AddSeconds($seconds)
        while ($ctl.Running() -and [datetime]::Now -lt $until) {
            $ctl.Tick([datetime]::Now)
            Start-Sleep -Milliseconds 100
        }
        return $true
    }

    hidden [void] RunScenario([CheckView]$view, [GuiController]$ctl, [string]$scenario) {
        $this.Say('')
        $this.Say('Scenario: ' + $scenario)
        if (-not $this.Play($view, $ctl, $scenario, $true, 90)) { return }
        $m = $ctl.Model
        $this.Expect($m.Finished, 'the run ends by itself', 'it was still running after 90 seconds')
        $this.Expect($m.Steps.Count -gt 0, 'the step list is filled', 'no plan event arrived')
        $this.Expect($view.N['StepsPanel'].Children.Count -eq $m.Steps.Count, 'one row is drawn per step', ([string]$view.N['StepsPanel'].Children.Count + ' rows for ' + [string]$m.Steps.Count + ' steps'))
        switch ($scenario) {
            'Success' {
                $this.Expect($m.Outcome -eq 'ok', 'outcome is "ok"', ('outcome was ' + $m.Outcome))
                $this.Expect($view.N['BackBtn'].Visibility -eq 'Visible', 'the Back button is shown', 'not visible')
                $this.Expect($view.N['AgainBtn'].Visibility -ne 'Visible', 'no "Try again" after success', 'it is visible')
                $this.Expect($view.N['ChoiceCard'].Visibility -eq 'Visible', 'what the options did is shown under "Your options"', 'not visible')
                $this.Expect(([string]$view.N['ChoiceText'].Text) -like '*Restore point*', '...including the restore point', ([string]$view.N['ChoiceText'].Text))
            }
            'Quiet' {
                $this.Expect($m.Outcome -eq 'failed', 'outcome is "failed"', ('outcome was ' + $m.Outcome))
                $this.Expect($m.Causes.Count -gt 0, 'the cause is named', 'no cause event arrived')
                $this.Expect($view.N['CausesPanel'].Children.Count -eq $m.Causes.Count, 'the cause card is drawn', 'no card')
                $this.Expect($view.N['AgainBtn'].Visibility -ne 'Visible', '"Try again" is hidden while the cause says retrying will not help', 'it is visible')
            }
            'DiskErrors' {
                $this.Expect($m.Outcome -eq 'failed', 'outcome is "failed"', ('outcome was ' + $m.Outcome))
                $named = $false
                foreach ($c in $m.Causes) { if ($c.Id -eq 'DISK.ERRORS') { $named = $true } }
                $this.Expect($named, 'the disk is named as the cause', 'DISK.ERRORS was not reported')
            }
            'Locked' {
                $this.Expect($m.Outcome -eq 'failed', 'outcome is "failed"', ('outcome was ' + $m.Outcome))
                $this.Expect($m.HasBlockingFinding(), 'a blocking finding arrived', 'none')
                $this.Expect($view.N['ForceBtn'].Visibility -eq 'Visible', 'the "Try anyway" button is shown', 'not visible')
                $this.Expect($view.N['FixCard'].Visibility -eq 'Visible', 'the "can fix" list is shown', 'not visible')
                $this.Expect($view.N['FixList'].Children.Count -eq $m.Offers.Count, 'one tick box per repair offered', ([string]$view.N['FixList'].Children.Count + ' boxes for ' + [string]$m.Offers.Count + ' offers'))
                $this.Expect($view.N['FixBtn'].IsEnabled, 'the fix button can be pressed', 'it is disabled')
            }
            'Fixes' {
                $this.Expect($m.Outcome -eq 'restart', 'outcome is "restart"', ('outcome was ' + $m.Outcome))
                $this.Expect($m.Fixes.Count -eq 3, 'one result per repair', ([string]$m.Fixes.Count + ' results'))
                $this.Expect($view.N['FindingsPanel'].Children.Count -eq ($m.Fixes.Count + 1), 'the results are drawn', ([string]$view.N['FindingsPanel'].Children.Count + ' items'))
                $this.Expect($view.N['RestartBtn'].Visibility -ne 'Visible', 'a demo never offers to restart Windows', 'the restart button is visible')
                $this.Expect($view.N['FixCard'].Visibility -ne 'Visible', 'no "can fix" list after the repairs', 'it is visible')
            }
        }
        $this.Picture($view, ('run-' + $scenario.ToLower()))
        $view.ShowHome()
    }

    [int] Run() {
        $this.Say('OfficeRescue window check (nothing on this PC is changed)')
        $root = [string]$this.Ctx.OutDir
        if ([string]::IsNullOrEmpty($root)) { $root = [System.IO.Path]::GetTempPath() }
        $this.Folder = [EnvUtil]::Join($root, 'gui-check')
        try { [void][System.IO.Directory]::CreateDirectory($this.Folder) } catch { }

        $this.Expect([WpfKit]::Load(), 'the window toolkit (WPF) loads', [WpfKit]::LoadError)
        if (-not [WpfKit]::Loaded) { return $this.Finish() }
        $this.Expect([WpfKit]::IsSta(), 'this PowerShell is single-threaded (STA)', 'start it with -STA')
        if (-not [WpfKit]::IsSta()) { return $this.Finish() }

        # the small pieces of markup
        foreach ($st in @('pending', 'start', 'ok', 'warn', 'fail', 'skip')) {
            $what = 'step row "' + $st + '" parses'
            try { [void][WpfKit]::Parse([GuiXaml]::StepRow($st)); $this.Expect($true, $what, '') }
            catch { $this.Expect($false, $what, $_.Exception.Message) }
        }
        try { [void][WpfKit]::Parse([GuiXaml]::FixRow()); $this.Expect($true, 'the "can fix" row parses', '') }
        catch { $this.Expect($false, 'the "can fix" row parses', $_.Exception.Message) }
        foreach ($tone in @('info', 'warn', 'bad', 'good')) {
            $what = 'finding card "' + $tone + '" parses'
            try { [void][WpfKit]::Parse([GuiXaml]::FindingCard($tone)); $this.Expect($true, $what, '') }
            catch { $this.Expect($false, $what, $_.Exception.Message) }
        }
        try { [void][WpfKit]::Parse([GuiXaml]::CauseCard()); $this.Expect($true, 'cause card parses', '') }
        catch { $this.Expect($false, 'cause card parses', $_.Exception.Message) }

        # the window
        $view = [CheckView]::new($this.Ctx)
        $built = $false
        try { $view.Build(); $built = $true; $this.Expect($true, 'the window builds', '') }
        catch { $this.Expect($false, 'the window builds', $_.Exception.Message) }
        if (-not $built) { return $this.Finish() }

        $ctl = [GuiController]::new($this.Ctx, $view, [string]$this.Ctx.ScriptPath)
        $view.Attach($ctl)
        try {
            $view.ShowHome()
            $o = $view.ReadOptions()
            $this.Expect($o.Problems().Length -eq 0, 'the default choices are valid', ($o.Problems() -join ' '))
            $this.Expect($view.N['AppsPanel'].Children.Count -eq [AppCatalog]::All().Length, 'one tick box per Office app', 'wrong number of boxes')
            $this.Expect($view.N['ProductBox'].Items.Count -gt [Catalog]::All().Length, 'the product list is filled', 'too few items')
            $this.Picture($view, 'home')

            # "More options" shows only what applies to the chosen action
            $view.N['ActDiagnose'].IsChecked = $true
            $view.SyncHome()
            $onlyDeep = ($view.N['OptDeep'].Visibility -eq 'Visible') -and ($view.N['OptPreview'].Visibility -ne 'Visible') -and ($view.N['TemplatePanel'].Visibility -ne 'Visible')
            $this.Expect($onlyDeep, 'the check shows only "Deeper checks" under More options', 'other options are visible')
            $view.N['ActVerify'].IsChecked = $true
            $view.SyncHome()
            $this.Expect($view.N['OptionsCard'].Visibility -ne 'Visible', '"Check and repair my Office" has no More options', 'the card is visible')
            $view.N['ActClean'].IsChecked = $true
            $view.SyncHome()
            $cleanOpts = ($view.N['OptNoEscalate'].Visibility -eq 'Visible') -and ($view.N['OptNoRestore'].Visibility -eq 'Visible') -and ($view.N['OptKeep'].Visibility -ne 'Visible') -and ($view.N['TemplatePanel'].Visibility -ne 'Visible')
            $this.Expect($cleanOpts, 'Remove Office shows only its own options', 'wrong options are visible')

            # the start page reacts to whether Office is on this PC
            $view.OfficeHere = $false
            $view.N['ActVerify'].IsChecked = $true
            $view.SyncHome()
            $this.Expect(($view.N['InstallCard'].Visibility -ne 'Visible') -and (-not $view.N['StartBtn'].IsEnabled), 'no Office: "Check and repair my Office" cannot start', 'it can')
            $this.Expect(([string]$view.N['HomeStatus'].Text) -like '*No Office was found*', '...and says to install it first', ([string]$view.N['HomeStatus'].Text))
            $view.N['ActAuto'].IsChecked = $true
            $view.SyncHome()
            $this.Expect(([string]$view.N['HomeStatus'].Text) -like '*simply installs it*', 'no Office: Fix Office for me says it simply installs it', ([string]$view.N['HomeStatus'].Text))
            $view.OfficeHere = $true
            $view.N['ActVerify'].IsChecked = $true
            $view.SyncHome()
            $appsOnly = ($view.N['InstallCard'].Visibility -eq 'Visible') -and ([string]$view.N['InstallHead'].Text -eq 'Apps to check') -and ($view.N['ProductRow'].Visibility -ne 'Visible') -and ($view.N['LangRow'].Visibility -ne 'Visible')
            $this.Expect($appsOnly, 'with Office: "Check and repair my Office" shows only the apps to check', 'other rows are visible')
            $view.N['ActInstall'].IsChecked = $true
            $view.SyncHome()
            $this.Expect(([string]$view.N['InstallHead'].Text -eq 'What to install') -and ($view.N['ProductRow'].Visibility -eq 'Visible'), '...and Install Office shows the whole card again', 'rows are missing')
            $view.N['ActDiagnose'].IsChecked = $true
            $view.SenseOffice()
            $view.SyncHome()

            $ico = [ShortcutMaker]::EnsureIcon()
            $this.Expect(($ico.Length -gt 0 -and [System.IO.File]::Exists($ico)), 'the shortcut icon can be written', [ShortcutMaker]::LastError)

            $this.Expect([TaskbarIdentity]::Load(), 'the taskbar code compiles', [TaskbarIdentity]::LastError)
            # needs a real desktop session; a build server may not have one, so the answer is reported, not judged
            if ([TaskbarIdentity]::ForWindow($view.Win, [string]$this.Ctx.ScriptPath)) { $this.Say('  info  the window got OfficeRescue''s own taskbar id') }
            else { $this.Say('  info  the taskbar id was not set here: ' + [TaskbarIdentity]::LastError) }

            foreach ($s in @('Success', 'Quiet', 'DiskErrors', 'Locked', 'Fixes')) { $this.RunScenario($view, $ctl, $s) }

            # a live run, stopped half way
            $this.Say('')
            $this.Say('Scenario: a live run that is stopped')
            if ($this.Play($view, $ctl, 'Success', $false, 12)) {
                $this.Expect($ctl.Running(), 'it is still running after 12 seconds', 'it ended early')
                $this.Expect($ctl.Model.HasPulse -or $ctl.Model.ProgressText.Length -gt 0 -or $ctl.Model.PhaseTitle.Length -gt 0, 'live information arrived', 'nothing arrived')
                $live = $ctl.Model.Live([datetime]::Now)
                $this.Say('        status shown: ' + $live.Headline + ' (' + $live.Detail + ')')
                $this.Picture($view, 'run-live')
                $ctl.Stop([datetime]::Now)
                $until = [datetime]::Now.AddSeconds(20)
                while ($ctl.Running() -and [datetime]::Now -lt $until) { $ctl.Tick([datetime]::Now); Start-Sleep -Milliseconds 100 }
                $this.Expect((-not $ctl.Running()), 'the Stop button ends the run', 'it kept running for 20 seconds')
                $this.Expect($ctl.Model.Outcome -eq 'cancelled', 'outcome is "cancelled"', ('outcome was ' + $ctl.Model.Outcome))
                $this.Picture($view, 'run-stopped')
            }
        }
        finally { $ctl.Dispose() }
        foreach ($n in $view.Notes) { $this.Say('  note: ' + $n) }
        return $this.Finish()
    }

    hidden [int] Finish() {
        $this.Say('')
        $this.Say('Window check: ' + [string]$this.Passed + ' passed, ' + [string]$this.Failed + ' failed.')
        $this.Say('Pictures and this text are in: ' + $this.Folder)
        try { [System.IO.File]::WriteAllText([EnvUtil]::Join($this.Folder, 'gui-check.txt'), ($this.Lines.ToArray() -join [Environment]::NewLine), [System.Text.UTF8Encoding]::new($false)) } catch { }
        if ($this.Failed -gt 0) {
            $this.Say('If something failed, send the file gui-check.txt (and the pictures, if you can) to the author.')
            $this.Ctx.ResultMessage = 'The window check found ' + [string]$this.Failed + ' problem(s). See gui-check.txt.'
            return [int][ExitCode]::Failed
        }
        $this.Ctx.ResultMessage = 'The window check passed.'
        return [int][ExitCode]::Success
    }
}

class SelfTest {
    static [int] $Passed = 0
    static [int] $Failed = 0
    # path of the running script file; the pipeline tests start a second copy of it
    static [string] $ScriptPath = ''

    static [void] Check([string]$name, [bool]$ok, [string]$detail) {
        if ($ok) {
            [SelfTest]::Passed = [SelfTest]::Passed + 1
            [Ui]::Line('  [pass] ' + $name, 'Green')
        }
        else {
            [SelfTest]::Failed = [SelfTest]::Failed + 1
            [Ui]::Line('  [FAIL] ' + $name + '   ' + $detail, 'Red')
        }
    }

    static [void] Eq([string]$name, [object]$actual, [object]$expected) {
        $ok = ([string]$actual -ceq [string]$expected)
        [SelfTest]::Check($name, $ok, 'expected [' + [string]$expected + '] but got [' + [string]$actual + ']')
    }

    static [void] Has([string]$name, [string]$text, [string]$needle) {
        $ok = (($null -ne $text) -and $text.Contains($needle))
        [SelfTest]::Check($name, $ok, 'missing [' + $needle + '] in [' + [Fmt]::Trunc($text, 200) + ']')
    }

    static [void] Lacks([string]$name, [string]$text, [string]$needle) {
        $ok = (($null -eq $text) -or (-not $text.Contains($needle)))
        [SelfTest]::Check($name, $ok, 'unexpected [' + $needle + '] in [' + [Fmt]::Trunc($text, 200) + ']')
    }

    static [Redactor] NewRedactor() {
        return [Redactor]::new([string[]]@('alice'), [string[]]@('DESKTOP-Q7XK2'))
    }

    # redaction
    static [void] TestRedactor() {
        [Ui]::Step('Redactor')
        $r = [SelfTest]::NewRedactor()
        $t = $r.Redact('mail bob@contoso.com now')
        [SelfTest]::Has('e-mail replaced by a token', $t, '<EMAIL>')
        [SelfTest]::Lacks('e-mail address removed', $t, 'bob@')
        [SelfTest]::Has('SID replaced', $r.Redact('owner S-1-5-21-1111111111-2222222222-3333333333-1001 ok'), '<SID>')
        [SelfTest]::Has('product-key shape replaced', $r.Redact('key AAAAA-BBBBB-CCCCC-DDDDD-EEEEE ok'), '<KEY>')
        [SelfTest]::Has('UNC path replaced', $r.Redact('\\fileserver\share\docs\a.txt'), '\\<SERVER>\<SHARE>')
        [SelfTest]::Eq('profile folder name replaced', $r.Redact('C:\Users\alice\Desktop\x.xlsx'), 'C:\Users\<USER>\Desktop\x.xlsx')
        [SelfTest]::Eq('Public profile is kept', $r.Redact('C:\Users\Public\Documents'), 'C:\Users\Public\Documents')
        [SelfTest]::Eq('user name as a word replaced', $r.Redact('logged on as alice here'), 'logged on as <USER> here')
        [SelfTest]::Eq('user name inside another word kept', $r.Redact('malice'), 'malice')
        [SelfTest]::Eq('computer name replaced', $r.Redact('host DESKTOP-Q7XK2 up'), 'host <HOST> up')
        [SelfTest]::Has('MAC address replaced', $r.Redact('nic 00-1A-2B-3C-4D-5E'), '<MAC>')
        [SelfTest]::Has('credentials inside a URL replaced', $r.Redact('http://joe:secret@proxy.example'), '<CRED>@')
        [SelfTest]::Has('typed values keep IP addresses (level 1)', $r.Redact('gateway 192.168.1.1'), '192.168.1.1')
        $ip = $r.RedactText('dns 192.168.1.20 and 8.8.8.8')
        [SelfTest]::Eq('free text: IPv4 replaced', $ip, 'dns <IP> and <IP>')
        [SelfTest]::Eq('free text: Office build number is not an IP', $r.RedactText('Office 16.0.17328.20162'), 'Office 16.0.17328.20162')
        [SelfTest]::Has('free text: link-local IPv6 replaced', $r.RedactText('addr fe80::1c2d:3e4f'), '<IP6>')
        [SelfTest]::Has('free text: full IPv6 replaced', $r.RedactText('addr 2001:0db8:85a3:0000:0000:8a2e:0370:7334'), '<IP6>')
        [SelfTest]::Eq('empty string stays empty', $r.RedactText(''), '')
        $u = [Environment]::UserName
        if ($u.Length -ge 3 -and $u -ine 'SYSTEM') {
            $own = [Redactor]::new()
            [SelfTest]::Eq('default redactor removes the real user name', $own.Redact('hello ' + $u + ' there'), 'hello <USER> there')
        }
    }

    # formatting helpers
    static [void] TestFormatting() {
        [Ui]::Step('Formatting helpers')
        [SelfTest]::Eq('Bytes: KB', [Fmt]::Bytes(1536), '1.5 KB')
        [SelfTest]::Eq('Bytes: zero', [Fmt]::Bytes(0), '0.0 B')
        [SelfTest]::Eq('Bytes: GB', [Fmt]::Bytes(3221225472), '3.0 GB')
        [SelfTest]::Eq('Bytes: unknown', [Fmt]::Bytes(-1), 'n/a')
        [SelfTest]::Eq('Dur: hours', [Fmt]::Dur(3725), '1h 02m 05s')
        [SelfTest]::Eq('Dur: minutes', [Fmt]::Dur(65), '1m 05s')
        [SelfTest]::Eq('Dur: seconds', [Fmt]::Dur(5), '5s')
        [SelfTest]::Eq('Trunc: long text', [Fmt]::Trunc('abcdefghij', 8), 'abcde...')
        [SelfTest]::Eq('Trunc: short text', [Fmt]::Trunc('abc', 8), 'abc')
        [SelfTest]::Eq('Trunc: line breaks flattened', [Fmt]::Trunc(("a`r`nb"), 8), 'a  b')
    }

    # command-line quoting
    static [void] TestQuoting() {
        [Ui]::Step('Command-line quoting')
        [SelfTest]::Eq('plain argument untouched', [NativeProc]::Quote('abc'), 'abc')
        [SelfTest]::Eq('empty argument', [NativeProc]::Quote(''), '""')
        [SelfTest]::Eq('space gets quotes', [NativeProc]::Quote('a b'), '"a b"')
        [SelfTest]::Eq('backslashes in the middle are literal', [NativeProc]::Quote('C:\Program Files\x'), '"C:\Program Files\x"')
        [SelfTest]::Eq('trailing backslash is doubled', [NativeProc]::Quote('C:\my dir\'), '"C:\my dir\\"')
        [SelfTest]::Eq('embedded quotes are escaped', [NativeProc]::Quote('say "hi"'), '"say \"hi\""')
        [SelfTest]::Eq('JoinArgs', [NativeProc]::JoinArgs([string[]]@('/configure', 'C:\a b\install.xml')), '/configure "C:\a b\install.xml"')
        [SelfTest]::Eq('JoinArgs of nothing', [NativeProc]::JoinArgs([string[]]@()), '')
    }

    # GUIDs and error codes
    static [void] TestCodes() {
        [Ui]::Step('Windows Installer GUIDs and error codes')
        [SelfTest]::Eq('packed GUID -> product code', [PackedGuid]::Unpack('00006109110000000000000000F01FEC'), '{90160000-0011-0000-0000-0000000FF1CE}')
        [SelfTest]::Eq('product code -> packed GUID', [PackedGuid]::Pack('{90160000-0011-0000-0000-0000000FF1CE}'), '00006109110000000000000000F01FEC')
        [SelfTest]::Eq('second packed vector', [PackedGuid]::Pack('{90160000-007E-0000-0000-0000000FF1CE}'), '00006109E70000000000000000F01FEC')
        [SelfTest]::Eq('round trip', [PackedGuid]::Unpack([PackedGuid]::Pack('{90160000-0016-0000-1000-0000000FF1CE}')), '{90160000-0016-0000-1000-0000000FF1CE}')
        [SelfTest]::Eq('junk is rejected', [PackedGuid]::Unpack('XYZ'), '')

        $d = [Hresult]::Describe('30015-25 (2147500037)')
        [SelfTest]::Has('30015-25 names the family', $d, '30015-25')
        [SelfTest]::Has('2147500037 is E_FAIL', $d, 'E_FAIL')
        [SelfTest]::Has('hex form', [Hresult]::Describe('0x80070005'), 'Access denied')
        [SelfTest]::Has('Windows Installer 1618', [Hresult]::Describe('1618'), 'another installation')
        [SelfTest]::Has('negative decimal form', [Hresult]::Describe('-2147467259'), 'E_FAIL')
        [SelfTest]::Has('unknown code', [Hresult]::Describe('0x8FFFFFFF'), 'not in the local table')
        [SelfTest]::Eq('empty input', [Hresult]::Describe(''), '')

        [SelfTest]::Has('bug check 0x7A', [BugCheckInfo]::Describe('0x0000007a'), 'KERNEL_DATA_INPAGE_ERROR')
        [SelfTest]::Has('bug check 0x124', [BugCheckInfo]::Describe('0x00000124'), 'WHEA')
        [SelfTest]::Eq('unknown bug check', [BugCheckInfo]::Describe('0x12345678'), '')

        $o = [RunOutcome]::new()
        $o.Started = $true
        $o.ExitCode = 0
        [SelfTest]::Check('run outcome: exit 0 is ok', $o.Ok(), '')
        $o.ExitCode = 3010
        [SelfTest]::Check('run outcome: 3010 is ok and needs a restart', ($o.Ok() -and $o.RebootNeeded()), '')
        $o.ExitCode = 1
        [SelfTest]::Check('run outcome: exit 1 is a failure', (-not $o.Ok()), '')
        $o.ExitCode = 0
        $o.Stalled = $true
        [SelfTest]::Check('run outcome: a stalled run is a failure', (-not $o.Ok()), '')
    }

    # product catalog
    static [void] TestCatalog() {
        [Ui]::Step('Product catalog')
        $all = [Catalog]::All()
        [SelfTest]::Check('catalog has products', ($all.Length -ge 15), 'count ' + [string]$all.Length)
        $keys = @{}
        $idsOk = $true
        $dupes = $false
        foreach ($p in $all) {
            if ($keys.ContainsKey($p.Key)) { $dupes = $true }
            $keys[$p.Key] = $true
            if ($p.ProductId -notmatch '^[A-Za-z0-9]+(Retail|Volume)$') { $idsOk = $false }
        }
        [SelfTest]::Check('catalog keys are unique', (-not $dupes), '')
        [SelfTest]::Check('catalog product ids look like ODT ids', $idsOk, '')
        [SelfTest]::Eq('find by key (case-insensitive)', [Catalog]::Find('m365-home').ProductId, 'O365HomePremRetail')
        [SelfTest]::Eq('find by ODT id', [Catalog]::Find('O365ProPlusRetail').Key, 'M365-Enterprise')
        [SelfTest]::Check('unknown name is not found', ($null -eq [Catalog]::Find('NoSuchThing')), '')
        [SelfTest]::Check('blank is not found', ($null -eq [Catalog]::Find('  ')), '')
        $custom = [Catalog]::Find('FooBar2021Retail')
        [SelfTest]::Eq('custom id: family guessed from the id', $custom.Family, '2021')
        [SelfTest]::Check('custom id is marked unverified', (-not $custom.Verified), '')
        [SelfTest]::Eq('level rank 2016', [Catalog]::LevelRank('2016'), 3)
        [SelfTest]::Eq('level rank 2021', [Catalog]::LevelRank('2021'), 5)
        [SelfTest]::Eq('level rank 365', [Catalog]::LevelRank('365'), 7)
    }

    # ODT configuration builder
    static [void] TestPlan() {
        [Ui]::Step('Office Deployment Tool configuration')
        $p = [OfficePlan]::new()
        $p.Product = [Catalog]::Find('M365-Home')
        $p.SourcePath = 'C:\ProgramData\OfficeRescue\Source'
        $p.LogPath = 'C:\ProgramData\OfficeRescue\logs'
        $xml = $p.BuildInstallXml()
        $doc = [System.Xml.XmlDocument]::new()
        $doc.LoadXml($xml)
        $add = $doc.SelectSingleNode('/Configuration/Add')
        $prod = $doc.SelectSingleNode('/Configuration/Add/Product')
        [SelfTest]::Eq('product id', $prod.GetAttribute('ID'), 'O365HomePremRetail')
        [SelfTest]::Eq('default edition is 64-bit', $add.GetAttribute('OfficeClientEdition'), '64')
        [SelfTest]::Eq('source path', $add.GetAttribute('SourcePath'), 'C:\ProgramData\OfficeRescue\Source')
        [SelfTest]::Eq('language follows the OS', $doc.SelectSingleNode('/Configuration/Add/Product/Language').GetAttribute('ID'), 'MatchOS')
        $ex = [string[]]@($p.ExcludedApps())
        [SelfTest]::Eq('one ExcludeApp element per excluded app', $doc.SelectNodes('/Configuration/Add/Product/ExcludeApp').Count, $ex.Length)
        [SelfTest]::Check('Outlook is excluded', ($ex -contains 'Outlook'), '')
        [SelfTest]::Check('OneNote, Access, Publisher, Teams, OneDrive are excluded', (($ex -contains 'OneNote') -and ($ex -contains 'Access') -and ($ex -contains 'Publisher') -and ($ex -contains 'Teams') -and ($ex -contains 'OneDrive')), '')
        [SelfTest]::Check('Word, Excel, PowerPoint are kept', ((-not ($ex -contains 'Word')) -and (-not ($ex -contains 'Excel')) -and (-not ($ex -contains 'PowerPoint'))), '')
        [SelfTest]::Check('new Outlook is excluded on a recent ODT', ($ex -contains 'OutlookForWindows'), '')
        [SelfTest]::Lacks('no UpdatePath (updates come from Microsoft)', $xml, 'UpdatePath')
        [SelfTest]::Eq('EULA accepted', $doc.SelectSingleNode('/Configuration/Display').GetAttribute('AcceptEULA'), 'TRUE')
        [SelfTest]::Eq('display level is Full by default', $doc.SelectSingleNode('/Configuration/Display').GetAttribute('Level'), 'Full')
        [SelfTest]::Check('no RemoveMSI by default', ($null -eq $doc.SelectSingleNode('/Configuration/RemoveMSI')), '')

        $p.OdtBuild = 16000
        $old = [string[]]@($p.ExcludedApps())
        [SelfTest]::Check('older ODT: no OutlookForWindows / Bing entries', ((-not ($old -contains 'OutlookForWindows')) -and (-not ($old -contains 'Bing'))), '')
        $p.OdtBuild = 99999

        $p.Silent = $true
        $p.Edition = '32'
        $p.UpdatesEnabled = $false
        $p.RemoveMsi = $true
        $p.Language = 'en-us'
        $p.KeepApps = [string[]]@('Excel')
        $doc2 = [System.Xml.XmlDocument]::new()
        $doc2.LoadXml($p.BuildInstallXml())
        [SelfTest]::Eq('silent: display level None', $doc2.SelectSingleNode('/Configuration/Display').GetAttribute('Level'), 'None')
        [SelfTest]::Eq('32-bit edition', $doc2.SelectSingleNode('/Configuration/Add').GetAttribute('OfficeClientEdition'), '32')
        [SelfTest]::Eq('updates disabled', $doc2.SelectSingleNode('/Configuration/Updates').GetAttribute('Enabled'), 'FALSE')
        [SelfTest]::Check('RemoveMSI present when asked', ($null -ne $doc2.SelectSingleNode('/Configuration/RemoveMSI')), '')
        [SelfTest]::Eq('fixed language', $doc2.SelectSingleNode('/Configuration/Add/Product/Language').GetAttribute('ID'), 'en-us')
        [SelfTest]::Check('Word is excluded when only Excel is kept', ($null -ne $doc2.SelectSingleNode('/Configuration/Add/Product/ExcludeApp[@ID="Word"]')), '')

        $rx = [System.Xml.XmlDocument]::new()
        $rx.LoadXml([OfficePlan]::BuildRemoveXml('C:\x\logs'))
        [SelfTest]::Eq('remove: Remove All', $rx.SelectSingleNode('/Configuration/Remove').GetAttribute('All'), 'TRUE')
        [SelfTest]::Check('remove: no Add element', ($null -eq $rx.SelectSingleNode('/Configuration/Add')), '')

        [SelfTest]::Eq('ParseApps: names, case and junk', ([OfficePlan]::ParseApps('word, EXCEL ,Bogus,powerpoint') -join ','), 'Word,Excel,PowerPoint')
        [SelfTest]::Eq('ParseApps: empty', [OfficePlan]::ParseApps('').Length, 0)
        [SelfTest]::Eq('ParseApps: duplicates', ([OfficePlan]::ParseApps('Excel,excel') -join ','), 'Excel')
    }

    # Excel template scanner
    static [void] TestTemplateLogic() {
        [Ui]::Step('Excel template scanner (formula analysis)')
        $f = [string[]]@(
            '_xlfn.XLOOKUP(A1,B:B,C:C)',
            'SUM(A1:A3)',
            '_xlfn.TEXTJOIN(",",TRUE,A1:A9)',
            'IF(A1="XLOOKUP(",1,2)',
            "'Sheet 1'!A1+IFERROR(1,2)",
            '_xlfn._xlws.FILTER(A1:A9,B1:B9&gt;0)',
            '_xlfn.LET(x,1,x+1)',
            "'Totals (XLOOKUP)'!A1+1"
        )
        $a = [TemplateScanner]::AnalyzeFormulas($f)
        [SelfTest]::Eq('highest requirement is Excel 2021', $a.MaxRank, 5)
        [SelfTest]::Eq('XLOOKUP counted once (text and sheet names ignored)', $a.Functions['XLOOKUP'], 1)
        [SelfTest]::Eq('XLOOKUP needs 2021', $a.Needs['XLOOKUP'], 5)
        [SelfTest]::Eq('TEXTJOIN needs 2019', $a.Needs['TEXTJOIN'], 4)
        [SelfTest]::Eq('FILTER found behind _xlfn._xlws. and HTML escapes', $a.Needs['FILTER'], 5)
        [SelfTest]::Eq('LET needs 2021', $a.Needs['LET'], 5)
        [SelfTest]::Check('classic functions never raise the requirement', ((-not $a.Needs.ContainsKey('SUM')) -and (-not $a.Needs.ContainsKey('IF')) -and (-not $a.Needs.ContainsKey('IFERROR'))), '')
        [SelfTest]::Eq('LAMBDA needs 2024', [TemplateScanner]::AnalyzeFormulas([string[]]@('_xlfn.LAMBDA(x,x*2)')).MaxRank, 6)
        [SelfTest]::Eq('GROUPBY needs Microsoft 365', [TemplateScanner]::AnalyzeFormulas([string[]]@('GROUPBY(A:A,B:B,SUM)')).MaxRank, 7)
        [SelfTest]::Eq('IFNA needs 2013', [TemplateScanner]::AnalyzeFormulas([string[]]@('IFNA(VLOOKUP(1,A:B,2,0),0)')).MaxRank, 2)
        [SelfTest]::Eq('dotted function names', [TemplateScanner]::AnalyzeFormulas([string[]]@('CEILING.MATH(1.5)')).MaxRank, 2)
        [SelfTest]::Eq('no formulas', [TemplateScanner]::AnalyzeFormulas([string[]]@()).MaxRank, 0)
        [SelfTest]::Eq('level name 5', [FunctionTable]::LevelName(5), 'Excel 2021')
        [SelfTest]::Eq('level name 7', [FunctionTable]::LevelName(7), 'Microsoft 365 only')
        [SelfTest]::Eq('suggested product for 2021 features', [TemplateScanner]::SuggestProduct(5), '2021-HomeBusiness')
        [SelfTest]::Eq('suggested product for 2024 features', [TemplateScanner]::SuggestProduct(6), '2024-Home')
        [SelfTest]::Eq('suggested product for 365-only features', [TemplateScanner]::SuggestProduct(7), 'M365-Home')
    }

    static [void] AddEntry([object]$archive, [string]$entryName, [string]$content) {
        $e = $archive.CreateEntry($entryName)
        $w = [System.IO.StreamWriter]::new($e.Open(), [System.Text.UTF8Encoding]::new($false))
        try { $w.Write($content) } finally { $w.Dispose() }
    }

    static [void] TestTemplateFile() {
        [Ui]::Step('Excel template scanner (reads a real .xlsx package)')
        $zt = [ZipUtil]::ZipFileType()
        if ($null -eq $zt) {
            [SelfTest]::Check('System.IO.Compression.ZipFile is available', $false, 'could not load the assembly')
            return
        }
        $tmpDir = [System.IO.Path]::GetTempPath()
        $good = [System.IO.Path]::Combine($tmpDir, 'officerescue-selftest-' + [guid]::NewGuid().ToString('N') + '.xlsx')
        $bad = [System.IO.Path]::Combine($tmpDir, 'officerescue-selftest-' + [guid]::NewGuid().ToString('N') + '.xlsx')
        $big = [System.IO.Path]::Combine($tmpDir, 'officerescue-selftest-' + [guid]::NewGuid().ToString('N') + '.xlsx')
        try {
            $za = $zt::Open($good, 'Create')
            try {
                [SelfTest]::AddEntry($za, 'xl/workbook.xml', '<workbook><definedNames><definedName name="fn">_xlfn.LAMBDA(x,x*2)</definedName></definedNames></workbook>')
                [SelfTest]::AddEntry($za, 'xl/worksheets/sheet1.xml', '<worksheet><sheetData><row r="1"><c r="A1" cm="1"><f>_xlfn.XLOOKUP(1,A:A,B:B)</f><v>1</v></c><c r="B1"><f t="array" ref="B1">SUM(A1:A3)</f></c></row></sheetData></worksheet>')
                [SelfTest]::AddEntry($za, 'xl/worksheets/sheet2.xml', '<worksheet><sheetData/><conditionalFormatting><cfRule type="expression"><formula>_xlfn.IFS(A1&gt;1,1,TRUE,2)</formula></cfRule></conditionalFormatting></worksheet>')
                [SelfTest]::AddEntry($za, 'xl/vbaProject.bin', 'x')
            }
            finally { $za.Dispose() }
            $res = [TemplateScanner]::Scan($good)
            [SelfTest]::Check('workbook is read', [bool]$res.Ok, [string]$res.Error)
            [SelfTest]::Eq('worksheets found', $res.Sheets, 2)
            [SelfTest]::Eq('formulas found (sheets, conditional formats, defined names)', $res.Formulas, 4)
            [SelfTest]::Eq('dynamic-array cells found', $res.DynamicCells, 1)
            [SelfTest]::Eq('minimum level is Excel 2024 (LAMBDA)', $res.MaxRank, 6)
            [SelfTest]::Check('macros detected', [bool]$res.Macros, '')
            $lines = [string[]]@([TemplateScanner]::Lines($res, 'sample.xlsx'))
            [SelfTest]::Has('report names the minimum edition', ($lines -join "`n"), 'Excel 2024')

            # a sheet of about 10 million characters is read in pieces: every formula counted once, none lost
            $sb = [System.Text.StringBuilder]::new()
            [void]$sb.Append('<worksheet><sheetData><row r="1">')
            $filler = ('<c r="Z1"><v>123456789</v></c>' * 170)
            for ($i = 0; $i -lt 2000; $i++) { [void]$sb.Append('<c r="A1" cm="1"><f>_xlfn.XLOOKUP(' + [string]$i + ',A:A,B:B)</f><v>1</v></c>').Append($filler) }
            [void]$sb.Append('</row></sheetData></worksheet>')
            $za = $zt::Open($big, 'Create')
            try { [SelfTest]::AddEntry($za, 'xl/worksheets/sheet1.xml', $sb.ToString()) } finally { $za.Dispose() }
            $res4 = [TemplateScanner]::Scan($big)
            [SelfTest]::Check('a large sheet is read', [bool]$res4.Ok, [string]$res4.Error)
            [SelfTest]::Eq('...every formula in it is counted exactly once', $res4.Formulas, 2000)
            [SelfTest]::Eq('...and every dynamic-array cell', $res4.DynamicCells, 2000)
            [SelfTest]::Check('...and it is not reported as cut short', (-not [bool]$res4.Partial), '')

            [System.IO.File]::WriteAllText($bad, 'this is not a zip file')
            $res2 = [TemplateScanner]::Scan($bad)
            [SelfTest]::Check('a corrupt file is reported, not thrown', ((-not [bool]$res2.Ok) -and ([string]$res2.Error).Length -gt 0), '')
            $res3 = [TemplateScanner]::Scan('Z:\definitely\missing\file.xlsx')
            [SelfTest]::Check('a missing file is reported', ((-not [bool]$res3.Ok) -and ([string]$res3.Error).Length -gt 0), '')
        }
        finally {
            foreach ($p in @($good, $bad, $big)) {
                try { if ([System.IO.File]::Exists($p)) { [System.IO.File]::Delete($p) } } catch { }
            }
        }
    }

    # report, redaction at the boundary, hypotheses
    static [Ctx] NewCtx() {
        $c = [Ctx]::new()
        $red = [SelfTest]::NewRedactor()
        $c.Redactor = $red
        $c.Report = [Report]::new($red)
        $c.Version = '9.9.9'
        return $c
    }

    static [void] TestReport() {
        [Ui]::Step('Report and ranking of root causes')
        $c = [SelfTest]::NewCtx()
        $rep = $c.Report
        $rep.AddFact('Sys', 'profile', 'C:\Users\alice\x')
        $rep.AddText('Net', 'dns', 'resolver 10.1.2.3 asked by alice')
        [void]$rep.Add('T.WARN', 'Test', [Severity]::Warn, 'warn title for alice', 'detail', 'remedy')
        [void]$rep.Add('T.BLOCK', 'Test', [Severity]::Fail, 'blocking title', 'detail 10.9.8.7', 'remedy', $true)
        [void]$rep.Add('T.OK', 'Test', [Severity]::Pass, 'fine', '', '')
        $rep.AddExcerpt('log', [string[]]@('error from alice at 10.1.1.1'))
        [SelfTest]::Eq('count of warnings', $rep.Count([Severity]::Warn), 1)
        [SelfTest]::Eq('count of passes', $rep.Count([Severity]::Pass), 1)
        [SelfTest]::Eq('one blocker (a blocking WARN would not count)', @($rep.Blockers()).Count, 1)
        [SelfTest]::Check('Has() matches an id prefix', ($rep.Has('T.') -and (-not $rep.Has('X.'))), '')

        $h = [Hypothesis]::new()
        $h.Id = 'H-TEST'
        $h.Title = 'test cause'
        $h.Score = 77
        $h.Evidence = [string[]]@('evidence line')
        $h.Plan = 'do the thing'
        $meta = [ordered]@{ 'next step' = 'do X' }
        $text = $rep.ToText(@($h), '9.9.9', $meta)
        [SelfTest]::Has('text: version', $text, 'v9.9.9')
        [SelfTest]::Has('text: summary line', $text, 'SUMMARY')
        [SelfTest]::Has('text: blocking flag', $text, '[blocks install]')
        [SelfTest]::Has('text: hypotheses section', $text, 'LIKELY ROOT CAUSES')
        [SelfTest]::Has('text: meta line', $text, 'next step: do X')
        [SelfTest]::Lacks('text: user name is gone everywhere', $text, 'alice')
        [SelfTest]::Check('text: no IP address survives', ((-not $text.Contains('10.1.2.3')) -and (-not $text.Contains('10.9.8.7')) -and (-not $text.Contains('10.1.1.1'))), '')

        $json = $rep.ToJson(@($h), '9.9.9', [ordered]@{ mode = 'SelfTest' })
        $obj = $json | ConvertFrom-Json
        [SelfTest]::Eq('json: tool', $obj.tool, 'OfficeRescue')
        [SelfTest]::Eq('json: number of findings', @($obj.findings).Count, 3)
        [SelfTest]::Eq('json: hypothesis score', $obj.hypotheses[0].score, 77)
        [SelfTest]::Lacks('json: user name is gone', $json, 'alice')
    }

    static [void] TestDiagnoser() {
        [Ui]::Step('Diagnoser')
        $c = [SelfTest]::NewCtx()
        $state = [OfficeState]::new($c)
        $d = [Diagnoser]::new($c, $state)

        $all = @($d.Build($false))
        $quick = @($d.Build($true))
        $names = @{}
        foreach ($k in $all) { $names[[string]$k.Name] = $true }
        [SelfTest]::Eq('number of checks', $all.Count, 15)
        [SelfTest]::Check('check names are unique', ($names.Count -eq $all.Count), '')
        $allQuick = $true
        foreach ($k in $quick) { if (-not $k.Quick) { $allQuick = $false } }
        [SelfTest]::Check('preflight runs only quick checks', ($allQuick -and $quick.Count -ge 2 -and $quick.Count -lt $all.Count), 'quick checks: ' + [string]$quick.Count)

        [void]$c.Report.Add('OFFICE.ARP.BROKEN', 'Office', [Severity]::Fail, 'broken uninstall entry', '', '')
        [void]$c.Report.Add('OFFICE.C2R.CLIENT.MISSING', 'Office', [Severity]::Fail, 'client missing', '', '')
        [void]$c.Report.Add('NET.CLOCK', 'Network', [Severity]::Info, 'informational only', '', '')
        $hyps = @($d.Hypotheses())
        [SelfTest]::Eq('top cause: leftovers', $hyps[0].Id, 'H-REMNANTS')
        [SelfTest]::Eq('score adds the rule weights', $hyps[0].Score, 80)
        $netSeen = $false
        foreach ($x in $hyps) { if ($x.Id -eq 'H-NETWORK') { $netSeen = $true } }
        [SelfTest]::Check('informational findings do not count as evidence', (-not $netSeen), '')
        [SelfTest]::Has('advice without blockers and without Office', $d.Recommend($hyps), 'No Office is installed')

        [void]$c.Report.Add('PEND.REBOOT', 'Pending', [Severity]::Fail, 'restart pending', '', '', $true)
        [SelfTest]::Has('advice with a blocker', $d.Recommend(@($d.Hypotheses())), 'blocks install')
    }

    # the safety allow-lists
    static [void] TestSafety() {
        [Ui]::Step('Deletion allow-lists (the Cleaner must never touch anything else)')
        $reg = [System.Collections.Generic.List[string]]::new()
        $okKeys = [string[]]@(
            'SOFTWARE\Microsoft\Office\ClickToRun',
            'SOFTWARE\Microsoft\Office\ClickToRun\Configuration',
            'SOFTWARE\Microsoft\AppVISV',
            'SOFTWARE\Classes\Installer\Products\00006109110000000000000000F01FEC',
            'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\O365HomePremRetail - en-us'
        )
        foreach ($k in $okKeys) { [SelfTest]::Check('registry allowed: ' + $k, [RegEdit]::Allowed($k), '') }
        $badKeys = [string[]]@(
            '',
            'SOFTWARE',
            'SOFTWARE\Microsoft',
            'SOFTWARE\Microsoft\Windows NT\CurrentVersion',
            'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall',
            'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\',
            'SOFTWARE\Classes\Installer\Products',
            'SOFTWARE\Classes\Installer\Products\',
            'SOFTWARE\Microsoft\Office\ClickToRunEvil',
            'SOFTWARE\Microsoft\Office\ClickToRun\..\..\..\Windows',
            'SOFTWARE\Microsoft\Office\ClickToRun\*'
        )
        foreach ($k in $badKeys) { [SelfTest]::Check('registry refused: [' + $k + ']', (-not [RegEdit]::Allowed($k)), '') }

        if (-not [EnvUtil]::OnWindows()) {
            [Ui]::Info('(folder allow-list tests need Windows paths and are skipped here)')
            return
        }
        $c = [SelfTest]::NewCtx()
        $c.WorkDir = 'C:\ProgramData\OfficeRescue'
        $pf = [EnvUtil]::Get('ProgramFiles')
        [SelfTest]::Check('folder refused: Windows folder', (-not [FsClean]::Allowed('C:\Windows\System32', $c)), '')
        [SelfTest]::Check('folder refused: drive root', (-not [FsClean]::Allowed('C:\', $c)), '')
        [SelfTest]::Check('folder refused: user documents', (-not [FsClean]::Allowed('C:\Users\Public\Documents', $c)), '')
        [SelfTest]::Check('folder refused: look-alike of the work folder', (-not [FsClean]::Allowed('C:\ProgramData\OfficeRescue-Other', $c)), '')
        [SelfTest]::Check('folder refused: path traversal out of the work folder', (-not [FsClean]::Allowed('C:\ProgramData\OfficeRescue\..\..\Windows', $c)), '')
        [SelfTest]::Check('folder allowed: inside the work folder', [FsClean]::Allowed('C:\ProgramData\OfficeRescue\Source', $c), '')
        if ($pf) {
            [SelfTest]::Check('folder allowed: Program Files\Microsoft Office', [FsClean]::Allowed([EnvUtil]::Join($pf, 'Microsoft Office\root'), $c), '')
            [SelfTest]::Check('folder refused: another Program Files vendor', (-not [FsClean]::Allowed([EnvUtil]::Join($pf, 'Some Vendor'), $c)), '')
        }
        $c.WorkDir = 'C:\Temp'
        [SelfTest]::Check('a work folder that is not clearly ours is not trusted', (-not [FsClean]::Allowed('C:\Temp\anything', $c)), '')
    }

    # the work folder: only a folder that no other account can change is used (see WorkFolder)
    static [void] TestWorkFolder() {
        [Ui]::Step('Work folder: only a folder that other accounts cannot change is used')
        $me = 'S-1-5-21-1111111111-2222222222-3333333333-1001'
        $t = [WorkFolder]::TrustedSids($me)
        $admins = 'Allow;S-1-5-32-544;2032127'
        $system = 'Allow;S-1-5-18;2032127'
        [SelfTest]::Eq('owned by Administrators, only Administrators and SYSTEM can change it', [WorkFolder]::Problem('S-1-5-32-544', [string[]]@($admins, $system), $false, $t), '')
        [SelfTest]::Eq('owned by SYSTEM is fine', [WorkFolder]::Problem('S-1-5-18', [string[]]@($admins), $false, $t), '')
        [SelfTest]::Eq('owned by the account OfficeRescue runs as is fine', [WorkFolder]::Problem($me, [string[]]@($admins), $false, $t), '')
        [SelfTest]::Has('owned by another account is refused', [WorkFolder]::Problem('S-1-5-21-9-9-9-1002', [string[]]@($admins), $false, $t), 'belongs to another account')
        [SelfTest]::Eq('Users may read and run', [WorkFolder]::Problem('S-1-5-32-544', [string[]]@($admins, 'Allow;S-1-5-32-545;1179817'), $false, $t), '')
        [SelfTest]::Has('Users may not add files', [WorkFolder]::Problem('S-1-5-32-544', [string[]]@($admins, 'Allow;S-1-5-32-545;2'), $false, $t), 'another account can change it')
        [SelfTest]::Has('Authenticated Users may not add folders (the ProgramData default)', [WorkFolder]::Problem('S-1-5-32-544', [string[]]@('Allow;S-1-5-11;4'), $false, $t), 'S-1-5-11')
        [SelfTest]::Has('CREATOR OWNER with full control is refused', [WorkFolder]::Problem('S-1-5-32-544', [string[]]@('Allow;S-1-3-0;268435456'), $false, $t), 'S-1-3-0')
        [SelfTest]::Has('Everyone with Modify is refused', [WorkFolder]::Problem('S-1-5-32-544', [string[]]@('Allow;S-1-1-0;1245631'), $false, $t), 'S-1-1-0')
        [SelfTest]::Eq('an entry that denies writing is not a problem', [WorkFolder]::Problem('S-1-5-32-544', [string[]]@($admins, 'Deny;S-1-1-0;278'), $false, $t), '')
        [SelfTest]::Has('a link to another place is refused', [WorkFolder]::Problem('S-1-5-32-544', [string[]]@($admins), $true, $t), 'link')
        [SelfTest]::Has('an owner that cannot be read is refused', [WorkFolder]::Problem('', [string[]]@($admins), $false, $t), 'owner')
        [SelfTest]::Has('a permission that cannot be read is refused', [WorkFolder]::Problem('S-1-5-32-544', [string[]]@('garbage'), $false, $t), 'could not be read')

        if (-not ([EnvUtil]::OnWindows() -and [WorkFolder]::IsAdmin())) {
            [Ui]::Info('(the tests on real folders need Windows and administrator rights and are skipped here)')
            return
        }
        $base = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(), 'officerescue-wf-' + [guid]::NewGuid().ToString('N'))
        try {
            [void][System.IO.Directory]::CreateDirectory($base)
            $self = [WorkFolder]::TrustedSids([WorkFolder]::CurrentSid())
            $fresh = [System.IO.Path]::Combine($base, 'OfficeRescue')
            [SelfTest]::Eq('a new folder is made', [WorkFolder]::CreateSecure($fresh), '')
            [SelfTest]::Eq('...and nobody else can change it', [WorkFolder]::Check($fresh, $self), '')
            $sec = [WorkFolder]::Read($fresh)
            [SelfTest]::Eq('...it has exactly two permission entries', $sec.Aces.Length, 2)
            if ([System.IO.Directory]::Exists($fresh)) {
                [System.IO.File]::WriteAllText([System.IO.Path]::Combine($fresh, 'install.xml'), 'x')
                [SelfTest]::Eq('...files made inside it by OfficeRescue are fine', [WorkFolder]::Check($fresh, $self), '')
            }

            $open = [System.IO.Path]::Combine($base, 'Open\OfficeRescue')
            [void][System.IO.Directory]::CreateDirectory($open)
            $r = [NativeProc]::Run([NativeProc]::Sys32('icacls.exe'), @($open, '/grant', '*S-1-5-32-545:(OI)(CI)M'), 30)
            [SelfTest]::Check('a folder that Users can change is recognised', ([WorkFolder]::Check($open, $self)).Contains('S-1-5-32-545'), $r.Combined())
            $res = [WorkFolder]::Prepare($open)
            [SelfTest]::Eq('...it is replaced by a safe one', [string]$res.Problem, '')
            [SelfTest]::Eq('...at the same place', [string]$res.Path, $open)
            [SelfTest]::Eq('...which nobody else can change', [WorkFolder]::Check($open, $self), '')
            $aside = @([System.IO.Directory]::GetDirectories([System.IO.Path]::GetDirectoryName($open), 'OfficeRescue.untrusted-*'))
            [SelfTest]::Eq('...and the old one is kept aside, untouched', $aside.Count, 1)
            [SelfTest]::Check('...and the reason is noted', ($res.Notes.Count -ge 1), '')

            $linked = [System.IO.Path]::Combine($base, 'Linked\OfficeRescue')
            [void][System.IO.Directory]::CreateDirectory($linked)
            $target = [System.IO.Path]::Combine($base, 'Target')
            [void][System.IO.Directory]::CreateDirectory($target)
            $j = [NativeProc]::Run([NativeProc]::Sys32('cmd.exe'), @('/c', 'mklink', '/J', [System.IO.Path]::Combine($linked, 'odt'), $target), 30)
            if ($j.Ok()) {
                [SelfTest]::Has('a link inside the work folder is recognised', [WorkFolder]::Check($linked, $self), 'link')
                try { [System.IO.Directory]::Delete([System.IO.Path]::Combine($linked, 'odt')) } catch { }
            }
            else { [Ui]::Info('(could not make a test link: ' + $j.Combined() + ')') }
            [SelfTest]::Check('...and the folder it pointed to was not touched', [System.IO.Directory]::Exists($target), '')
        }
        finally {
            try { [void][NativeProc]::Run([NativeProc]::Sys32('icacls.exe'), @($base, '/reset', '/t', '/c', '/q'), 60) } catch { }
            try { if ([System.IO.Directory]::Exists($base)) { [System.IO.Directory]::Delete($base, $true) } } catch { }
        }
    }

    # what gets installed when the person lets OfficeRescue choose
    static [void] TestChoices() {
        [Ui]::Step('Choices: product, 32 or 64-bit, app names')
        [SelfTest]::Eq('64-bit on a normal 64-bit PC', [Installer]::ChooseEdition('Auto', $true, 8.0, ''), '64')
        [SelfTest]::Eq('32-bit on 32-bit Windows', [Installer]::ChooseEdition('Auto', $false, 8.0, ''), '32')
        [SelfTest]::Eq('32-bit when the Office still installed is 32-bit', [Installer]::ChooseEdition('Auto', $true, 16.0, 'x86'), '32')
        [SelfTest]::Eq('64-bit when the Office still installed is 64-bit, even with little memory', [Installer]::ChooseEdition('Auto', $true, 2.0, 'x64'), '64')
        [SelfTest]::Eq('32-bit with little memory and no Office', [Installer]::ChooseEdition('Auto', $true, 2.0, ''), '32')
        [SelfTest]::Eq('the person''s choice wins (x86)', [Installer]::ChooseEdition('x86', $true, 16.0, 'x64'), '32')
        [SelfTest]::Eq('the person''s choice wins (x64)', [Installer]::ChooseEdition('x64', $true, 2.0, 'x86'), '64')
        [SelfTest]::Eq('unknown memory counts as enough', [Installer]::ChooseEdition('', $true, 0.0, ''), '64')

        [SelfTest]::Eq('owned: a one-time-purchase suite is found', [Catalog]::Owned([string[]]@('HomeStudent2021Retail')), '2021-Home')
        [SelfTest]::Eq('owned: the suite counts before Visio and language packs', [Catalog]::Owned([string[]]@('VisioPro2021Retail', 'LanguagePack', 'HomeBusiness2024Retail')), '2024-HomeBusiness')
        [SelfTest]::Eq('owned: the suite counts before a single app', [Catalog]::Owned([string[]]@('Excel2021Retail', 'Professional2021Retail')), '2021-Pro')
        [SelfTest]::Eq('owned: a single app alone is found', [Catalog]::Owned([string[]]@('Word2024Retail')), '2024-Word')
        [SelfTest]::Eq('owned: Microsoft 365 is found', [Catalog]::Owned([string[]]@('O365HomePremRetail')), 'M365-Home')
        [SelfTest]::Eq('owned: an id that is not in the catalog is not guessed', [Catalog]::Owned([string[]]@('HomeStudentRetail', 'OneNoteFreeRetail')), '')
        [SelfTest]::Eq('owned: nothing', [Catalog]::Owned([string[]]@()), '')

        [SelfTest]::Eq('ids are read from the registry text', ([OwnedOffice]::Parse('HomeStudent2021Retail, VisioPro2021Retail,,') -join '|'), 'HomeStudent2021Retail|VisioPro2021Retail')
        [SelfTest]::Eq('...a comment line is ignored', ([OwnedOffice]::Parse("# removed on 2026-12-15`r`nHomeBusiness2021Retail`r`n") -join '|'), 'HomeBusiness2021Retail')
        [SelfTest]::Eq('...junk is dropped', ([OwnedOffice]::Parse('Home Student;2021, <x>, Word2024Retail') -join '|'), 'Word2024Retail')
        $o = [OwnedOffice]::new()
        [SelfTest]::Eq('nothing known: Microsoft 365', $o.Choice(), 'M365-Home')
        [SelfTest]::Eq('...and no source', $o.ChoiceSource(), '')
        $o.Removed = [string[]]@('HomeStudent2021Retail')
        [SelfTest]::Eq('after a removal (and a restart): the same product again', $o.Choice(), '2021-Home')
        [SelfTest]::Eq('...from the note OfficeRescue kept', $o.ChoiceSource(), 'removed')
        $o.Installed = [string[]]@('O365HomePremRetail', 'VisioProRetail')
        [SelfTest]::Eq('what is installed now comes first', $o.Choice(), 'M365-Home')
        [SelfTest]::Eq('...and is named as installed', $o.ChoiceSource(), 'installed')
        [SelfTest]::Eq('Visio is noticed among the installed products', ($o.InstalledAddOns() -join ','), 'Visio')
        $dir = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(), 'officerescue-owned-' + [guid]::NewGuid().ToString('N'))
        try {
            [void][System.IO.Directory]::CreateDirectory($dir)
            [OwnedOffice]::Remember($dir, [string[]]@('HomeBusiness2021Retail', 'LanguagePack'))
            $back = [OwnedOffice]::Read($dir)
            [SelfTest]::Eq('the note of removed products is read back', ($back.Removed -join '|'), 'HomeBusiness2021Retail|LanguagePack')
        }
        finally { try { [System.IO.Directory]::Delete($dir, $true) } catch { } }

        $pl = [OfficePlan]::new()
        $pl.Language = 'en-us, english, fr-fr'
        [SelfTest]::Eq('a word that is not a language code is left out', ($pl.Languages() -join ','), 'en-us,fr-fr')
        [SelfTest]::Eq('...and is reported', ($pl.IgnoredLanguages() -join ','), 'english')
        [SelfTest]::Eq('the window accepts the same codes as the engine', ([LaunchOptions]::new()).Problems().Length, 0)
        $lo = [LaunchOptions]::new()
        $lo.Language = 'zh-hans-cn-x'
        [SelfTest]::Check('...and refuses a code the engine would leave out', ($lo.Problems().Length -ge 1), '')

        [SelfTest]::Eq('program names become app names', ([ProcUtil]::Friendly([string[]]@('WINWORD', 'excel', 'POWERPNT', 'ONENOTE', 'ONENOTEM')) -join ', '), 'Word, Excel, PowerPoint, OneNote')
        [SelfTest]::Eq('...an unknown name is kept', ([ProcUtil]::Friendly([string[]]@('Something')) -join ', '), 'Something')
    }

    # the installed layout: reports stay out of Program Files, and the shortcut points at the launcher
    static [void] TestInstalledLayout() {
        [Ui]::Step('Installed layout (Program Files)')
        $names = @('ProgramFiles', 'ProgramFiles(x86)', 'ProgramW6432')
        $saved = @{}
        foreach ($n in $names) { $saved[$n] = [Environment]::GetEnvironmentVariable($n) }
        $tmp = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(), 'officerescue-layout-test-' + [guid]::NewGuid().ToString('N'))
        try {
            $pf = [System.IO.Path]::Combine($tmp, 'Program Files')
            $pf86 = [System.IO.Path]::Combine($tmp, 'Program Files (x86)')
            [Environment]::SetEnvironmentVariable('ProgramFiles', $pf)
            [Environment]::SetEnvironmentVariable('ProgramFiles(x86)', $pf86)
            [Environment]::SetEnvironmentVariable('ProgramW6432', $null)

            $app = [System.IO.Path]::Combine($pf, 'OfficeRescue')
            [SelfTest]::Check('a folder in Program Files is recognised', [FsUtil]::IsUnderProgramFiles($app), '')
            [SelfTest]::Check('...also in Program Files (x86)', [FsUtil]::IsUnderProgramFiles([System.IO.Path]::Combine($pf86, 'OfficeRescue')), '')
            [SelfTest]::Check('...whatever the capitals', [FsUtil]::IsUnderProgramFiles($app.ToUpperInvariant()), '')
            [SelfTest]::Check('a look-alike folder name is not Program Files', (-not [FsUtil]::IsUnderProgramFiles($pf + ' Tools')), '')
            [SelfTest]::Check('a path that climbs out of Program Files is not Program Files', (-not [FsUtil]::IsUnderProgramFiles([System.IO.Path]::Combine($pf, '..', 'elsewhere'))), '')
            [SelfTest]::Check('a folder somewhere else is not Program Files', (-not [FsUtil]::IsUnderProgramFiles([System.IO.Path]::Combine($tmp, 'Tools', 'OfficeRescue'))), '')
            [SelfTest]::Check('an empty path is not Program Files', (-not [FsUtil]::IsUnderProgramFiles('')), '')

            $c = [SelfTest]::NewCtx()
            $c.ScriptDir = $app
            $inApp = @([App]::OutDirCandidates($c, '') | Where-Object { $_.StartsWith($app, [System.StringComparison]::OrdinalIgnoreCase) })
            [SelfTest]::Eq('installed copy: reports are not written next to the program', $inApp.Count, 0)
            [SelfTest]::Check('installed copy: other folders are still offered', ([App]::OutDirCandidates($c, '').Count -ge 1), '')
            $c.ScriptDir = [System.IO.Path]::Combine($tmp, 'Tools', 'OfficeRescue')
            [SelfTest]::Eq('a copy in an ordinary folder keeps its reports beside itself', [App]::OutDirCandidates($c, '')[0], [System.IO.Path]::Combine($c.ScriptDir, 'OfficeRescue-Reports'))
            $c.ScriptDir = $app
            $asked = [System.IO.Path]::Combine($tmp, 'chosen')
            [SelfTest]::Eq('a folder the person asked for is used as it is', [App]::OutDirCandidates($c, $asked)[0], $asked)

            [void][System.IO.Directory]::CreateDirectory($app)
            $script = [System.IO.Path]::Combine($app, 'OfficeRescue.ps1')
            [System.IO.File]::WriteAllText($script, '# test')
            [SelfTest]::Eq('no launcher next to the script', [ShortcutMaker]::LauncherExe($script), '')
            [System.IO.File]::WriteAllText([System.IO.Path]::Combine($app, 'OfficeRescue.exe'), 'x')
            [SelfTest]::Eq('the launcher next to the script is found', [ShortcutMaker]::LauncherExe($script), [System.IO.Path]::Combine($app, 'OfficeRescue.exe'))
            [SelfTest]::Eq('no script path, no launcher', [ShortcutMaker]::LauncherExe(''), '')
        }
        finally {
            foreach ($n in $names) { [Environment]::SetEnvironmentVariable($n, $saved[$n]) }
            try { if ([System.IO.Directory]::Exists($tmp)) { [System.IO.Directory]::Delete($tmp, $true) } } catch { }
        }
    }

    static [object] Found([string]$id, [Severity]$sev) {
        return [Finding]::new($id, 'Test', $sev, ('title of ' + $id), '', '', $false)
    }

    # repairs: what is offered for what, in which order, and the pure helpers behind the repairs
    static [void] TestRepairs() {
        [Ui]::Step('Repairs: what OfficeRescue offers to fix, and how it reads the tools it runs')
        $ids = [RepairCatalog]::Ids()
        [SelfTest]::Eq('repair ids are unique', @($ids | Select-Object -Unique).Count, $ids.Length)
        $complete = $true
        foreach ($r in [RepairCatalog]::All()) {
            if ($r.Title.Length -lt 5 -or $r.What.Length -lt 20 -or $r.Time.Length -lt 3 -or $r.Minutes -lt 1) { $complete = $false }
        }
        [SelfTest]::Check('every repair says what it does and how long it takes', $complete, '')
        [SelfTest]::Eq('ids are found whatever the case', ([RepairCatalog]::Find('winhealth')).Id, 'WINHEALTH')
        $unknown = [System.Collections.Generic.List[string]]::new()
        $parsed = [RepairCatalog]::Parse('space, WINHEALTH;dns,,nonsense SPACE', $unknown)
        [SelfTest]::Eq('the chosen repairs run in catalog order, each once', ($parsed -join ','), 'DNS,SPACE,WINHEALTH')
        [SelfTest]::Eq('an unknown name is reported', ($unknown.ToArray() -join ','), 'nonsense')
        [SelfTest]::Eq('Online Repair replaces Quick Repair when both are ticked', (([RepairCatalog]::Parse('OFFICEQUICK,OFFICEONLINE', $null)) -join ','), 'OFFICEONLINE')
        [SelfTest]::Eq('nothing chosen is nothing to run', ([RepairCatalog]::Parse('', $null)).Length, 0)

        $f = [object[]]@([SelfTest]::Found('SVC.MSI.DISABLED', [Severity]::Critical), [SelfTest]::Found('NET.CLOCK', [Severity]::Info), [SelfTest]::Found('INT.DISM', [Severity]::Fail), [SelfTest]::Found('NET.PROXY.DEAD', [Severity]::Fail))
        $offers = [RepairCatalog]::Offers($f, '', 'Diagnose', $false, -1, -1)
        $got = @($offers | ForEach-Object { $_.Id }) -join ','
        [SelfTest]::Eq('the findings decide the offers, in run order', $got, 'SERVICES,PROXY,WINHEALTH')
        [SelfTest]::Has('an offer says which problem it answers', $offers[0].Reason, 'title of SVC.MSI.DISABLED')
        [SelfTest]::Check('a problem the repair answers is ticked', $offers[0].Ticked, '')
        [SelfTest]::Lacks('an informational finding asks for nothing', $got, 'CLOCK')
        $managed = @([RepairCatalog]::Offers($f, '', 'Diagnose', $true, -1, -1) | ForEach-Object { $_.Id }) -join ','
        [SelfTest]::Lacks('a work or school PC is not offered a proxy change', $managed, 'PROXY')
        [SelfTest]::Has('...but still gets the rest', $managed, 'WINHEALTH')
        $space = @([RepairCatalog]::Offers([object[]]@(), '', 'Diagnose', $false, 3221225472, 50))
        [SelfTest]::Eq('3 GB of old temporary files is offered, without a finding', $space.Count, 1)
        [SelfTest]::Check('...but not ticked: it is optional', ($space.Count -eq 1 -and -not $space[0].Ticked), '')
        [SelfTest]::Has('...and the size is named', $space[0].What, '3.0 GB')
        [SelfTest]::Eq('little to clear is not offered', @([RepairCatalog]::Offers([object[]]@(), '', 'Diagnose', $false, 52428800, 50)).Count, 0)
        $bin = @([RepairCatalog]::Offers([object[]]@(), '', 'Diagnose', $false, -1, 524288000))
        [SelfTest]::Check('a full Recycle Bin is offered, never ticked', ($bin.Count -eq 1 -and $bin[0].Id -eq 'RECYCLE' -and -not $bin[0].Ticked), '')
        $low = [object[]]@([SelfTest]::Found('HW.DISK.LOW', [Severity]::Fail))
        $lowOffer = @([RepairCatalog]::Offers($low, '', 'Diagnose', $false, 1073741824, -1))
        [SelfTest]::Check('a full disk ticks "Free up disk space"', ($lowOffer.Count -eq 1 -and $lowOffer[0].Ticked), '')
        $crash = [object[]]@([SelfTest]::Found('EVT.OFFICECRASH', [Severity]::Warn))
        [SelfTest]::Eq('Office''s repair needs Office''s own repair tool', @([RepairCatalog]::Offers($crash, '', 'Diagnose', $false, -1, -1)).Count, 0)
        $office = @([RepairCatalog]::Offers($crash, 'c2r', 'Diagnose', $false, -1, -1) | ForEach-Object { $_.Id }) -join ','
        [SelfTest]::Eq('crashing Office apps get Quick Repair, and Online Repair as the next step', $office, 'OFFICEQUICK,OFFICEONLINE')
        $verify = @([RepairCatalog]::Offers([object[]]@(), 'c2r', 'Verify', $false, -1, -1))
        [SelfTest]::Eq('"Check and repair my Office" always offers both repairs', $verify.Count, 2)
        [SelfTest]::Check('...unticked while nothing is wrong', ((-not $verify[0].Ticked) -and (-not $verify[1].Ticked)), '')
        $retry = [object[]]@([SelfTest]::Found('EVT.DISKRETRY', [Severity]::Warn))
        $retryOffer = @([RepairCatalog]::Offers($retry, '', 'Diagnose', $false, -1, -1))
        [SelfTest]::Eq('many disk retries offer the disk check', $retryOffer[0].Id, 'DRIVE')
        [SelfTest]::Check('...unticked: retries alone are often the cable or a USB device', (-not $retryOffer[0].Ticked), '')
        $ioErr = [object[]]@([SelfTest]::Found('EVT.DISKRETRY', [Severity]::Warn), [SelfTest]::Found('EVT.DISKIO', [Severity]::Fail))
        [SelfTest]::Check('...but ticked when the drive also reported errors', (@([RepairCatalog]::Offers($ioErr, '', 'Diagnose', $false, -1, -1))[0]).Ticked, '')

        $plan = [RepairCatalog]::Describe([RepairInfo[]]@([RepairCatalog]::Find('DNS'), [RepairCatalog]::Find('WINHEALTH')))
        $text = $plan -join ' '
        [SelfTest]::Has('the plan lists each repair with its time', $text, '2. Repair Windows system files (15 to 45 minutes)')
        [SelfTest]::Has('...the total time', $text, 'up to about 46 minutes')
        [SelfTest]::Has('...the restart at the end', $text, 'restart at the end')
        [SelfTest]::Has('...the internet', $text, 'internet')
        [SelfTest]::Has('...and the caution', $text, 'do not turn the PC off')

        $o = [RepairOutcome]::new([RepairCatalog]::Find('DNS'))
        [SelfTest]::Eq('a fixed repair is an ok step', ($o.Set('fixed', 'x')).StepState(), 'ok')
        [SelfTest]::Eq('a part fix is a warning step', ($o.Set('partial', 'x')).StepState(), 'warn')
        [SelfTest]::Check('a failed repair is not good', (-not ($o.Set('failed', 'x')).Good()), '')
        [SelfTest]::Check('booked for the next restart counts as good', ($o.Set('scheduled', 'x')).Good(), '')

        [SelfTest]::Eq('DISM progress bar', [LiveRun]::PercentIn('[=========                 62.3%                          ]'), 62.3)
        [SelfTest]::Eq('chkdsk progress takes the total, the last number', [LiveRun]::PercentIn('Progress: 1 of 9 done; Stage: 26%; Total: 8%; ETA: 0:01:23'), 8)
        [SelfTest]::Eq('sfc progress with a space', [LiveRun]::PercentIn('Verification 45 % complete.'), 45)
        [SelfTest]::Eq('a comma decimal', [LiveRun]::PercentIn('12,5%'), 12.5)
        [SelfTest]::Eq('no percentage', [LiveRun]::PercentIn('Windows Resource Protection did not find any integrity violations.'), -1)
        [SelfTest]::Eq('a number above 100 is not progress', [LiveRun]::PercentIn('250%'), -1)

        [SelfTest]::Eq('chkdsk 0: nothing to do', [Repairer]::DriveVerdict(0), 'clean')
        [SelfTest]::Eq('chkdsk 1: fixed while running', [Repairer]::DriveVerdict(1), 'fixed')
        [SelfTest]::Eq('chkdsk 3: book a repair at start-up', [Repairer]::DriveVerdict(3), 'schedule')
        [SelfTest]::Eq('an unknown chkdsk code is a failure', [Repairer]::DriveVerdict(7), 'failed')
        [SelfTest]::Check('DISM 0x800F081F means no repair source', [Repairer]::DismNoSource(-2146498529), '')
        [SelfTest]::Check('DISM success is not a source problem', (-not [Repairer]::DismNoSource(0)), '')
        $cbs = [string[]]@('2026-12-16 18:06:31, Info  CSI  00000008 [SR] Verifying 100 components', '2026-12-16 18:16:31, Info  CSI  00000009 [SR] Repairing corrupted file \??\C:\Windows\x.dll', '2026-12-16 18:16:32, Info  CSI  0000000a [SR] Repair complete')
        [SelfTest]::Eq('sfc repaired files', [Repairer]::SfcVerdict($cbs), 'fixed')
        [SelfTest]::Eq('sfc could not repair a file', [Repairer]::SfcVerdict([string[]]@('x [SR] Cannot repair member file [l:10]"a.dll"')), 'partial')
        [SelfTest]::Eq('sfc found nothing', [Repairer]::SfcVerdict([string[]]@('x [SR] Verify complete', 'x [SR] Repairing 0 components', 'x [SR] Beginning Verify and Repair transaction', 'x [SR] Repair complete')), 'clean')
        [SelfTest]::Eq('...components to repair means it repaired something', [Repairer]::SfcVerdict([string[]]@('x [SR] Verify complete', 'x [SR] Repairing 2 components', 'x [SR] Repair complete')), 'fixed')
        [SelfTest]::Eq('no [SR] line: sfc did not check anything', [Repairer]::SfcVerdict([string[]]@()), 'unknown')
        $bad = [NativeResult]::new()
        $bad.Started = $true
        $bad.ExitCode = 0
        $bad.StdOut = 'WMI repository is INCONSISTENT'
        [SelfTest]::Check('winmgmt "inconsistent" is understood', [Repairer]::WmiInconsistent($bad), '')
        $bad.StdOut = 'WMI repository is consistent'
        [SelfTest]::Check('winmgmt "consistent" is understood', (-not [Repairer]::WmiInconsistent($bad)), '')

        # the hosts file: only the names Office needs are unblocked
        [SelfTest]::Eq('blocking the Office download servers', [HostsFile]::Kind('0.0.0.0 officecdn.microsoft.com'), 'office')
        [SelfTest]::Eq('blocking telemetry is a privacy choice', [HostsFile]::Kind('0.0.0.0 vortex.data.microsoft.com'), 'block')
        [SelfTest]::Eq('a redirect', [HostsFile]::Kind('10.1.1.1 go.microsoft.com'), 'map')
        [SelfTest]::Eq('a comment is nothing', [HostsFile]::Kind('# 0.0.0.0 officecdn.microsoft.com'), '')
        [SelfTest]::Eq('other names are nothing', [HostsFile]::Kind('127.0.0.1 localhost'), '')
        [SelfTest]::Check('sign-in is needed', [HostsFile]::Needed('login.microsoftonline.com'), '')
        [SelfTest]::Check('a sub-name of the CDN is needed', [HostsFile]::Needed('a.officecdn.microsoft.com.edgesuite.net'), '')
        [SelfTest]::Check('a look-alike name is not', (-not [HostsFile]::Needed('officecdn.microsoft.com.evil.example')), '')
        $hosts = [HostsFile]::Unblock([string[]]@('# hosts', '127.0.0.1 localhost', '0.0.0.0 telemetry.microsoft.com officecdn.microsoft.com', '', '0.0.0.0 vortex.data.microsoft.com'), 'turned off by OfficeRescue')
        [SelfTest]::Eq('the line count grows by one: the kept block moves to its own line', $hosts.Length, 6)
        [SelfTest]::Eq('the Office line is commented out', $hosts[2], '# turned off by OfficeRescue: 0.0.0.0 telemetry.microsoft.com officecdn.microsoft.com')
        [SelfTest]::Eq('the telemetry block on that line is kept', $hosts[3], '0.0.0.0 telemetry.microsoft.com')
        [SelfTest]::Eq('other blocks are left alone', $hosts[5], '0.0.0.0 vortex.data.microsoft.com')
        [SelfTest]::Eq('blank lines are kept', $hosts[4], '')

        # disk events and memory
        [SelfTest]::Eq('the disk named in the event data', [DiskEvents]::DiskOf([string[]]@('\Device\Harddisk1\DR5', '0x1a'), ''), 1)
        [SelfTest]::Eq('the disk named in the English text', [DiskEvents]::DiskOf([string[]]@(), 'The IO operation at logical block address 0x2 for Disk 2 (PDO name: \Device\0000003c) was retried.'), 2)
        [SelfTest]::Eq('no disk named', [DiskEvents]::DiskOf([string[]]@('x'), 'nothing here'), -1)
        [SelfTest]::Check('an event about another disk does not count', (-not [DiskEvents]::Counts(1, 0)), '')
        [SelfTest]::Check('an event about the Windows disk counts', [DiskEvents]::Counts(0, 0), '')
        [SelfTest]::Check('when the disk is unknown it counts', [DiskEvents]::Counts(-1, 0), '')
        $tally = [EventCheck]::TallyDisks([int[]]@(153, 153, 51, 7), [int[]]@(0, 0, 1, -1))
        [SelfTest]::Eq('retries are counted per disk', $tally[0].Retries, 2)
        [SelfTest]::Eq('errors are counted per disk', $tally[1].Errors, 1)
        [SelfTest]::Eq('unknown disks are counted too', $tally[-1].Errors, 1)
        [SelfTest]::Check('16 GB with 2.5 GB free is not short of memory, whatever the page faults', (-not [PerfCheck]::MemoryShort(1221, 2630, 16015, 60)), '')
        [SelfTest]::Check('300 MB free while pages are read back is short', [PerfCheck]::MemoryShort(900, 300, 4096, 70), '')
        [SelfTest]::Check('95% of the commit limit in use is short', [PerfCheck]::MemoryShort(0, 3000, 16000, 95), '')
        $skew = [NetUtil]::SkewMinutes([datetime]::UtcNow.AddMinutes(-10).ToString('r', [System.Globalization.CultureInfo]::InvariantCulture))
        [SelfTest]::Check('clock skew from an HTTP Date header', ($skew -gt 9 -and $skew -lt 11), ([string]$skew))
        [SelfTest]::Check('an unreadable Date header is not a number', [double]::IsNaN([NetUtil]::SkewMinutes('soon')), '')

        # the note a restart leaves behind
        $tmp = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(), 'officerescue-note-' + [guid]::NewGuid().ToString('N'))
        [void][System.IO.Directory]::CreateDirectory($tmp)
        try {
            [SelfTest]::Check('no note, nothing to show', ($null -eq [ResumeNote]::Read($tmp)), '')
            [ResumeNote]::Write($tmp, 'Auto', 'repairs')
            $note = [ResumeNote]::Read($tmp)
            [SelfTest]::Check('a note is read back', ($null -ne $note -and $note.Action -eq 'Auto'), '')
            [System.IO.File]::WriteAllText([ResumeNote]::Path($tmp), ([datetime]::UtcNow.AddDays(-5).ToString('o') + [Environment]::NewLine + 'Auto' + [Environment]::NewLine + 'x'))
            [SelfTest]::Check('an old note is ignored', ($null -eq [ResumeNote]::Read($tmp)), '')
            [ResumeNote]::Clear($tmp)
            [SelfTest]::Check('a cleared note is gone', (-not [System.IO.File]::Exists([ResumeNote]::Path($tmp))), '')
        }
        finally { try { [System.IO.Directory]::Delete($tmp, $true) } catch { } }
    }

    # "Free up disk space": only old files, only inside the folder, never through a link
    static [void] TestSweep() {
        [Ui]::Step('Free up disk space: what is deleted and what is never touched')
        $root = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(), 'officerescue-sweep-' + [guid]::NewGuid().ToString('N'))
        $outside = $root + '-outside'
        [void][System.IO.Directory]::CreateDirectory([System.IO.Path]::Combine($root, 'old', 'deeper'))
        [void][System.IO.Directory]::CreateDirectory([System.IO.Path]::Combine($root, 'new'))
        [void][System.IO.Directory]::CreateDirectory($outside)
        try {
            $old = [datetime]::UtcNow.AddDays(-10)
            foreach ($rel in @(@('a.tmp'), @('old', 'b.log'), @('old', 'deeper', 'c.dat'))) {
                $p = [System.IO.Path]::Combine([string[]](@($root) + $rel))
                [System.IO.File]::WriteAllBytes($p, [byte[]]::new(1000))
                [System.IO.File]::SetLastWriteTimeUtc($p, $old)
            }
            [System.IO.File]::WriteAllBytes([System.IO.Path]::Combine($root, 'new', 'fresh.tmp'), [byte[]]::new(500))
            $keep = [System.IO.Path]::Combine($outside, 'precious.docx')
            [System.IO.File]::WriteAllBytes($keep, [byte[]]::new(700))
            [System.IO.File]::SetLastWriteTimeUtc($keep, $old)
            foreach ($d in @([System.IO.Path]::Combine($root, 'old', 'deeper'), [System.IO.Path]::Combine($root, 'old'))) { [System.IO.Directory]::SetLastWriteTimeUtc($d, $old) }
            $linked = $false
            try {
                [void](New-Item -ItemType SymbolicLink -Path ([System.IO.Path]::Combine($root, 'link')) -Target $outside -ErrorAction Stop)
                $linked = $true
            }
            catch { [Ui]::Info('(symbolic links are not allowed here; the link part is skipped)') }

            $m = [TempSweep]::Walk($root, 48, $false, 10000, 30)
            [SelfTest]::Eq('measuring counts only the old files', $m.Files, 3)
            [SelfTest]::Eq('...and their size', $m.Bytes, 3000)
            [SelfTest]::Check('...and deletes nothing', [System.IO.File]::Exists([System.IO.Path]::Combine($root, 'a.tmp')), '')
            $limit = [TempSweep]::Walk($root, 48, $false, 2, 30)
            [SelfTest]::Check('the sweep stops at its limit and says so', ($limit.Partial -and $limit.Files -eq 2), ('files ' + [string]$limit.Files))
            $d = [TempSweep]::Walk($root, 48, $true, 10000, 30)
            [SelfTest]::Eq('the old files are deleted', $d.Files, 3)
            [SelfTest]::Check('a new file stays', [System.IO.File]::Exists([System.IO.Path]::Combine($root, 'new', 'fresh.tmp')), '')
            [SelfTest]::Check('an old folder emptied by the sweep goes too', (-not [System.IO.Directory]::Exists([System.IO.Path]::Combine($root, 'old'))), '')
            [SelfTest]::Check('the folder itself stays', [System.IO.Directory]::Exists($root), '')
            if ($linked) { [SelfTest]::Check('a file behind a link is never touched', [System.IO.File]::Exists($keep), '') }
            [SelfTest]::Eq('a folder that does not exist frees nothing', ([TempSweep]::Walk([System.IO.Path]::Combine($root, 'nope'), 0, $true, 10, 5)).Bytes, 0)
        }
        finally {
            try { $lnk = [System.IO.Path]::Combine($root, 'link'); if ([System.IO.Directory]::Exists($lnk)) { [System.IO.Directory]::Delete($lnk) } } catch { }
            try { [System.IO.Directory]::Delete($root, $true) } catch { }
            try { [System.IO.Directory]::Delete($outside, $true) } catch { }
        }
    }

    # what the check says about Office, and the next step it recommends
    static [void] TestAdvice() {
        [Ui]::Step('Advice after a check: healthy, damaged or missing Office')
        $c = [SelfTest]::NewCtx()
        $s = [OfficeState]::new($c)
        [SelfTest]::Eq('no trace of Office', [Diagnoser]::Health($s, $c.Report), 'none')
        $s.C2RPresent = $true
        $s.C2RProducts = [string[]]@('O365ProPlusRetail')
        $s.Apps['WINWORD.EXE'] = @{ Version = '16.0' }
        $s.ClientExeExists = $true
        $s.SvcExists = $true
        $s.SvcStart = 'Auto'
        [SelfTest]::Eq('installed, with its tools and service', [Diagnoser]::Health($s, $c.Report), 'healthy')
        [void]$c.Report.Add('OFFICE.C2R.SVC', 'Office', [Severity]::Fail, 'service disabled', '', '')
        [SelfTest]::Eq('a switched-off service can be fixed: still not broken', [Diagnoser]::Health($s, $c.Report), 'healthy')
        $s.ClientExeExists = $false
        [SelfTest]::Eq('its repair tool missing: broken', [Diagnoser]::Health($s, $c.Report), 'broken')
        $s.ClientExeExists = $true
        $s.Apps.Clear()
        [SelfTest]::Eq('registered but no app files: leftovers', [Diagnoser]::Health($s, $c.Report), 'broken')
        $s.Apps['WINWORD.EXE'] = @{ Version = '16.0' }
        [void]$c.Report.Add('OFFICE.MIXED', 'Office', [Severity]::Warn, 'mixed', '', '')
        [SelfTest]::Eq('MSI and Click-to-Run mixed: broken', [Diagnoser]::Health($s, $c.Report), 'broken')

        $c2 = [SelfTest]::NewCtx()
        $s2 = [OfficeState]::new($c2)
        $s2.C2RProducts = [string[]]@('O365ProPlusRetail')
        $s2.Apps['WINWORD.EXE'] = @{ Version = '16.0' }
        $s2.ClientExeExists = $true
        $s2.SvcExists = $true
        $d = [Diagnoser]::new($c2, $s2)
        $healthy = $d.Recommend([object[]]@(), 0)
        [SelfTest]::Has('a healthy Office is not reinstalled', $healthy, 'nothing to reinstall')
        [SelfTest]::Lacks('...and nobody is sent to "Fix Office for me"', $healthy, 'Choose "Fix Office for me"')
        [SelfTest]::Has('...crashing apps go to Office''s own repair', $healthy, 'Check and repair my Office')
        [SelfTest]::Has('fixable problems are counted in the advice', $d.Recommend([object[]]@(), 2), 'OfficeRescue can fix 2 problem(s)')
        [SelfTest]::Eq('headline: healthy and nothing to do', [App]::CheckHeadline($c2, 'healthy', 0), 'Office is installed and looks healthy. Nothing needs fixing.')
        [SelfTest]::Has('headline: healthy, with fixes', [App]::CheckHeadline($c2, 'healthy', 1), 'can fix 1 problem')
        [SelfTest]::Eq('headline: healthy, with optional fixes only', [App]::CheckHeadline($c2, 'healthy', 0, 3), 'Office is installed and looks healthy. Nothing needs fixing. 3 optional fixes are listed below.')
        [SelfTest]::Has('headline: damaged Office', [App]::CheckHeadline($c2, 'broken', 0), 'Next: Fix Office for me')
        [void]$c2.Report.Add('PEND.REBOOT', 'Pending', [Severity]::Fail, 'restart pending', '', '', $true)
        [SelfTest]::Has('headline: a blocker comes first', [App]::CheckHeadline($c2, 'healthy', 0), '1 problem(s) would stop an Office install')

        $c2.Report.Offers = [RepairCatalog]::Offers([object[]]@([SelfTest]::Found('SVC.MSI.DISABLED', [Severity]::Critical)), '', 'Diagnose', $false, -1, -1)
        $txt = $c2.Report.ToText(@(), '9.9.9', $null)
        [SelfTest]::Has('the report lists what can be fixed', $txt, 'WHAT OFFICERESCUE CAN FIX')
        [SelfTest]::Has('...with the command to do it', $txt, '-Mode Repair -Fix SERVICES')
        [SelfTest]::Has('the machine-readable report lists the repairs too', $c2.Report.ToJson(@(), '9.9.9', $null), '"repairs"')
    }

    # the taskbar button: what a pinned OfficeRescue starts and shows
    static [void] TestTaskbar() {
        [Ui]::Step('Taskbar: OfficeRescue''s own button')
        [SelfTest]::Check('the id follows Microsoft''s CompanyName.ProductName form', ([TaskbarIdentity]::Id() -match '^[A-Za-z0-9]+\.[A-Za-z0-9]+$'), [TaskbarIdentity]::Id())
        $app = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(), 'officerescue-pin-' + [guid]::NewGuid().ToString('N'))
        [void][System.IO.Directory]::CreateDirectory($app)
        try {
            $script = [System.IO.Path]::Combine($app, 'OfficeRescue.ps1')
            $cmd = [TaskbarIdentity]::RelaunchCommand($script)
            [SelfTest]::Has('without the launcher, a pin starts the script in a window', $cmd, '-Mode Gui -HideConsole')
            [SelfTest]::Has('...with its path quoted', $cmd, ('"' + $script + '"'))
            [System.IO.File]::WriteAllText([System.IO.Path]::Combine($app, 'OfficeRescue.exe'), 'x')
            $exe = [System.IO.Path]::Combine($app, 'OfficeRescue.exe')
            [SelfTest]::Eq('installed, a pin starts the launcher', [TaskbarIdentity]::RelaunchCommand($script), ('"' + $exe + '"'))
            [SelfTest]::Eq('...and shows its icon', [TaskbarIdentity]::RelaunchIcon($script), ($exe + ',0'))
            [SelfTest]::Eq('no script, no command', [TaskbarIdentity]::RelaunchCommand(''), '')
        }
        finally { try { [System.IO.Directory]::Delete($app, $true) } catch { } }
        [SelfTest]::Check('the window code that sets it is plain C# 5', ([TaskbarIdentity]::Source() -match 'SetCurrentProcessExplicitAppUserModelID' -and [TaskbarIdentity]::Source() -notmatch '\$"'), '')
    }

    # run everything
    static [void] Group([string]$name) {
        try {
            switch ($name) {
                'Redactor' { [SelfTest]::TestRedactor() }
                'Formatting' { [SelfTest]::TestFormatting() }
                'Quoting' { [SelfTest]::TestQuoting() }
                'Codes' { [SelfTest]::TestCodes() }
                'Catalog' { [SelfTest]::TestCatalog() }
                'Plan' { [SelfTest]::TestPlan() }
                'TemplateLogic' { [SelfTest]::TestTemplateLogic() }
                'TemplateFile' { [SelfTest]::TestTemplateFile() }
                'Report' { [SelfTest]::TestReport() }
                'Diagnoser' { [SelfTest]::TestDiagnoser() }
                'Safety' { [SelfTest]::TestSafety() }
                'Installed' { [SelfTest]::TestInstalledLayout() }
                'WorkFolder' { [SelfTest]::TestWorkFolder() }
                'Choices' { [SelfTest]::TestChoices() }
                'Repairs' { [SelfTest]::TestRepairs() }
                'Sweep' { [SelfTest]::TestSweep() }
                'Advice' { [SelfTest]::TestAdvice() }
                'Taskbar' { [SelfTest]::TestTaskbar() }
                'Fixes' { [GuiSelfTest]::TestFixes() }
                'Args' { [GuiSelfTest]::TestArgs() }
                'EventLines' { [GuiSelfTest]::TestEventLines() }
                'Model' { [GuiSelfTest]::TestModel() }
                'Options' { [GuiSelfTest]::TestOptions() }
                'Drawing' { [GuiSelfTest]::TestDrawing() }
                'Pipeline' { [GuiSelfTest]::TestPipeline() }
                'TemplateRun' { [GuiSelfTest]::TestTemplateRun() }
            }
        }
        catch {
            [SelfTest]::Check('group "' + $name + '" ran without an exception', $false, $_.Exception.Message)
        }
    }

    # Returns the number of failed checks (0 = all good).
    static [int] RunAll() {
        [SelfTest]::Passed = 0
        [SelfTest]::Failed = 0
        [Ui]::Head('Self-test: logic only, nothing on this PC is changed')
        foreach ($g in @('Redactor', 'Formatting', 'Quoting', 'Codes', 'Catalog', 'Plan', 'TemplateLogic', 'TemplateFile', 'Report', 'Diagnoser', 'Safety', 'Installed', 'WorkFolder', 'Choices', 'Repairs', 'Sweep', 'Advice', 'Taskbar', 'Args', 'EventLines', 'Model', 'Options', 'Fixes', 'Drawing', 'Pipeline', 'TemplateRun')) {
            [SelfTest]::Group($g)
        }
        [Ui]::Line('', '')
        if ([SelfTest]::Failed -eq 0) { [Ui]::Ok('Self-test: all ' + [string][SelfTest]::Passed + ' checks passed.') }
        else { [Ui]::Fail('Self-test: ' + [string][SelfTest]::Failed + ' of ' + [string]([SelfTest]::Passed + [SelfTest]::Failed) + ' checks failed. Please report them with the output above.') }
        return [SelfTest]::Failed
    }
}

# Tests for everything the window is built on. None of them needs a screen: the model, the options, the
# markup (as XML) and the whole engine-to-window pipeline (a real child process playing scripted runs)
# can all be checked on any computer. What only Windows can check is done by -Mode GuiCheck.
class GuiSelfTest {
    static [hashtable] E([string]$type, [hashtable]$data) {
        $h = @{ t = $type }
        if ($null -ne $data) { foreach ($k in $data.Keys) { $h[[string]$k] = $data[$k] } }
        return $h
    }

    static [datetime] T0() { return [datetime]'2026-01-01T10:00:00' }

    static [void] TestArgs() {
        [Ui]::Step('Command-line quoting for the engine process')
        [SelfTest]::Eq('plain text is quoted', [ArgLine]::Quote('abc'), '"abc"')
        [SelfTest]::Eq('spaces survive', [ArgLine]::Quote('C:\Program Files\x'), '"C:\Program Files\x"')
        [SelfTest]::Eq('a trailing backslash is doubled', [ArgLine]::Quote('C:\dir\'), '"C:\dir\\"')
        [SelfTest]::Eq('quotes inside are escaped', [ArgLine]::Quote('say "hi"'), '"say \"hi\""')
        [SelfTest]::Eq('backslashes before a quote are doubled', [ArgLine]::Quote('a\"b'), '"a\\\"b"')
        [SelfTest]::Eq('empty value', [ArgLine]::Quote(''), '""')
        [SelfTest]::Eq('flags stay bare, values are quoted', [ArgLine]::Join([string[]]@('-Mode', 'Auto', '-File', 'C:\a b\x.ps1')), '-Mode "Auto" -File "C:\a b\x.ps1"')
    }

    static [void] TestEventLines() {
        [Ui]::Step('Engine events: written by the engine, read by the window')
        $original = 'quote " backslash \ tab ' + [char]9 + ' new' + [char]10 + 'line caf' + [char]0xE9 + ' <b> & {x}'
        $sw = [System.IO.StringWriter]::new()
        $old = [Console]::Out
        $was = [EventBus]::Enabled
        [EventBus]::Enabled = $true
        [Console]::SetOut($sw)
        try {
            [EventBus]::Emit('log', @{ level = 'info'; text = $original })
            [EventBus]::Emit('finding', @{ id = 'X.1'; severity = 'Warn'; title = 'T'; detail = 'D'; fix = 'F'; blocking = $true })
            [EventBus]::Plan([string[]]@('a|First', 'b|Second'))
            [EventBus]::Emit('progress', @{ text = 'Checking: disk'; done = 3; total = 15 })
        }
        finally {
            [Console]::SetOut($old)
            [EventBus]::Enabled = $was
        }
        $lines = @($sw.ToString() -split "\r?\n" | Where-Object { $_.Length -gt 0 })
        [SelfTest]::Eq('four events were written', $lines.Count, 4)
        [SelfTest]::Check('every line is plain ASCII', (-not ($lines -join '').ToCharArray().Where({ [int]$_ -gt 126 }).Count), '')
        $e0 = [EventLine]::Parse([string]$lines[0])
        [SelfTest]::Check('log event is read back', ($null -ne $e0 -and $e0['t'] -eq 'log'), '')
        [SelfTest]::Check('awkward text survives the round trip exactly', ($null -ne $e0 -and [string]$e0['text'] -ceq $original), '')
        $e1 = [EventLine]::Parse([string]$lines[1])
        [SelfTest]::Check('booleans stay booleans', ($null -ne $e1 -and [EventData]::Flag($e1, 'blocking')), '')
        $e2 = [EventLine]::Parse([string]$lines[2])
        $phases = [EventData]::List($e2, 'phases')
        [SelfTest]::Eq('plan carries both steps', $phases.Count, 2)
        [SelfTest]::Check('plan steps are hashtables with id and title', (($phases[1] -is [hashtable]) -and $phases[1]['title'] -eq 'Second'), '')
        $e3 = [EventLine]::Parse([string]$lines[3])
        [SelfTest]::Eq('numbers are numbers', ([EventData]::Number($e3, 'total') + [EventData]::Number($e3, 'done')), 18)
        [SelfTest]::Check('a line without the prefix is not an event', ($null -eq [EventLine]::Parse('Downloading 12%')), '')
        [SelfTest]::Check('broken JSON is not an event and does not throw', ($null -eq [EventLine]::Parse([EventBus]::Prefix + '{"t":"log",')), '')
        [SelfTest]::Check('an empty line is not an event', ($null -eq [EventLine]::Parse('')), '')
        [SelfTest]::Eq('missing keys read as empty text', [EventData]::Text(@{ a = 1 }, 'b'), '')
        [SelfTest]::Eq('missing keys read as zero', [EventData]::Number(@{ a = 1 }, 'b'), 0)
    }

    static [void] TestModel() {
        [Ui]::Step('Run model: what the window shows, built only from engine events')
        $t0 = [GuiSelfTest]::T0()
        $m = [RunModel]::new()
        $m.StartedAt = $t0
        $m.LastEventAt = $t0
        $m.Action = 'Auto'
        $m.Title = 'Fix Office'
        $plan = @{ phases = @(@{ id = 'preflight'; title = 'Check this PC' }, @{ id = 'download'; title = 'Download Office' }, @{ id = 'verify'; title = 'Check the result' }) }
        $m.Apply([GuiSelfTest]::E('plan', $plan), $t0)
        [SelfTest]::Eq('steps come from the plan', $m.Steps.Count, 3)
        [SelfTest]::Eq('steps start as pending', $m.Steps[0].State, 'pending')
        $m.Apply([GuiSelfTest]::E('phase', @{ id = 'preflight'; state = 'start'; note = 'Checking' }), $t0)
        [SelfTest]::Eq('a started step is running', $m.Steps[0].State, 'start')
        [SelfTest]::Eq('step counter', $m.StepOf(), 'Step 1 of 3')
        [SelfTest]::Eq('phase title is remembered', $m.PhaseTitle, 'Check this PC')
        $m.Apply([GuiSelfTest]::E('phase', @{ id = 'preflight'; state = 'ok'; note = 'Nothing in the way' }), $t0)
        [SelfTest]::Eq('a finished step is ok', $m.Steps[0].State, 'ok')
        [SelfTest]::Eq('the note is kept', $m.Steps[0].Note, 'Nothing in the way')
        $m.Apply([GuiSelfTest]::E('phase', @{ id = 'surprise'; state = 'start'; note = '' }), $t0)
        [SelfTest]::Eq('a step the plan did not announce is added', $m.Steps.Count, 4)
        [SelfTest]::Eq('an unknown step is shown by its id', $m.Steps[3].Title, 'surprise')
        $m.Apply([GuiSelfTest]::E('phase', @{ id = 'diagnose'; state = 'start'; note = '' }), $t0)
        [SelfTest]::Eq('the engine''s own extra step gets a readable title', $m.Steps[4].Title, 'Look for the reason')

        $m.Apply([GuiSelfTest]::E('phase', @{ id = 'download'; state = 'start'; note = 'Downloading from Microsoft' }), $t0)
        $live = $m.Live($t0.AddSeconds(3))
        [SelfTest]::Eq('before the first sign of life the badge says WORKING', $live.Headline, 'WORKING')
        $silent = $m.Live($t0.AddSeconds(45))
        [SelfTest]::Eq('45 seconds of silence from the engine says NO NEWS', $silent.Headline, 'NO NEWS')
        [SelfTest]::Eq('...in a warning tone', $silent.Tone, 'warn')
        [SelfTest]::Has('...and explains it', $silent.Detail, 'heard nothing')

        $pulse = @{ label = 'Download'; state = 'Active'; text = 'Downloading'; why = 'files are being written'; elapsed = 60; bytes = 1350000000; files = 9; rate = 9000000; io = 400000; idle = 0; procs = 2 }
        $m.Apply([GuiSelfTest]::E('pulse', $pulse), $t0.AddSeconds(60))
        $a = $m.Live($t0.AddSeconds(60))
        [SelfTest]::Eq('Active is LIVE', $a.Headline, 'LIVE')
        [SelfTest]::Eq('LIVE is good news', $a.Tone, 'good')
        [SelfTest]::Check('LIVE draws a tall, fast trace', ($a.Amplitude -ge 0.9 -and $a.Speed -ge 1.2), '')
        [SelfTest]::Has('the reason is shown', $a.Detail, 'files are being written')
        $hint = $m.Hint($t0.AddSeconds(60))
        [SelfTest]::Has('download hint counts minutes from the measured speed', $hint, 'About 3 min left')
        [SelfTest]::Has('...and names the usual size', $hint, '2.')

        $pulse['state'] = 'Busy'
        $m.Apply([GuiSelfTest]::E('pulse', $pulse), $t0.AddSeconds(61))
        [SelfTest]::Eq('Busy is WORKING', $m.Live($t0.AddSeconds(61)).Headline, 'WORKING')
        $pulse['state'] = 'Waiting'
        $pulse['idle'] = 40
        $m.Apply([GuiSelfTest]::E('pulse', $pulse), $t0.AddSeconds(62))
        $w = $m.Live($t0.AddSeconds(62))
        [SelfTest]::Eq('Waiting is WAITING', $w.Headline, 'WAITING')
        [SelfTest]::Has('the idle time is part of the message', $w.Detail, '40s ago')
        [SelfTest]::Has('...and keeps growing without a new report', $m.Live($t0.AddSeconds(82)).Detail, '1m')
        $pulse['state'] = 'Quiet'
        $pulse['idle'] = 200
        $m.Apply([GuiSelfTest]::E('pulse', $pulse), $t0.AddSeconds(63))
        $q = $m.Live($t0.AddSeconds(63))
        [SelfTest]::Eq('Quiet is NO SIGN', $q.Headline, 'NO SIGN')
        [SelfTest]::Check('NO SIGN draws an almost flat trace', ($q.Amplitude -lt 0.1), '')
        $pulse['state'] = 'Stalled'
        $m.Apply([GuiSelfTest]::E('pulse', $pulse), $t0.AddSeconds(64))
        $s = $m.Live($t0.AddSeconds(64))
        [SelfTest]::Eq('Stalled is STUCK', $s.Headline, 'STUCK')
        [SelfTest]::Eq('STUCK is red', $s.Tone, 'bad')
        [SelfTest]::Eq('STUCK draws a flat line', $s.Amplitude, 0)

        $m.Apply([GuiSelfTest]::E('progress', @{ text = 'Checking: disk'; done = 3; total = 15 }), $t0.AddSeconds(65))
        [SelfTest]::Eq('progress text is kept', $m.ProgressText, 'Checking: disk')
        [SelfTest]::Eq('progress total is kept', $m.ProgressTotal, 15)

        $f = @{ id = 'SEC.AV.UNWANTED'; severity = 'Fail'; title = 'Segurazo is installed'; detail = 'd'; fix = 'f'; blocking = $true }
        $m.Apply([GuiSelfTest]::E('finding', $f), $t0.AddSeconds(66))
        $f['title'] = 'Segurazo is installed (again)'
        $m.Apply([GuiSelfTest]::E('finding', $f), $t0.AddSeconds(67))
        [SelfTest]::Eq('a finding with the same id replaces the old one', $m.Findings.Count, 1)
        [SelfTest]::Check('blocking is remembered', $m.HasBlockingFinding(), '')
        $c = @{ id = 'DISK.ERRORS'; strength = 3; title = 'The disk has errors'; detail = 'detail'; fix = 'Back up your files.'; noRetry = $true; restart = $false }
        $m.Apply([GuiSelfTest]::E('cause', $c), $t0.AddSeconds(68))
        [SelfTest]::Eq('a cause is stored', $m.Causes.Count, 1)
        [SelfTest]::Eq('strength 3 is shown in words', $m.Causes[0].StrengthText(), 'shown by evidence from this run')
        [SelfTest]::Check('a cause can forbid a retry', $m.CauseForbidsRetry(), '')
        $m.Apply([GuiSelfTest]::E('counts', @{ critical = 0; fail = 1; warn = 2; pass = 30 }), $t0.AddSeconds(69))
        [SelfTest]::Check('counts are kept', ($m.HasCounts -and $m.CountPass -eq 30 -and $m.CountWarn -eq 2), '')
        $m.Apply([GuiSelfTest]::E('report', @{ txt = 'C:\r\a.txt'; json = 'C:\r\a.json' }), $t0.AddSeconds(70))
        [SelfTest]::Eq('report path is kept', $m.ReportTxt, 'C:\r\a.txt')
        $version = $m.Version
        $m.Apply([GuiSelfTest]::E('nonsense', @{ x = 1 }), $t0.AddSeconds(71))
        [SelfTest]::Check('an unknown event is counted and does not break anything', ($m.Version -eq $version + 1), '')
        $m.Apply($null, $t0)
        [SelfTest]::Eq('a null event is ignored', $m.Version, ($version + 1))

        $m.Apply([GuiSelfTest]::E('done', @{ code = 1; ok = $false; restart = $false; message = 'Nothing was changed.' }), $t0.AddSeconds(72))
        [SelfTest]::Check('done ends the run', $m.Finished, '')
        [SelfTest]::Eq('a failed run says so', $m.Outcome, 'failed')
        [SelfTest]::Eq('the badge says FAILED', $m.Live($t0.AddSeconds(73)).Headline, 'FAILED')
        $running = 0
        foreach ($st in $m.Steps) { if ($st.State -eq 'start') { $running++ } }
        [SelfTest]::Eq('no step is left "running" after the end', $running, 0)
        [SelfTest]::Eq('steps that were never reached are marked as skipped', $m.Steps[2].State, 'skip')
        [SelfTest]::Has('the next step names the cause fix and forbids a retry', $m.Next(), 'Do not run it again before this is fixed: Back up your files.')
        [SelfTest]::Eq('elapsed time stops at the end', [int]$m.ElapsedSeconds($t0.AddSeconds(500)), 72)
        $m.Cancelled('x', $t0)
        [SelfTest]::Eq('a finished run cannot be cancelled again', $m.Outcome, 'failed')

        $ok = [RunModel]::new()
        $ok.Action = 'Install'
        $ok.Apply([GuiSelfTest]::E('done', @{ code = 0; ok = $true; restart = $false; message = 'Office is installed.' }), $t0)
        [SelfTest]::Eq('a good run says ok', $ok.Outcome, 'ok')
        [SelfTest]::Eq('the badge says DONE', $ok.Live($t0).Headline, 'DONE')
        [SelfTest]::Has('the next step is to activate', $ok.Next(), 'activate')
        [SelfTest]::Has('...and never claims OfficeRescue does it', $ok.Next(), 'never activates')
        $rs = [RunModel]::new()
        $rs.Apply([GuiSelfTest]::E('done', @{ code = 10; ok = $true; restart = $true; message = 'Restart.' }), $t0)
        [SelfTest]::Eq('exit code 10 means restart', $rs.Outcome, 'restart')
        [SelfTest]::Has('the restart advice is explicit', $rs.Next(), 'Restart Windows now')
        $cn = [RunModel]::new()
        $cn.Apply([GuiSelfTest]::E('done', @{ code = 3; ok = $false; restart = $false; message = 'Cancelled.' }), $t0)
        [SelfTest]::Eq('exit code 3 means cancelled', $cn.Outcome, 'cancelled')
        $cr = [RunModel]::new()
        $cr.Apply([GuiSelfTest]::E('phase', @{ id = 'install'; state = 'start'; note = '' }), $t0)
        $cr.Crash('The engine stopped.', 1, [string[]]@('boom'), $t0)
        [SelfTest]::Eq('a crash is its own outcome', $cr.Outcome, 'crashed')
        [SelfTest]::Eq('the running step is closed as failed', $cr.Steps[0].State, 'fail')
        [SelfTest]::Has('the next step says what to send', $cr.Next(), 'Copy summary')
        $cs = [RunModel]::new()
        $cs.Apply([GuiSelfTest]::E('cause', @{ id = 'X'; strength = 2; title = 't'; detail = ''; fix = 'Free some space.'; noRetry = $false; restart = $true }), $t0)
        $cs.Apply([GuiSelfTest]::E('done', @{ code = 1; ok = $false; restart = $false; message = 'm' }), $t0)
        [SelfTest]::Has('a cause that needs a restart says so first', $cs.Next(), 'Restart Windows first. Free some space.')
        [SelfTest]::Check('...and the restart button is offered', $cs.CauseNeedsRestart(), '')

        $ring = [RunModel]::new()
        for ($i = 0; $i -lt 3100; $i++) { $ring.AddRaw('line ' + [string]$i, $t0) }
        [SelfTest]::Check('the log keeps at most 3000 rows', ($ring.Log.Count -le 3000), ('rows: ' + [string]$ring.Log.Count))
        [SelfTest]::Eq('...but counts every row ever added', $ring.LogSeq, 3100)
        [SelfTest]::Eq('the newest row is the last one added', $ring.LogTail(1)[0].Text, 'line 3099')
        [SelfTest]::Eq('tail of 0 rows is empty', $ring.LogTail(0).Length, 0)

        $st2 = [RunModel]::new()
        $st2.AskedToStop($t0)
        $stop = $st2.Live($t0)
        [SelfTest]::Eq('after pressing Stop the badge says STOPPING', $stop.Headline, 'STOPPING')
    }

    static [void] TestOptions() {
        [Ui]::Step('Launch options: what the window asks the engine to do')
        $o = [LaunchOptions]::new()
        [SelfTest]::Eq('default product label', $o.ProductLabel(), [Catalog]::Find('M365-Home').Label)
        [SelfTest]::Eq('default apps are the three core apps', $o.AppsLabel(), 'Word, Excel, PowerPoint')
        [SelfTest]::Eq('the defaults have no problems', $o.Problems().Length, 0)
        [SelfTest]::Check('Fix changes the system', $o.ChangesSystem(), '')
        [SelfTest]::Has('the summary names what will be installed', $o.Summary(), 'Word, Excel, PowerPoint')
        $ask = $o.Confirmation()
        [SelfTest]::Has('the question lists the removal', $ask, 'Remove the Microsoft Office')
        [SelfTest]::Has('...the install', $ask, 'Download and install')
        [SelfTest]::Has('...the time it takes', $ask, '30 to 90 minutes')
        [SelfTest]::Has('...that documents are not touched', $ask, 'documents are not touched')
        [SelfTest]::Has('...that Office is never activated', $ask, 'never activates')
        $o.DryRun = $true
        [SelfTest]::Check('a preview changes nothing', (-not $o.ChangesSystem()), '')
        [SelfTest]::Eq('...and asks nothing', $o.Confirmation(), '')
        [SelfTest]::Has('...and says so', $o.Summary(), 'Preview only')
        $o.DryRun = $false
        $o.Action = 'Diagnose'
        [SelfTest]::Check('a check changes nothing', (-not $o.ChangesSystem()), '')
        [SelfTest]::Eq('...and asks nothing first', $o.Confirmation(), '')
        $o.Action = 'Clean'
        [SelfTest]::Check('Remove changes the system', $o.ChangesSystem(), '')
        [SelfTest]::Lacks('...but does not promise an install', $o.Confirmation(), 'Download and install')
        $o.Action = 'Auto'
        $o.Demo = 'Success'
        [SelfTest]::Check('a demo changes nothing', (-not $o.ChangesSystem()), '')
        $o.Demo = ''

        # what is on this PC shapes the question
        [SelfTest]::Lacks('the summary has no double brackets', $o.Summary(), ') (')
        [SelfTest]::Has('...the data it downloads', $o.Confirmation(), 'about 3 GB')
        $o.OpenApps = [string[]]@('Word', 'Excel')
        [SelfTest]::Has('open apps are named before they are closed', $o.Confirmation(), 'Open now: Word, Excel')
        $o.OpenApps = [string[]]@()
        $o.AutoProduct = '2021-Home'
        $o.AutoSource = 'installed'
        $o.Installed = [string[]]@('HomeStudent2021Retail', 'VisioPro2021Retail')
        [SelfTest]::Eq('"Choose for me" is the Office on this PC', $o.ProductLabel(), [Catalog]::Find('2021-Home').Label)
        [SelfTest]::Lacks('...so nothing is said about replacing it', $o.Confirmation(), 'replaced by')
        [SelfTest]::Has('Visio on this PC is mentioned', $o.Confirmation(), 'Tick Visio')
        $o.AddOns = [string[]]@('Visio')
        [SelfTest]::Lacks('...not when Visio is ticked', $o.Confirmation(), 'Tick Visio')
        $o.AddOns = [string[]]@()
        $o.Product = 'M365-Home'
        [SelfTest]::Has('replacing a bought Office with a subscription is pointed out', $o.Confirmation(), 'replaced by')
        $o.Action = 'Clean'
        [SelfTest]::Has('Remove says Visio goes too', $o.Confirmation(), 'Visio is on this PC and is removed too.')
        [SelfTest]::Lacks('...and nothing about downloading', $o.Confirmation(), 'about 3 GB')
        $o.Action = 'Diagnose'
        [SelfTest]::Eq('a check warns about nothing', $o.Warnings().Length, 0)
        $o = [LaunchOptions]::new()
        [SelfTest]::Eq('"Same as Windows" means MatchOS', [WpfView]::LanguageId(' Same as Windows '), 'MatchOS')
        [SelfTest]::Eq('...a typed id stays as it is', [WpfView]::LanguageId('fr-fr'), 'fr-fr')
        [SelfTest]::Has('the list says when nothing is known', [WpfView]::AutoLabel([OwnedOffice]::new()), 'Microsoft 365')
        $own = [OwnedOffice]::new()
        $own.Installed = [string[]]@('HomeBusiness2024Retail')
        [SelfTest]::Has('the list names the Office on this PC', [WpfView]::AutoLabel($own), 'Office Home & Business 2024, the Office on this PC')
        $own.Installed = [string[]]@()
        $own.Removed = [string[]]@('HomeBusiness2024Retail')
        [SelfTest]::Has('...or the one OfficeRescue removed', [WpfView]::AutoLabel($own), ', the Office this PC had')

        $o.Apps = [string[]]@()
        [SelfTest]::Eq('no apps chosen is a problem', $o.Problems().Length, 1)
        $o.Product = '2024-Word'
        [SelfTest]::Eq('...except for a single-app product', $o.Problems().Length, 0)
        $o.Product = 'Auto'
        $o.Apps = [string[]]@('Word')
        $o.Product = 'NoSuchProduct'
        [SelfTest]::Has('an unknown product is a problem', ($o.Problems() -join ' '), 'not recognised')
        $o.Product = 'Auto'
        foreach ($good in @('MatchOS', 'en-us', 'fr-fr,de-de', 'zh-hans-cn', ' en-us ')) {
            $o.Language = $good
            [SelfTest]::Eq('language accepted: [' + $good + ']', $o.Problems().Length, 0)
        }
        foreach ($badLang in @('', 'english', 'e', 'en-us,', 'en_us', '12-34')) {
            $o.Language = $badLang
            [SelfTest]::Check('language refused: [' + $badLang + ']', ($o.Problems().Length -ge 1), '')
        }
        $o.Language = 'MatchOS'
        $o.Action = 'ScanTemplate'
        [SelfTest]::Check('scanning a file needs a file', ($o.Problems().Length -ge 1), '')
        $o.TemplatePath = 'Z:\definitely\missing.xlsx'
        [SelfTest]::Has('a missing file is named', ($o.Problems() -join ' '), 'was not found')
        $o.TemplatePath = ''

        $o = [LaunchOptions]::new()
        $o.Apps = [string[]]@('Word', 'Outlook')
        $o.AddOns = [string[]]@('Visio')
        $o.Language = 'en-us, fr-fr'
        $o.DryRun = $true
        $o.Demo = 'Quiet'
        $o.DemoFast = $true
        $a = $o.ToArgs('C:\Tools\Office Rescue\OfficeRescue.ps1', 'C:\Temp\stop.flag', 'C:\Work Dir', 'C:\Out', 4242)
        $flat = ' ' + ($a -join ' ') + ' '
        [SelfTest]::Has('arguments: script', $flat, 'OfficeRescue.ps1')
        [SelfTest]::Has('arguments: event stream', $flat, ' -EventStream ')
        [SelfTest]::Has('arguments: no relaunch', $flat, ' -NoElevate ')
        [SelfTest]::Has('arguments: never prompts', $flat, ' -Yes ')
        [SelfTest]::Has('arguments: the stop flag', $flat, ' -CancelFile C:\Temp\stop.flag ')
        [SelfTest]::Has('arguments: parent pid', $flat, ' -ParentPid 4242 ')
        [SelfTest]::Has('arguments: apps joined by commas', $flat, ' -Apps Word,Outlook ')
        [SelfTest]::Has('arguments: add-ons', $flat, ' -AddOns Visio ')
        [SelfTest]::Has('arguments: spaces in the language list are removed', $flat, ' -Language en-us,fr-fr ')
        [SelfTest]::Has('arguments: dry run', $flat, ' -DryRun ')
        [SelfTest]::Has('arguments: demo', $flat, ' -Demo Quiet ')
        [SelfTest]::Has('arguments: fast demo', $flat, ' -DemoFast ')
        $line = [ArgLine]::Join($a)
        [SelfTest]::Has('the joined line quotes the script path', $line, '"C:\Tools\Office Rescue\OfficeRescue.ps1"')
        [SelfTest]::Has('...and the work folder', $line, '"C:\Work Dir"')
        $o2 = [LaunchOptions]::new()
        $b = ' ' + (($o2.ToArgs('x.ps1', '', '', '', 0)) -join ' ') + ' '
        [SelfTest]::Lacks('no parent pid when none is given', $b, '-ParentPid')
        [SelfTest]::Lacks('no demo switches for a real run', $b, '-Demo')
        [SelfTest]::Lacks('no dry-run unless asked', $b, '-DryRun')
        [SelfTest]::Lacks('Fix Office for me does not ask for the manual removal itself (the engine does it by default)', $b, '-Aggressive')

        # "More options": each action shows, and passes on, only the options that do something for it
        [SelfTest]::Eq('the check offers only the deeper checks', ([LaunchOptions]::OptionsFor('Diagnose') -join ','), 'Deep')
        [SelfTest]::Eq('"Check and repair my Office" has no options', [LaunchOptions]::OptionsFor('Verify').Length, 0)
        [SelfTest]::Eq('Remove Office: preview, restore point, leftovers', ([LaunchOptions]::OptionsFor('Clean') -join ','), 'Preview,NoRestore,NoEscalate')
        [SelfTest]::Lacks('Remove Office has no Excel file', ([LaunchOptions]::OptionsFor('Clean') -join ','), 'Template')
        [SelfTest]::Has('Install Office takes the Excel file', ([LaunchOptions]::OptionsFor('Install') -join ','), 'Template')
        [SelfTest]::Lacks('...but not the restore point (nothing is removed)', ([LaunchOptions]::OptionsFor('Install') -join ','), 'NoRestore')
        [SelfTest]::Eq('Fix Office for me has all but the deeper checks', [LaunchOptions]::OptionsFor('Auto').Length, 6)
        $d = [LaunchOptions]::new()
        $d.Action = 'Diagnose'
        $d.DryRun = $true
        $d.KeepSource = $true
        $d.Deep = $true
        $d.NoEscalate = $true
        $d.TemplatePath = 'Z:\gone.xlsx'
        $d.DropUnused()
        [SelfTest]::Check('boxes ticked under another action do not count for the check', ((-not $d.DryRun) -and (-not $d.KeepSource) -and (-not $d.NoEscalate) -and $d.TemplatePath.Length -eq 0), '')
        [SelfTest]::Check('...the deeper checks still do', $d.Deep, '')
        [SelfTest]::Eq('...so a hidden Excel file cannot block the start', $d.Problems().Length, 0)
        $r = [LaunchOptions]::new()
        $r.Action = 'Clean'
        $r.Deep = $true
        $r.DropUnused()
        $rm = ' ' + (($r.ToArgs('x.ps1', '', '', '', 0)) -join ' ') + ' '
        [SelfTest]::Has('Remove Office clears stubborn leftovers by hand', $rm, ' -Aggressive ')
        [SelfTest]::Lacks('...and the deeper checks are not passed on', $rm, '-Deep')
        [SelfTest]::Has('...the summary says leftovers go too', $r.Summary(), 'its leftovers')
        $r.NoEscalate = $true
        $rm = ' ' + (($r.ToArgs('x.ps1', '', '', '', 0)) -join ' ') + ' '
        [SelfTest]::Lacks('...unless "official removal only" is ticked', $rm, '-Aggressive')
        [SelfTest]::Has('...which is passed on', $rm, ' -NoEscalate ')
        [SelfTest]::Has('...and the summary says so', $r.Summary(), 'own tools only')

        # what each action means for the Office on this PC
        $n = [LaunchOptions]::new()
        $n.OfficeHere = $false
        [SelfTest]::Has('Fix Office for me on a PC without Office simply installs it', $n.OfficeNote(), 'simply installs it')
        [SelfTest]::Check('...which is plain information, not a caution', (-not $n.OfficeCaution()), '')
        [SelfTest]::Has('...and the question does not promise to remove an Office', $n.Confirmation(), 'Clear what is left of an old Office')
        [SelfTest]::Lacks('...that is not there', $n.Confirmation(), 'Remove the Microsoft Office that is on this PC')
        $n.Action = 'Verify'
        [SelfTest]::Check('checking an Office that is not there cannot start', (-not $n.Possible()), '')
        [SelfTest]::Has('...and the note points to step 2', $n.OfficeNote(), 'Step 2: Fix Office for me')
        $n.Action = 'Clean'
        [SelfTest]::Has('Remove Office without an installed Office still clears leftovers', $n.OfficeNote(), 'clears what is left')
        [SelfTest]::Check('...and can start', $n.Possible(), '')
        $n.OfficeHere = $true
        $n.Action = 'Auto'
        [SelfTest]::Has('Fix Office for me with Office installed says it reinstalls it', $n.OfficeNote(), 'removes it and installs it again')
        [SelfTest]::Check('...as a caution', $n.OfficeCaution(), '')
        $n.Action = 'Install'
        [SelfTest]::Has('Install Office next to an installed Office adds the apps', $n.OfficeNote(), 'adds the apps you choose')
        $n.Action = 'Diagnose'
        [SelfTest]::Eq('the check needs no note', $n.OfficeNote(), '')
        $n.Action = 'Verify'
        [SelfTest]::Check('checking an installed Office can start', $n.Possible(), '')
        [SelfTest]::Eq('...and needs no note', $n.OfficeNote(), '')
        $n.Demo = 'Success'
        $n.OfficeHere = $false
        [SelfTest]::Check('a demo can always start', $n.Possible(), '')
    }

    # the "can fix" list, repair runs and what comes next
    static [void] TestFixes() {
        [Ui]::Step('Fix it for me: offers, repair runs and the next step')
        $t0 = [GuiSelfTest]::T0()
        $m = [RunModel]::new()
        $m.Action = 'Diagnose'
        $m.Apply([GuiSelfTest]::E('offer', @{ id = 'SERVICES'; title = 'Turn needed Windows services back on'; what = 'w'; time = 'a few seconds'; minutes = 1; restart = $false; internet = $false; ticked = $true; caution = ''; reason = 'Windows Installer service is disabled' }), $t0)
        $m.Apply([GuiSelfTest]::E('offer', @{ id = 'WINHEALTH'; title = 'Repair Windows system files'; what = 'w'; time = '15 to 45 minutes'; minutes = 45; restart = $true; internet = $true; ticked = $true; caution = 'c'; reason = 'r' }), $t0)
        $m.Apply([GuiSelfTest]::E('offer', @{ id = 'WINHEALTH'; title = 'Repair Windows system files'; what = 'w2'; time = '15 to 45 minutes'; minutes = 45; restart = $true; internet = $true; ticked = $false; caution = 'c'; reason = 'r' }), $t0)
        [SelfTest]::Eq('offers are kept, once per repair', $m.Offers.Count, 2)
        [SelfTest]::Check('...the newest version wins', ((-not $m.Offers[1].Ticked) -and $m.Offers[1].What -eq 'w2'), '')
        [SelfTest]::Eq('...in the order they came', $m.Offers[0].Id, 'SERVICES')
        $m.Apply([GuiSelfTest]::E('health', @{ office = 'none'; blockers = 0 }), $t0)
        $m.Apply([GuiSelfTest]::E('done', @{ code = 0; ok = $true; restart = $false; message = 'No Office is installed yet.' }), $t0)
        [SelfTest]::Has('after a check with offers, the next step is to tick and fix', $m.Next(), 'Fix the ticked problems')
        [SelfTest]::Eq('no Office and nothing blocking: next is Fix Office for me', $m.NextAction(), 'Auto')
        $m.Apply([GuiSelfTest]::E('finding', @{ id = 'PEND.REBOOT'; severity = 'Fail'; title = 'restart pending'; detail = ''; fix = ''; blocking = $true }), $t0)
        [SelfTest]::Eq('...but not while something still blocks the install', $m.NextAction(), '')
        [SelfTest]::Check('a pending restart shows the restart button', $m.NeedsRestart(), '')

        $h = [RunModel]::new()
        $h.Action = 'Diagnose'
        $h.Apply([GuiSelfTest]::E('health', @{ office = 'healthy'; blockers = 0 }), $t0)
        $h.Apply([GuiSelfTest]::E('done', @{ code = 0; ok = $true; restart = $false; message = 'Office is installed and looks healthy. Nothing needs fixing.' }), $t0)
        [SelfTest]::Eq('a healthy Office needs no next step', $h.NextAction(), '')
        [SelfTest]::Has('...and the advice says nothing was changed', $h.Next(), 'Nothing was changed')
        [SelfTest]::Check('...and no restart', (-not $h.NeedsRestart()), '')

        $r = [RunModel]::new()
        $r.Action = 'Repair'
        $r.Apply([GuiSelfTest]::E('plan', @{ phases = @(@{ id = 'fix-services'; title = 'Turn needed Windows services back on' }, @{ id = 'fix-winhealth'; title = 'Repair Windows system files' }) }), $t0)
        $r.Apply([GuiSelfTest]::E('phase', @{ id = 'fix-services'; state = 'start'; note = '' }), $t0)
        $r.Apply([GuiSelfTest]::E('progress', @{ text = 'Windows repair (DISM): 62%, 4m'; done = 62; total = 100 }), $t0)
        [SelfTest]::Eq('repair progress is a percentage', $r.ProgressTotal, 100)
        $r.Apply([GuiSelfTest]::E('fixed', @{ id = 'SERVICES'; title = 'Turn needed Windows services back on'; state = 'fixed'; message = 'Turned back on: Windows Installer.'; restart = $false }), $t0)
        $r.Apply([GuiSelfTest]::E('fixed', @{ id = 'WINHEALTH'; title = 'Repair Windows system files'; state = 'fixed'; message = 'Repaired.'; restart = $true }), $t0)
        $r.Apply([GuiSelfTest]::E('health', @{ office = 'none'; blockers = 0 }), $t0)
        $r.Apply([GuiSelfTest]::E('done', @{ code = 10; ok = $true; restart = $true; message = 'All done.' }), $t0)
        [SelfTest]::Eq('each repair result is kept', $r.Fixes.Count, 2)
        [SelfTest]::Eq('a fixed repair is drawn in green', $r.Fixes[0].Tone(), 'good')
        [SelfTest]::Eq('...and labelled in words', $r.Fixes[0].Label(), 'Fixed')
        [SelfTest]::Check('a repair that needs a restart shows the restart button', $r.NeedsRestart(), '')
        [SelfTest]::Has('...and the advice says to restart, then what comes next', $r.Next(), 'Restart Windows now')
        [SelfTest]::Has('...which is Fix Office for me', $r.Next(), 'Fix Office for me')
        [SelfTest]::Eq('after the repairs, next is Fix Office for me', $r.NextAction(), 'Auto')
        $f2 = [FixRow]::new()
        $f2.State = 'failed'
        [SelfTest]::Eq('a failed repair is drawn in red', $f2.Tone(), 'bad')
        $r.Fixes.Add($f2)
        [SelfTest]::Eq('no next step while a repair failed', $r.NextAction(), '')
        [SelfTest]::Has('the summary lists the repairs', $r.SummaryText(), '[Fixed] Repair Windows system files')

        $cl = [RunModel]::new()
        $cl.Action = 'Clean'
        $cl.Apply([GuiSelfTest]::E('done', @{ code = 0; ok = $true; restart = $false; message = 'Office is removed.' }), $t0)
        [SelfTest]::Eq('after removing Office, next is Install Office', $cl.NextAction(), 'Install')
        $cr = [RunModel]::new()
        $cr.Action = 'Clean'
        $cr.Apply([GuiSelfTest]::E('done', @{ code = 10; ok = $true; restart = $true; message = 'Office is removed. Restart Windows.' }), $t0)
        [SelfTest]::Eq('...also when Windows must restart first', $cr.NextAction(), 'Install')
        $ar = [RunModel]::new()
        $ar.Action = 'Auto'
        $ar.Apply([GuiSelfTest]::E('plan', @{ phases = @(@{ id = 'preflight'; title = 'Check this PC' }, @{ id = 'install'; title = 'Install Office' }) }), $t0)
        $ar.Apply([GuiSelfTest]::E('done', @{ code = 10; ok = $true; restart = $true; message = 'Restart Windows first.' }), $t0)
        [SelfTest]::Eq('a fix stopped for a restart goes on after it', $ar.NextAction(), 'Auto')
        $ai = [RunModel]::new()
        $ai.Action = 'Auto'
        $ai.Apply([GuiSelfTest]::E('plan', @{ phases = @(@{ id = 'preflight'; title = 'Check this PC' }, @{ id = 'install'; title = 'Install Office' }) }), $t0)
        $ai.Apply([GuiSelfTest]::E('phase', @{ id = 'install'; state = 'ok'; note = 'Installed' }), $t0)
        $ai.Apply([GuiSelfTest]::E('done', @{ code = 10; ok = $true; restart = $true; message = 'Installed. Restart Windows.' }), $t0)
        [SelfTest]::Eq('...but not once Office is installed', $ai.NextAction(), '')
        $dm = [RunModel]::new()
        $dm.Action = 'Repair'
        $dm.Demo = $true
        $dm.Apply([GuiSelfTest]::E('fixed', @{ id = 'WINHEALTH'; title = 'x'; state = 'fixed'; message = 'm'; restart = $true }), $t0)
        $dm.Apply([GuiSelfTest]::E('done', @{ code = 10; ok = $true; restart = $true; message = 'demo' }), $t0)
        [SelfTest]::Eq('a demo never suggests a next step', $dm.NextAction(), '')
        $pv = [RunModel]::new()
        $pv.Action = 'Clean'
        $pv.Preview = $true
        $pv.Apply([GuiSelfTest]::E('choice', @{ text = 'Restore point: one would be made before Office is removed.' }), $t0)
        $pv.Apply([GuiSelfTest]::E('choice', @{ text = 'Restore point: one would be made before Office is removed.' }), $t0)
        $pv.Apply([GuiSelfTest]::E('choice', @{ text = 'Leftovers: only Microsoft''s own tools would be used. Anything they leave behind would stay.' }), $t0)
        $pv.Apply([GuiSelfTest]::E('done', @{ code = 0; ok = $true; restart = $false; message = 'Preview finished: nothing was removed.' }), $t0)
        [SelfTest]::Eq('what the options did is kept, each line once', $pv.Choices.Count, 2)
        [SelfTest]::Check('...and the view is told to draw it', $pv.DirtyChoices, '')
        [SelfTest]::Eq('a preview of Remove Office offers no "Next: Install Office"', $pv.NextAction(), '')
        [SelfTest]::Has('...and says nothing was changed', $pv.Next(), 'only a preview')
        [SelfTest]::Has('...and how to do it for real', $pv.Next(), 'untick "Preview only"')
        [SelfTest]::Has('the copied summary lists the options', $pv.SummaryText(), 'Your options: Leftovers')
        [SelfTest]::Has('...and says Windows is not really restarted', $dm.Next(), 'This was a demo')

        $a = [RunModel]::new()
        $a.Action = 'Auto'
        $a.Apply([GuiSelfTest]::E('plan', @{ phases = @(@{ id = 'preflight'; title = 'Check this PC' }, @{ id = 'clean'; title = 'Remove old Office' }) }), $t0)
        $a.Apply([GuiSelfTest]::E('phase', @{ id = 'preflight'; state = 'start'; note = '' }), $t0)
        $a.Apply([GuiSelfTest]::E('phase', @{ id = 'fix-dns'; state = 'start'; note = '' }), $t0)
        $a.Apply([GuiSelfTest]::E('phase', @{ id = 'fix-dns'; state = 'ok'; note = 'The cache is cleared.' }), $t0)
        $a.Apply([GuiSelfTest]::E('phase', @{ id = 'fix-clock'; state = 'start'; note = '' }), $t0)
        [SelfTest]::Eq('a repair made on the way sits right below the check', $a.Steps[1].Id, 'fix-dns')
        [SelfTest]::Eq('...the next one below it', $a.Steps[2].Id, 'fix-clock')
        [SelfTest]::Eq('...and the plan''s next step after them', $a.Steps[3].Id, 'clean')
        [SelfTest]::Eq('a repair step gets its readable title', $a.Steps[1].Title, ([RepairCatalog]::Find('DNS')).Title)
        $a.Apply([GuiSelfTest]::E('phase', @{ id = 'preflight'; state = 'note'; note = 'Checking this PC again' }), $t0)
        [SelfTest]::Eq('back to the check when it says so', $a.PhaseId, 'preflight')

        # what the window asks before repairs start
        $o = [LaunchOptions]::new()
        $o.Action = 'Repair'
        [SelfTest]::Has('nothing ticked is a problem', ($o.Problems() -join ' '), 'Tick at least one')
        $o.Fix = [string[]]@('WINHEALTH', 'DNS')
        [SelfTest]::Eq('the ticked repairs make no problem', $o.Problems().Length, 0)
        [SelfTest]::Check('repairs change the system', $o.ChangesSystem(), '')
        [SelfTest]::Eq('the headline', $o.Headline(), 'Fix this PC')
        $ask = $o.Confirmation()
        [SelfTest]::Has('the question lists the repairs in run order', $ask, '1. Clear the network name cache')
        [SelfTest]::Has('...with the time', $ask, '15 to 45 minutes')
        [SelfTest]::Has('...the restart', $ask, 'restart at the end')
        [SelfTest]::Has('...and to save work first', $ask, 'Save your work')
        $args1 = ' ' + ($o.ToArgs('x.ps1', '', '', '', 0) -join ' ') + ' '
        [SelfTest]::Has('arguments: repair mode', $args1, ' -Mode Repair ')
        [SelfTest]::Has('arguments: the ticked repairs', $args1, ' -Fix WINHEALTH,DNS ')
        $o.Fix = [string[]]@('OFFICEQUICK')
        $o.OpenApps = [string[]]@('Word')
        [SelfTest]::Has('Office''s repair names the open apps it closes', $o.Confirmation(), 'Open now: Word')
        $o.Fix = [string[]]@('DNS')
        [SelfTest]::Lacks('...other repairs do not close Office', $o.Confirmation(), 'Open now')
        $o.Fix = [string[]]@()
        $o.Demo = 'Fixes'
        [SelfTest]::Eq('a repair demo needs nothing ticked', $o.Problems().Length, 0)
        $d = [LaunchOptions]::new()
        $d.Action = 'Diagnose'
        [SelfTest]::Has('the check says it lists what can be fixed', $d.Summary(), 'what OfficeRescue can fix')
        [SelfTest]::Has('Fix Office says it fixes small problems first', ([LaunchOptions]::new()).Confirmation(), 'fix small problems')
    }

    static [void] TestDrawing() {
        [Ui]::Step('Drawing helpers (heartbeat trace, icon, markup)')
        $pts = [Heartbeat]::Points(0.0, 1.0, 200.0, 56.0, 100)
        $pairs = @($pts -split ' ')
        [SelfTest]::Eq('101 points for 100 samples', $pairs.Count, 101)
        [SelfTest]::Check('numbers use a dot and a comma between x and y', ($pts -match '^\d+\.\d,\d+\.\d( \d+\.\d,\d+\.\d)*$'), '')
        $ys = [System.Collections.Generic.List[double]]::new()
        foreach ($p in $pairs) { $ys.Add([double]::Parse($p.Split(',')[1], [System.Globalization.CultureInfo]::InvariantCulture)) }
        $min = ($ys | Measure-Object -Minimum).Minimum
        $max = ($ys | Measure-Object -Maximum).Maximum
        [SelfTest]::Check('the trace stays inside its box', ($min -ge 0 -and $max -le 56), ('min ' + [string]$min + ' max ' + [string]$max))
        [SelfTest]::Check('a full-strength beat has a clear spike', ($min -lt 12), ('highest point at y=' + [string]$min))
        $flat = [Heartbeat]::Points(0.3, 0.0, 200.0, 56.0, 100)
        $distinct = @($flat -split ' ' | ForEach-Object { $_.Split(',')[1] } | Sort-Object -Unique)
        [SelfTest]::Eq('zero amplitude is a flat line', $distinct.Count, 1)
        [SelfTest]::Check('the phase moves the trace', ([Heartbeat]::Points(0.0, 1.0, 200.0, 56.0, 100) -ne [Heartbeat]::Points(0.25, 1.0, 200.0, 56.0, 100)), '')
        [SelfTest]::Check('one full cycle gives the same trace again', ([Heartbeat]::Points(0.0, 1.0, 200.0, 56.0, 100) -eq [Heartbeat]::Points(1.0, 1.0, 200.0, 56.0, 100)), '')
        [SelfTest]::Check('the signal peaks at the R wave', ([Heartbeat]::Signal(0.42) -gt 0.9 -and [Heartbeat]::Signal(0.9) -lt 0.05), '')

        $png = [BrandIcon]::Png()
        [SelfTest]::Check('the embedded icon is a PNG', ($png.Length -gt 1000 -and $png[0] -eq 137 -and $png[1] -eq 80 -and $png[2] -eq 78 -and $png[3] -eq 71), ('length ' + [string]$png.Length))
        $ico = [BrandIcon]::Ico()
        [SelfTest]::Check('the .ico header is valid', ($ico[0] -eq 0 -and $ico[1] -eq 0 -and $ico[2] -eq 1 -and $ico[3] -eq 0 -and $ico[4] -eq 1 -and $ico[5] -eq 0), '')
        [SelfTest]::Eq('the .ico holds the PNG after a 22-byte header', $ico.Length, ($png.Length + 22))
        [SelfTest]::Eq('the picture offset is 22', $ico[18], 22)
        [SelfTest]::Check('the PNG bytes are copied unchanged', ($ico[22] -eq 137 -and $ico[$ico.Length - 1] -eq $png[$png.Length - 1]), '')

        $x = [GuiXaml]::Window()
        $doc = $null
        try { $doc = [xml]$x } catch { [SelfTest]::Check('the window markup is well-formed XML', $false, $_.Exception.Message) }
        if ($null -ne $doc) {
            [SelfTest]::Check('the window markup is well-formed XML', $true, '')
            $nm = [System.Xml.XmlNamespaceManager]::new($doc.NameTable)
            $nm.AddNamespace('x', 'http://schemas.microsoft.com/winfx/2006/xaml')
            $nm.AddNamespace('p', 'http://schemas.microsoft.com/winfx/2006/xaml/presentation')
            $declared = [System.Collections.Generic.List[string]]::new()
            foreach ($n in $doc.SelectNodes('//*[@x:Name]', $nm)) {
                $inTemplate = $false
                $anc = $n.ParentNode
                while ($null -ne $anc) {
                    if ($anc.LocalName -eq 'ControlTemplate') { $inTemplate = $true }
                    $anc = $anc.ParentNode
                }
                if (-not $inTemplate) { $declared.Add([string]$n.GetAttribute('Name', 'http://schemas.microsoft.com/winfx/2006/xaml')) }
            }
            $names = [string[]][GuiXaml]::Names()
            $missing = @($names | Where-Object { $declared -notcontains $_ })
            $extra = @($declared | Where-Object { $names -notcontains $_ })
            [SelfTest]::Check('every name the code looks up exists in the markup', ($missing.Count -eq 0), ('missing: ' + ($missing -join ', ')))
            [SelfTest]::Check('every named element is listed for the code', ($extra.Count -eq 0), ('not listed: ' + ($extra -join ', ')))
            [SelfTest]::Eq('no name is declared twice', @($declared | Select-Object -Unique).Count, $declared.Count)
            [SelfTest]::Eq('no name is listed twice', @($names | Select-Object -Unique).Count, $names.Count)
            $keys = [System.Collections.Generic.List[string]]::new()
            foreach ($n in $doc.SelectNodes('//*[@x:Key]', $nm)) { $keys.Add([string]$n.GetAttribute('Key', 'http://schemas.microsoft.com/winfx/2006/xaml')) }
            $unknown = [System.Collections.Generic.List[string]]::new()
            foreach ($mt in [regex]::Matches($x, '\{StaticResource\s+([A-Za-z0-9_]+)\}')) {
                $k = $mt.Groups[1].Value
                if ($keys -notcontains $k) { $unknown.Add($k) }
            }
            [SelfTest]::Check('every {StaticResource} points at a resource that exists', ($unknown.Count -eq 0), ($unknown -join ', '))
            [SelfTest]::Check('the markup uses no data binding (all text is set from code)', (-not $x.Contains('{Binding')), '')
            $targets = [System.Collections.Generic.List[string]]::new()
            foreach ($n in $doc.SelectNodes('//@TargetName', $nm)) { $targets.Add([string]$n.Value) }
            $tpl = @('Bd', 'Dot', 'Tx')
            $badTarget = @($targets | Where-Object { $tpl -notcontains $_ })
            [SelfTest]::Check('every trigger targets a part that exists in its template', ($badTarget.Count -eq 0), ($badTarget -join ', '))
        }
        foreach ($st in @('pending', 'start', 'ok', 'warn', 'fail', 'skip')) {
            $ok = $true
            try { [void][xml][GuiXaml]::StepRow($st) } catch { $ok = $false }
            [SelfTest]::Check('step row "' + $st + '" is well-formed', $ok, '')
        }
        foreach ($tone in @('info', 'warn', 'bad', 'good')) {
            $ok = $true
            try { [void][xml][GuiXaml]::FindingCard($tone) } catch { $ok = $false }
            [SelfTest]::Check('finding card "' + $tone + '" is well-formed', $ok, '')
        }
        $fr = $null
        try { $fr = [xml][GuiXaml]::FixRow() } catch { $fr = $null }
        [SelfTest]::Check('the "can fix" row is well-formed', ($null -ne $fr), '')
        if ($null -ne $fr) { [SelfTest]::Eq('...a tick box holding three lines of text', $fr.DocumentElement.FirstChild.ChildNodes.Count, 3) }
        $ok = $true
        try { [void][xml][GuiXaml]::CauseCard() } catch { $ok = $false }
        [SelfTest]::Check('cause card is well-formed', $ok, '')
        $sx = [xml][GuiXaml]::StepRow('ok')
        [SelfTest]::Eq('a step row has an icon cell and a text cell', @($sx.DocumentElement.ChildNodes | Where-Object { $_.LocalName -ne 'Grid.ColumnDefinitions' }).Count, 2)
        $cx = [xml][GuiXaml]::CauseCard()
        [SelfTest]::Eq('a cause card has five text lines', $cx.DocumentElement.FirstChild.ChildNodes.Count, 5)
        $fx = [xml][GuiXaml]::FindingCard('warn')
        [SelfTest]::Eq('a finding card has three text lines', $fx.DocumentElement.FirstChild.ChildNodes.Count, 3)

        $argsText = [ShortcutMaker]::Arguments('C:\Tools\Office Rescue\OfficeRescue.ps1')
        [SelfTest]::Has('shortcut: opens the window', $argsText, '-Mode Gui -HideConsole')
        [SelfTest]::Has('shortcut: quotes the script path', $argsText, '"C:\Tools\Office Rescue\OfficeRescue.ps1"')
        [SelfTest]::Has('shortcut: single-threaded for WPF', $argsText, '-STA')
        [SelfTest]::Check('shortcut icon lives in the user profile', ([ShortcutMaker]::IconPath() -like '*officerescue.ico'), '')
        $c = [SelfTest]::NewCtx()
        $c.ScriptPath = ''
        [SelfTest]::Eq('no shortcut without a script file', [ShortcutMaker]::Create($c), '')
        [SelfTest]::Check('...and the reason is given', ([ShortcutMaker]::LastError.Length -gt 0), '')
        $lock = [App]::TakeEngineLock()
        [SelfTest]::Check('the engine lock can be taken', ($null -ne $lock), '')
        [App]::ReleaseEngineLock($lock)
        [App]::ReleaseEngineLock($null)
    }

    hidden static [bool] Drive([GuiController]$ctl, [int]$seconds) {
        $until = [datetime]::Now.AddSeconds($seconds)
        while ($ctl.Running() -and [datetime]::Now -lt $until) {
            $ctl.Tick([datetime]::Now)
            Start-Sleep -Milliseconds 50
        }
        $ctl.Tick([datetime]::Now)
        return (-not $ctl.Running())
    }

    hidden static [GuiController] NewController([RecordingView]$view, [string]$workDir) {
        $c = [SelfTest]::NewCtx()
        $c.WorkDir = $workDir
        $c.OutDir = $workDir
        $c.IsAdmin = $true
        $c.ScriptPath = [SelfTest]::ScriptPath
        return [GuiController]::new($c, $view, [SelfTest]::ScriptPath)
    }

    # The real pipeline: a second copy of this script plays a scripted run and the controller follows it.
    static [void] TestPipeline() {
        [Ui]::Step('Engine to window pipeline (a real child process plays scripted runs)')
        $script = [SelfTest]::ScriptPath
        if ([string]::IsNullOrEmpty($script) -or -not [System.IO.File]::Exists($script)) {
            [Ui]::Info('(the pipeline tests need the script file path and are skipped here)')
            return
        }
        $work = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(), 'officerescue-gui-test-' + [guid]::NewGuid().ToString('N'))
        [void][System.IO.Directory]::CreateDirectory($work)
        try {
            $view = [RecordingView]::new()
            $ctl = [GuiSelfTest]::NewController($view, $work)
            $o = [LaunchOptions]::new()
            $o.Demo = 'Success'
            $o.DemoFast = $true
            [SelfTest]::Check('the engine process starts', $ctl.Launch($o, [datetime]::Now), '')
            [SelfTest]::Check('the run page is shown', ($view.Calls -contains 'run'), '')
            [SelfTest]::Check('the run ends on its own', [GuiSelfTest]::Drive($ctl, 120), 'still running after 120 seconds')
            $m = $ctl.Model
            [SelfTest]::Eq('outcome of the success demo', $m.Outcome, 'ok')
            [SelfTest]::Eq('it has the five steps of a full fix', $m.Steps.Count, 5)
            $notOk = @($m.Steps | Where-Object { $_.State -ne 'ok' }).Count
            [SelfTest]::Eq('every step ended ok', $notOk, 0)
            [SelfTest]::Check('liveness reports arrived during the run', ($m.PulseCount -ge 3), ('reports: ' + [string]$m.PulseCount))
            [SelfTest]::Check('the view was asked to draw', ($view.Renders -gt 0), '')
            [SelfTest]::Check('a finished run is no longer running', (-not $ctl.Running()), '')
            [SelfTest]::Has('the engine''s own closing message is kept', $m.Message, 'demo')
            [SelfTest]::Eq('what the options did arrives as two lines', $m.Choices.Count, 2)
            [SelfTest]::Has('...the restore point', ($m.Choices -join ' '), 'Restore point: made')
            [SelfTest]::Has('...and the leftovers', ($m.Choices -join ' '), 'Leftovers: none')
            [SelfTest]::Check('the stop flag file is cleaned up', (@(Get-ChildItem -Path $work -Filter 'cancel-*.flag' -ErrorAction SilentlyContinue).Count -eq 0), '')
            $again = $ctl.Launch($o, [datetime]::Now)
            [SelfTest]::Check('a second run can start after the first', $again, '')
            [void][GuiSelfTest]::Drive($ctl, 120)
            [SelfTest]::Check('...and ends too', (-not $ctl.Running()), '')
            $ctl.Dispose()

            $view2 = [RecordingView]::new()
            $ctl2 = [GuiSelfTest]::NewController($view2, $work)
            $o2 = [LaunchOptions]::new()
            $o2.Demo = 'Locked'
            $o2.DemoFast = $true
            [void]$ctl2.Launch($o2, [datetime]::Now)
            [void][GuiSelfTest]::Drive($ctl2, 120)
            [SelfTest]::Eq('the "found a blocker" demo fails cleanly', $ctl2.Model.Outcome, 'failed')
            [SelfTest]::Check('...with a blocking finding', $ctl2.Model.HasBlockingFinding(), '')
            [SelfTest]::Check('...whose title names the problem', (@($ctl2.Model.Findings | Where-Object { $_.Title -like '*Segurazo*' }).Count -ge 1), '')
            [SelfTest]::Check('...and the window is told what it can fix', (@($ctl2.Model.Offers | Where-Object { $_.Id -eq 'SERVICES' }).Count -eq 1), '')
            [SelfTest]::Has('...and how to start that', $ctl2.Model.Next(), 'Fix the ticked problems')
            $ctl2.Dispose()

            $viewF = [RecordingView]::new()
            $ctlF = [GuiSelfTest]::NewController($viewF, $work)
            $oF = [LaunchOptions]::new()
            $oF.Action = 'Repair'
            $oF.Demo = 'Fixes'
            $oF.DemoFast = $true
            [SelfTest]::Check('the repair demo starts', $ctlF.Launch($oF, [datetime]::Now), '')
            [void][GuiSelfTest]::Drive($ctlF, 120)
            [SelfTest]::Eq('the repair demo ends asking for a restart', $ctlF.Model.Outcome, 'restart')
            [SelfTest]::Eq('...with one step per repair', $ctlF.Model.Steps.Count, 3)
            [SelfTest]::Eq('...and one result per repair', $ctlF.Model.Fixes.Count, 3)
            [SelfTest]::Eq('...every step ended ok', @($ctlF.Model.Steps | Where-Object { $_.State -ne 'ok' }).Count, 0)
            [SelfTest]::Has('...and it says it was a demo', $ctlF.Model.Next(), 'This was a demo')
            $ctlF.Dispose()

            $view3 = [RecordingView]::new()
            $ctl3 = [GuiSelfTest]::NewController($view3, $work)
            $o3 = [LaunchOptions]::new()
            $o3.Demo = 'DiskErrors'
            $o3.DemoFast = $true
            [void]$ctl3.Launch($o3, [datetime]::Now)
            [void][GuiSelfTest]::Drive($ctl3, 120)
            [SelfTest]::Eq('the disk-error demo fails', $ctl3.Model.Outcome, 'failed')
            $disk = @($ctl3.Model.Causes | Where-Object { $_.Id -eq 'DISK.ERRORS' })
            [SelfTest]::Eq('the real cause (the disk) is named', $disk.Count, 1)
            [SelfTest]::Check('...and it says a retry is pointless', ($disk.Count -eq 1 -and $disk[0].NoRetry), '')
            [SelfTest]::Has('...and the next step says to back up first', $ctl3.Model.Next(), 'Do not run it again')
            $ctl3.Dispose()

            $view4 = [RecordingView]::new()
            $ctl4 = [GuiSelfTest]::NewController($view4, $work)
            $o4 = [LaunchOptions]::new()
            $o4.Action = 'NotAMode'
            [void]$ctl4.Launch($o4, [datetime]::Now)
            [void][GuiSelfTest]::Drive($ctl4, 60)
            [SelfTest]::Eq('an engine that cannot start is reported as a crash', $ctl4.Model.Outcome, 'crashed')
            [SelfTest]::Check('...with what it printed', ($ctl4.Model.Message.Length -gt 20), $ctl4.Model.Message)
            [SelfTest]::Check('...and the window can start again afterwards', (-not $ctl4.Running()), '')
            $ctl4.Dispose()

            $view5 = [RecordingView]::new()
            $ctl5 = [GuiSelfTest]::NewController($view5, $work)
            $o5 = [LaunchOptions]::new()
            $o5.Demo = 'Success'
            [void]$ctl5.Launch($o5, [datetime]::Now)
            $until = [datetime]::Now.AddSeconds(4)
            while ([datetime]::Now -lt $until) { $ctl5.Tick([datetime]::Now); Start-Sleep -Milliseconds 100 }
            [SelfTest]::Check('a live run is still running after 4 seconds', $ctl5.Running(), '')
            [SelfTest]::Check('...and live news has arrived', ($ctl5.Model.EventCount -gt 3), ('events: ' + [string]$ctl5.Model.EventCount))
            $ctl5.Stop([datetime]::Now)
            [SelfTest]::Check('Stop asked for a confirmation', ($view5.Calls -contains 'confirm:Stop OfficeRescue?'), '')
            [SelfTest]::Check('the badge says STOPPING at once', ($ctl5.Model.Live([datetime]::Now).Headline -eq 'STOPPING'), '')
            [void][GuiSelfTest]::Drive($ctl5, 30)
            [SelfTest]::Check('the engine stops by itself at a safe point', (-not $ctl5.Running()), 'still running 30 seconds after Stop')
            [SelfTest]::Eq('outcome after Stop', $ctl5.Model.Outcome, 'cancelled')
            $ctl5.Dispose()

            $view6 = [RecordingView]::new()
            $ctl6 = [GuiSelfTest]::NewController($view6, $work)
            $o6 = [LaunchOptions]::new()
            $o6.Demo = 'Success'
            [void]$ctl6.Launch($o6, [datetime]::Now)
            $until = [datetime]::Now.AddSeconds(3)
            while ([datetime]::Now -lt $until) { $ctl6.Tick([datetime]::Now); Start-Sleep -Milliseconds 100 }
            [SelfTest]::Check('closing the window while it works asks first', $ctl6.CanClose([datetime]::Now), '')
            [SelfTest]::Check('...and the work is ended afterwards', (-not $ctl6.Running()), '')
            [SelfTest]::Check('...with a confirmation', ($view6.Calls -contains 'confirm:Close OfficeRescue?'), '')
            $ctl6.Dispose()

            $view7 = [RecordingView]::new()
            $ctl7 = [GuiSelfTest]::NewController($view7, $work)
            $o7 = [LaunchOptions]::new()
            $o7.Demo = 'Success'
            $view7.ConfirmAnswer = $false
            [void]$ctl7.Launch($o7, [datetime]::Now)
            [SelfTest]::Check('the run starts', $ctl7.Running(), '')
            [SelfTest]::Check('answering "keep going" keeps the window open', (-not $ctl7.CanClose([datetime]::Now)), '')
            [SelfTest]::Check('...and the work continues', $ctl7.Running(), '')
            $ctl7.Dispose()

            $view8 = [RecordingView]::new()
            $ctl8 = [GuiSelfTest]::NewController($view8, $work)
            $o8 = [LaunchOptions]::new()
            $o8.Apps = [string[]]@()
            [SelfTest]::Check('bad choices are refused before anything starts', (-not $ctl8.Launch($o8, [datetime]::Now)), '')
            [SelfTest]::Check('...with an explanation', ($view8.Calls -contains 'notify:Please check your choices'), '')
            [SelfTest]::Check('...and nothing is running', (-not $ctl8.Running()), '')
            $o9 = [LaunchOptions]::new()
            $ctl8.Ctx.IsAdmin = $false
            [SelfTest]::Check('a change without administrator rights is refused', (-not $ctl8.Launch($o9, [datetime]::Now)), '')
            [SelfTest]::Check('...with an explanation', ($view8.Calls -contains 'notify:Administrator rights needed'), '')
            $ctl8.Ctx.IsAdmin = $true
            $view8.ConfirmAnswer = $false
            [SelfTest]::Check('answering "not yet" to the question starts nothing', (-not $ctl8.Launch($o9, [datetime]::Now)), '')
            $ctl8.Dispose()
        }
        finally {
            try { [System.IO.Directory]::Delete($work, $true) } catch { }
        }
    }

    # An Excel file checked through the engine, the way the window's Tools menu does it.
    static [void] TestTemplateRun() {
        [Ui]::Step('Excel file check through the engine process')
        $script = [SelfTest]::ScriptPath
        if ([string]::IsNullOrEmpty($script) -or -not [System.IO.File]::Exists($script)) {
            [Ui]::Info('(skipped here)')
            return
        }
        $zt = [ZipUtil]::ZipFileType()
        if ($null -eq $zt) { [SelfTest]::Check('the zip library loads', $false, ''); return }
        $work = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(), 'officerescue-gui-test-' + [guid]::NewGuid().ToString('N'))
        [void][System.IO.Directory]::CreateDirectory($work)
        $book = [System.IO.Path]::Combine($work, 'sample.xlsx')
        try {
            $za = $zt::Open($book, 'Create')
            try {
                [SelfTest]::AddEntry($za, 'xl/workbook.xml', '<workbook/>')
                [SelfTest]::AddEntry($za, 'xl/worksheets/sheet1.xml', '<worksheet><sheetData><row r="1"><c r="A1"><f>_xlfn.XLOOKUP(1,A:A,B:B)</f></c></row></sheetData></worksheet>')
            }
            finally { $za.Dispose() }
            $view = [RecordingView]::new()
            $ctl = [GuiSelfTest]::NewController($view, $work)
            $o = [LaunchOptions]::new()
            $o.Action = 'ScanTemplate'
            $o.TemplatePath = $book
            [SelfTest]::Check('the check starts', $ctl.Launch($o, [datetime]::Now), '')
            [void][GuiSelfTest]::Drive($ctl, 90)
            [SelfTest]::Eq('the check succeeds', $ctl.Model.Outcome, 'ok')
            $f = @($ctl.Model.Findings | Where-Object { $_.Id -eq 'TEMPLATE.LEVEL' })
            [SelfTest]::Eq('the answer arrives as one finding', $f.Count, 1)
            [SelfTest]::Check('...which names the edition', ($f.Count -eq 1 -and $f[0].Title -like '*Excel 2021*'), $(if ($f.Count -eq 1) { $f[0].Title } else { 'no finding' }))
            [SelfTest]::Check('...and lists the functions that need it', ($f.Count -eq 1 -and $f[0].Detail -like '*XLOOKUP*'), '')

            # "Install Office" with an Excel file that needs a newer Office than the chosen one: the preview
            # stops before any change and says why, like a real run would
            if ([EnvUtil]::OnWindows()) {
                $p = [LaunchOptions]::new()
                $p.Action = 'Install'
                $p.Product = '2019-HomeBusiness'
                $p.TemplatePath = $book
                $p.DryRun = $true
                [SelfTest]::Check('a preview install starts', $ctl.Launch($p, [datetime]::Now), '')
                [void][GuiSelfTest]::Drive($ctl, 90)
                $pm = $ctl.Model
                [SelfTest]::Check('...it is marked as a preview', ($pm.Preview -and $pm.Title -like 'Preview:*'), $pm.Title)
                [SelfTest]::Eq('...it stops: Office 2019 is too old for the file', $pm.Outcome, 'failed')
                [SelfTest]::Check('...with a finding that stops the install (so "Try anyway" is offered)', $pm.HasBlockingFinding(), '')
                $said = $pm.Choices -join ' '
                [SelfTest]::Has('...the options say the preview changes nothing', $said, 'Preview only')
                [SelfTest]::Has('...and what the Excel file needs', $said, 'sample.xlsx: it needs Excel 2021 or newer')
                [SelfTest]::Has('...and that nothing was changed', $said, 'Nothing was changed')
                [SelfTest]::Has('...the advice names a newer product', $pm.Message, 'Choose a newer product')
                [SelfTest]::Has('...and the hint says a real run would stop too', $pm.Next(), 'a real run would stop here too')
                [SelfTest]::Eq('...no next step is offered after a preview', $pm.NextAction(), '')
            }
            else { [Ui]::Info('(the install preview with an Excel file runs on Windows only)') }
            $ctl.Dispose()
        }
        finally {
            try { [System.IO.Directory]::Delete($work, $true) } catch { }
        }
    }
}

class App {
    static [void] Banner([Ctx]$ctx) {
        [Ui]::Line('', '')
        [Ui]::Line('  OfficeRescue ' + $ctx.Version + '  -  diagnose, clean and install Microsoft Office the official way', 'Cyan')
        [Ui]::Line('  by pyzain (github.com/pyzain). It never activates, cracks or licenses anything.', 'DarkGray')
        $who = 'standard user'
        if ($ctx.IsAdmin) { $who = 'administrator' }
        [Ui]::Line('  PowerShell ' + $ctx.PSVer + ' (' + $ctx.PSEdition + '), running as ' + $who, 'DarkGray')
        if ($ctx.DryRun) { [Ui]::Line('  DRY RUN: nothing will be changed.', 'Yellow') }
    }

    # Windows PowerShell 5.1 on older .NET defaults to TLS 1.0/1.1, which Microsoft's servers refuse.
    static [void] EnableTls() {
        try {
            $current = [System.Net.ServicePointManager]::SecurityProtocol
            [System.Net.ServicePointManager]::SecurityProtocol = ($current -bor [System.Net.SecurityProtocolType]::Tls12)
        }
        catch { }
    }

    # folders
    # The work folder is always a folder that is clearly ours, so the Cleaner's allow-list can trust it.
    static [string] ResolveWorkDir([Ctx]$ctx, [string]$requested) {
        $p = ''
        if (-not [string]::IsNullOrWhiteSpace($requested)) {
            try { $p = [System.IO.Path]::GetFullPath($requested.Trim().Trim([char]'"')) } catch { $p = '' }
            if ($p.Length -gt 0) {
                $leaf = [System.IO.Path]::GetFileName($p.TrimEnd([char]'\'))
                if ($leaf -notmatch '(?i)OfficeRescue') { $p = [System.IO.Path]::Combine($p, 'OfficeRescue') }
            }
        }
        if ($p.Length -eq 0) {
            $base = ''
            if ($ctx.IsAdmin) { $base = [EnvUtil]::Get('ProgramData') } else { $base = [EnvUtil]::Get('LOCALAPPDATA') }
            if ([string]::IsNullOrEmpty($base)) { $base = [System.IO.Path]::GetTempPath() }
            $p = [System.IO.Path]::Combine($base, 'OfficeRescue')
        }
        # setup.exe is unreliable with non-ASCII characters in the source path
        if ($p -match '[^\x20-\x7E]') {
            $drive = [EnvUtil]::Get('SystemDrive')
            if ([string]::IsNullOrEmpty($drive)) { $drive = 'C:' }
            $p = $drive + '\OfficeRescue-Work'
            [Ui]::Warn('The default work folder has non-ASCII characters; using ' + $p + ' instead.')
        }
        return $p
    }

    # Folders to try for the reports, best first. OfficeRescue's own folder is skipped when it is installed in
    # Program Files, so the reports end up where the person can find them.
    static [string[]] OutDirCandidates([Ctx]$ctx, [string]$requested) {
        $cands = [System.Collections.Generic.List[string]]::new()
        if (-not [string]::IsNullOrWhiteSpace($requested)) { $cands.Add($requested.Trim().Trim([char]'"')) }
        else {
            if ($ctx.ScriptDir -and -not [FsUtil]::IsUnderProgramFiles($ctx.ScriptDir)) { $cands.Add([System.IO.Path]::Combine($ctx.ScriptDir, 'OfficeRescue-Reports')) }
            $desk = ''
            try { $desk = [Environment]::GetFolderPath('Desktop') } catch { $desk = '' }
            if ($desk) { $cands.Add([System.IO.Path]::Combine($desk, 'OfficeRescue-Reports')) }
            $cands.Add([System.IO.Path]::Combine([System.IO.Path]::GetTempPath(), 'OfficeRescue-Reports'))
        }
        return $cands.ToArray()
    }

    static [string] ResolveOutDir([Ctx]$ctx, [string]$requested) {
        return [FsUtil]::FirstWritable([App]::OutDirCandidates($ctx, $requested))
    }

    static [void] Prepare([Ctx]$ctx, [string]$workReq, [string]$outReq) {
        $ctx.Stamp = [Fmt]::Stamp()
        $ctx.Redactor = [Redactor]::new()
        $ctx.Report = [Report]::new($ctx.Redactor)
        $needsWork = (@('SelfTest', 'ScanTemplate') -notcontains $ctx.Mode)
        $logPath = ''
        $notes = [System.Collections.Generic.List[string]]::new()
        if ($needsWork) {
            $ctx.WorkDir = [App]::ResolveWorkDir($ctx, $workReq)
            try {
                if ($ctx.IsAdmin -and [EnvUtil]::OnWindows()) {
                    # never trust a folder that another account could have prepared (see WorkFolder)
                    $wf = [WorkFolder]::Prepare($ctx.WorkDir)
                    $ctx.WorkDir = [string]$wf.Path
                    $ctx.WorkProblem = [string]$wf.Problem
                    foreach ($n in $wf.Notes) { $notes.Add([string]$n); [Ui]::Warn([string]$n) }
                    if ($ctx.WorkProblem) { [Ui]::Warn($ctx.WorkProblem) }
                }
                else { [void][FsUtil]::EnsureDir($ctx.WorkDir) }
                if (-not $ctx.WorkProblem) {
                    $logs = [FsUtil]::EnsureDir([EnvUtil]::Join($ctx.WorkDir, 'logs'))
                    $logPath = [EnvUtil]::Join($logs, 'OfficeRescue-' + $ctx.Stamp + '.log')
                }
            }
            catch {
                [Ui]::Warn('Work folder problem: ' + $_.Exception.Message)
                if ($ctx.IsAdmin -and [EnvUtil]::OnWindows() -and -not $ctx.WorkProblem) { $ctx.WorkProblem = 'The work folder could not be prepared: ' + $_.Exception.Message }
            }
            $ctx.OutDir = [App]::ResolveOutDir($ctx, $outReq)
        }
        $ctx.Log = [Logger]::new($logPath, $ctx.Redactor)
        $ctx.Log.Info('OfficeRescue ' + $ctx.Version + ', mode ' + $ctx.Mode + ', PowerShell ' + $ctx.PSVer + ', admin ' + [string]$ctx.IsAdmin)
        foreach ($n in $notes) { $ctx.Log.Warn($n) }
    }

    static [void] NewReport([Ctx]$ctx) {
        $ctx.Report = [Report]::new($ctx.Redactor)
    }

    static [bool] RequireAdmin([Ctx]$ctx) {
        if ($ctx.IsAdmin -or $ctx.DryRun) { return $true }
        [Ui]::Fail('This action needs administrator rights. Start Windows PowerShell with "Run as administrator" and run the tool again (or add -DryRun to preview).')
        return $false
    }

    # console output
    static [void] PrintFindings([Report]$rep) {
        $shown = 0
        for ($s = 4; $s -ge 2; $s--) {
            foreach ($f in $rep.Findings) {
                if ([int]$f.Severity -ne $s) { continue }
                $flag = ''
                if ($f.Blocking) { $flag = '  [blocks install]' }
                $line = $f.Id + '  ' + $f.Title + $flag
                [EventBus]::Emit('finding', @{ id = $f.Id; severity = [string]$f.Severity; title = $f.Title; detail = [string]$f.Detail; fix = [string]$f.Remedy; blocking = [bool]$f.Blocking })
                if ($s -ge 3) { [Ui]::Fail($line) } else { [Ui]::Warn($line) }
                if ($f.Detail) { [Ui]::Info('why: ' + [Fmt]::Trunc($f.Detail, 220)) }
                if ($f.Remedy) { [Ui]::Info('fix: ' + [Fmt]::Trunc($f.Remedy, 220)) }
                $shown++
            }
        }
        if ($shown -eq 0) { [Ui]::Ok('No warnings or failures.') }
    }

    static [void] PrintSummary([Ctx]$ctx, [object]$hyps, [string]$next) {
        $rep = $ctx.Report
        [Ui]::Head('Result')
        [Ui]::Line('  critical ' + [string]$rep.Count([Severity]::Critical) + '   fail ' + [string]$rep.Count([Severity]::Fail) + '   warn ' + [string]$rep.Count([Severity]::Warn) + '   ok ' + [string]$rep.Count([Severity]::Pass), 'White')
        [EventBus]::Emit('counts', @{ critical = [int]$rep.Count([Severity]::Critical); fail = [int]$rep.Count([Severity]::Fail); warn = [int]$rep.Count([Severity]::Warn); pass = [int]$rep.Count([Severity]::Pass) })
        [Ui]::Line('', '')
        [App]::PrintFindings($rep)
        $list = @()
        if ($null -ne $hyps) { $list = @($hyps) }
        if ($list.Count -gt 0) {
            [Ui]::Line('', '')
            [Ui]::Step('Most likely root causes')
            $n = 0
            foreach ($h in $list) {
                $n++
                if ($n -gt 3) { break }
                [Ui]::Info([string]$n + '. ' + $h.Title + '  (' + $h.Strength() + ')')
                $str = 1
                if ($h.Score -ge 60) { $str = 3 }
                elseif ($h.Score -ge 40) { $str = 2 }
                $proof = @($h.Evidence | Select-Object -First 3)
                [EventBus]::Emit('cause', @{ id = ('HYP.' + [string]$h.Id); strength = $str; title = [string]$h.Title; detail = ($proof -join '  |  '); fix = [string]$h.Plan; noRetry = $false; restart = $false })
            }
        }
        [Ui]::Line('', '')
        [Ui]::Step('Next step')
        [Ui]::Info($next)
    }

    # Writes the redacted .txt and .json report; returns @(txtPath, jsonPath) or an empty array.
    static [string[]] WriteReports([Ctx]$ctx, [object]$hyps, [string]$next) {
        $paths = [System.Collections.Generic.List[string]]::new()
        if ([string]::IsNullOrEmpty($ctx.OutDir)) {
            [Ui]::Warn('No writable report folder was found; the report is only shown on screen.')
            return $paths.ToArray()
        }
        try {
            $meta = [ordered]@{ mode = $ctx.Mode; elevated = $ctx.IsAdmin; 'next step' = $next }
            $text = $ctx.Report.ToText($hyps, $ctx.Version, $meta)
            $json = $ctx.Report.ToJson($hyps, $ctx.Version, $meta)
            $stem = [EnvUtil]::Join($ctx.OutDir, 'OfficeRescue-report-' + $ctx.Stamp)
            [System.IO.File]::WriteAllText($stem + '.txt', $text, [System.Text.UTF8Encoding]::new($true))
            [System.IO.File]::WriteAllText($stem + '.json', $json, [System.Text.UTF8Encoding]::new($false))
            $paths.Add($stem + '.txt')
            $paths.Add($stem + '.json')
            $ctx.Log.Info('report written: ' + $stem + '.txt')
            [EventBus]::Emit('report', @{ txt = ($stem + '.txt'); json = ($stem + '.json') })
            if (-not $ctx.NoClipboard) {
                try {
                    Set-Clipboard -Value $text -ErrorAction Stop
                    [Ui]::Ok('The redacted report is also on your clipboard: paste it into the chat.')
                }
                catch { [Ui]::Info('(Could not copy the report to the clipboard; use the file instead.)') }
            }
        }
        catch { [Ui]::Warn('Could not write the report: ' + $_.Exception.Message) }
        return $paths.ToArray()
    }

    # Excel template
    # Returns the highest Excel level the workbook needs (0-7), or -1 when it could not be read.
    static [int] ScanTemplate([Ctx]$ctx) {
        $path = $ctx.TemplatePath
        if ([string]::IsNullOrWhiteSpace($path)) {
            if (-not $ctx.Interactive) {
                [Ui]::Fail('Give the workbook with -TemplatePath.')
                return -1
            }
            $path = [Ui]::Ask('Path of the .xlsx / .xlsm / .xltx file (you can drag it into this window)', '')
        }
        $path = $path.Trim().Trim([char]'"')
        if ($path.Length -eq 0) { return -1 }
        $res = [TemplateScanner]::Scan($path)
        $name = [System.IO.Path]::GetFileName($path)
        foreach ($l in [TemplateScanner]::Lines($res, $name)) { [Ui]::Info($l) }
        $ctx.Log.Info('template scan: ok=' + [string]$res.Ok + ' minimum level ' + [string]$res.MaxRank)
        if (-not [bool]$res.Ok) { return -1 }
        return [int]$res.MaxRank
    }

    static [string] ChooseProduct([int]$need, [string]$suggested) {
        $all = [Catalog]::All()
        [Ui]::Head('Which Office do you want to install?')
        [Ui]::Info('Pick the product that matches the licence you will activate with (subscription or one-time purchase).')
        [Ui]::Info('This tool only installs. Excel 2019 and older have no XLOOKUP, dynamic arrays or LET.')
        if ($need -ge 0) { [Ui]::Info('The template needs ' + [FunctionTable]::LevelName($need) + ' or newer; products that qualify are marked with *.') }
        $default = 1
        for ($i = 0; $i -lt $all.Length; $i++) { if ($all[$i].Key -ieq $suggested) { $default = $i + 1 } }
        if ($default -gt 1) { [Ui]::Info('This PC has (or had) ' + $all[$default - 1].Label + '. Press Enter to install it again, so the licence bought for it still works.') }
        for ($i = 0; $i -lt $all.Length; $i++) {
            $p = $all[$i]
            $mark = ' '
            if ($need -ge 0 -and [Catalog]::LevelRank([string]$p.Family) -ge $need) { $mark = '*' }
            $note = ''
            if ($p.Family -eq '2019') { $note = '  (not recommended)' }
            elseif (-not $p.Verified) { $note = '  (id unverified)' }
            [Ui]::Line('  ' + $mark + '[' + ([string]($i + 1)).PadLeft(2) + '] ' + $p.Label + $note, 'White')
        }
        $answer = [Ui]::Ask('Number, catalog key or ODT product id (Enter = ' + [string]$default + ')', [string]$default)
        if ($answer -match '^\d+$') {
            $n = [int]$answer
            if ($n -ge 1 -and $n -le $all.Length) { return [string]$all[$n - 1].Key }
        }
        $found = [Catalog]::Find($answer)
        if ($null -ne $found) { return [string]$found.Key }
        [Ui]::Warn('Not recognised; using Microsoft 365 apps (M365-Home).')
        return 'M365-Home'
    }

    # Settles the product (chooser when someone is at the keyboard) and checks it against the Excel file.
    # Returns Success; Cancelled when the person backs out; Failed when the window stops before any change
    # because the Office would be too old for the file.
    static [int] PrepareProduct([Ctx]$ctx) {
        $need = -1
        $file = ''
        if (-not [string]::IsNullOrWhiteSpace($ctx.TemplatePath)) {
            [Ui]::Step('Reading the Excel template to see which Office version it needs')
            $file = [System.IO.Path]::GetFileName(([string]$ctx.TemplatePath).Trim().Trim([char]'"'))
            $need = [App]::ScanTemplate($ctx)
            if ($need -lt 0) { [Ui]::Choice('Excel file ' + $file + ': it could not be read, so it did not decide which Office is installed (the details say why).') }
        }
        $auto = ([string]::IsNullOrWhiteSpace($ctx.ProductKey) -or ($ctx.ProductKey -ieq 'Auto'))
        if ($auto) {
            # "Choose for me" means the Office the person already owns, when OfficeRescue can tell which one it is
            $owned = [OwnedOffice]::Read($ctx.WorkDir)
            $pick = $owned.Choice()
            if ($ctx.Interactive -and (-not $ctx.Yes)) { $ctx.ProductKey = [App]::ChooseProduct($need, $pick) }
            else {
                $ctx.ProductKey = $pick
                if ($owned.ChoiceSource()) {
                    $label = [string]([Catalog]::Find($pick)).Label
                    [Ui]::Info('No product given: installing ' + $label + ' again, the Office this PC has (or had), so the licence bought for it still works.')
                }
                else { [Ui]::Info('No product given: using the Microsoft 365 apps (M365-Home), which have every Excel function.') }
            }
        }
        if ($need -ge 0) {
            $needText = [FunctionTable]::LevelName($need) + ' or newer'
            if ($need -ge 7) { $needText = 'Microsoft 365' }
            $prod = [Catalog]::Find($ctx.ProductKey)
            if (($null -ne $prod) -and ([Catalog]::LevelRank([string]$prod.Family) -lt $need)) {
                $older = 'Excel file ' + $file + ': it needs ' + $needText + ', but ' + $prod.Label + ' is older, so some of its formulas would show #NAME?.'
                [Ui]::Warn($prod.Label + ' is older than this template needs (' + [FunctionTable]::LevelName($need) + '). Some formulas would show #NAME? in Excel.')
                if ([EventBus]::Enabled -and -not $ctx.Force) {
                    # the window cannot ask: stop before anything is changed, and let the person decide
                    $better = [string]([Catalog]::Find([TemplateScanner]::SuggestProduct($need))).Label
                    [Ui]::Choice($older + ' Nothing was changed.')
                    [EventBus]::Emit('finding', @{ id = 'TEMPLATE.TOO.OLD'; severity = 'Fail'; title = ($prod.Label + ' is too old for ' + $file); detail = ('The file uses functions from ' + $needText + '. In ' + $prod.Label + ' those formulas would show #NAME?.'); fix = ('Choose a newer product under Product, for example ' + $better + ', or press "Try anyway" to install ' + $prod.Label + ' all the same.'); blocking = $true })
                    $ctx.ResultMessage = 'Nothing was changed. ' + $file + ' needs ' + $needText + ', and ' + $prod.Label + ' is older. Choose a newer product (for example ' + $better + '), or press "Try anyway".'
                    return [int][ExitCode]::Failed
                }
                if (-not [Ui]::Confirm('Install it anyway?', $ctx.Yes, $ctx.Interactive)) { return [int][ExitCode]::Cancelled }
                if ($ctx.DryRun) { [Ui]::Choice($older + ' It would be installed anyway, as you chose.') }
                else { [Ui]::Choice($older + ' It is installed anyway, as you chose.') }
            }
            elseif ($null -ne $prod) { [Ui]::Choice('Excel file ' + $file + ': it needs ' + $needText + '. ' + $prod.Label + ' has that, so its formulas will work.') }
            else { [Ui]::Choice('Excel file ' + $file + ': it needs ' + $needText + '.') }
        }
        return [int][ExitCode]::Success
    }

    # modes
    static [int] Diagnose([Ctx]$ctx, [string]$failure) {
        [Ui]::Head('Diagnose: read-only health report')
        [EventBus]::Phase('diagnose', 'start', 'Collecting information (nothing is changed)')
        [Ui]::Info('Nothing is changed. Every line of the report is redacted (user, computer, SIDs, e-mail, IP, MAC, keys).')
        [App]::NewReport($ctx)
        if ($failure) {
            [void]$ctx.Report.Add('RUN.FAILED', 'Run', [Severity]::Fail, 'The previous run did not succeed', $failure, 'The findings below usually explain why.')
        }
        $state = [OfficeState]::new($ctx)
        $diag = [Diagnoser]::new($ctx, $state)
        $diag.Run($false)
        $hyps = $diag.Hypotheses()
        $offers = [App]::OffersFor($ctx, $state, 'Diagnose')
        $ticked = @($offers | Where-Object { $_.Ticked }).Count
        $next = $diag.Recommend($hyps, $ticked, ($offers.Length - $ticked))
        if ($ctx.Deep) { [Ui]::Choice('Deeper checks: included (90 days of events, and a check of every Windows system file).') }
        [App]::PrintSummary($ctx, $hyps, $next)
        [App]::PublishOffers($ctx, $offers)
        $health = $diag.OfficeHealth()
        [EventBus]::Emit('health', @{ office = $health; blockers = [int]@($ctx.Report.Blockers()).Count })
        $paths = [App]::WriteReports($ctx, $hyps, $next)
        [Ui]::Line('', '')
        if ($paths.Length -ge 2) {
            [Ui]::Ok('Report saved: ' + $paths[0])
            [Ui]::Info('Machine-readable copy: ' + $paths[1])
        }
        [EventBus]::Phase('diagnose', 'ok', 'Report saved')
        $ctx.ResultMessage = [App]::CheckHeadline($ctx, $health, $ticked, ($offers.Length - $ticked))
        $rc = [int][ExitCode]::Success
        # someone at the keyboard (the text menu, or -Mode Diagnose in a console) can fix right away
        if ($ctx.Interactive -and (-not [EventBus]::Enabled) -and $offers.Length -gt 0 -and $ctx.IsAdmin -and (-not $failure)) {
            $ticked = [System.Collections.Generic.List[string]]::new()
            foreach ($o in $offers) { if ($o.Ticked) { $ticked.Add($o.Id) } }
            if ($ticked.Count -gt 0) {
                [Ui]::Line('', '')
                if ([Ui]::Confirm('Fix the ticked problems now (' + ($ticked.ToArray() -join ', ') + ')?', $false, $true)) {
                    $ctx.Fix = ($ticked.ToArray() -join ',')
                    $lock = [object]'none'
                    if (-not $ctx.DryRun) { $lock = [App]::TakeEngineLock() }
                    if ($null -eq $lock) {
                        [Ui]::Fail('Another OfficeRescue run is already working on this PC. When it has finished: .\OfficeRescue.ps1 -Mode Repair -Fix ' + $ctx.Fix)
                    }
                    else {
                        $keep = $ctx.ResultMessage
                        $askedAlready = $ctx.Yes
                        $ctx.Yes = $true
                        try { $rc = [App]::Repair($ctx) }
                        finally {
                            $ctx.Yes = $askedAlready
                            [App]::ReleaseEngineLock($lock)
                        }
                        if ([string]::IsNullOrEmpty($ctx.ResultMessage)) { $ctx.ResultMessage = $keep }
                    }
                }
            }
        }
        return $rc
    }

    # One line for the end of a check: the verdict, and whether OfficeRescue can fix things.
    static [string] CheckHeadline([Ctx]$ctx, [string]$health, [int]$fixable) { return [App]::CheckHeadline($ctx, $health, $fixable, 0) }

    # $fixable: offers ticked because a problem asks for them; $optional: unticked ones (clean-ups, optional checks).
    static [string] CheckHeadline([Ctx]$ctx, [string]$health, [int]$fixable, [int]$optional) {
        $b = @($ctx.Report.Blockers()).Count
        $fix = ''
        if ($fixable -eq 1) { $fix = ' OfficeRescue can fix 1 problem for you: see below.' }
        elseif ($fixable -gt 1) { $fix = ' OfficeRescue can fix ' + [string]$fixable + ' problems for you: see below.' }
        elseif ($optional -eq 1) { $fix = ' 1 optional fix is listed below.' }
        elseif ($optional -gt 1) { $fix = ' ' + [string]$optional + ' optional fixes are listed below.' }
        if ($b -gt 0) { return ([string]$b + ' problem(s) would stop an Office install.' + $fix) }
        if ($health -eq 'healthy') {
            if ($fixable -gt 0) { return ('Office is installed and looks healthy.' + $fix) }
            return ('Office is installed and looks healthy. Nothing needs fixing.' + $fix)
        }
        if ($health -eq 'broken') { return ('Office on this PC is damaged or half removed. Next: Fix Office for me.' + $fix) }
        return ('No Office is installed yet. Next: Fix Office for me.' + $fix)
    }

    # The repairs that answer what the checks found. They are kept in the report and shown to the person.
    static [RepairInfo[]] OffersFor([Ctx]$ctx, [OfficeState]$state, [string]$mode) {
        $office = ''
        if ($state.C2RProducts.Count -gt 0 -and $state.ClientExeExists) { $office = 'c2r' }
        $managed = $false
        try { $managed = [RepairCatalog]::IsManaged() } catch { $managed = $false }
        $offers = [RepairCatalog]::Offers([object[]]$ctx.Report.Findings.ToArray(), $office, $mode, $managed, $ctx.Freeable, $ctx.Recycle)
        $ctx.Report.Offers = $offers
        return $offers
    }

    static [void] PublishOffers([Ctx]$ctx, [RepairInfo[]]$offers) { [RepairCatalog]::Publish($ctx, $offers) }

    # The quick, harmless repairs "Fix Office for me" makes by itself on its way.
    static [string[]] QuickFixIds([Ctx]$ctx, [OfficeState]$state) {
        $ids = [System.Collections.Generic.List[string]]::new()
        foreach ($o in [App]::OffersFor($ctx, $state, 'Auto')) { if ($o.Quick) { $ids.Add($o.Id) } }
        return $ids.ToArray()
    }

    static [int] Repair([Ctx]$ctx) {
        if (-not [App]::RequireAdmin($ctx)) { $ctx.ResultMessage = 'This needs administrator rights.'; return [int][ExitCode]::Usage }
        [Ui]::Head('Fix this PC')
        $unknown = [System.Collections.Generic.List[string]]::new()
        $ids = [RepairCatalog]::Parse($ctx.Fix, $unknown)
        if ($unknown.Count -gt 0) {
            [Ui]::Fail('Unknown repair(s): ' + ($unknown.ToArray() -join ', ') + '. Known: ' + ([RepairCatalog]::Ids() -join ', '))
            $ctx.ResultMessage = 'Unknown repair: ' + ($unknown.ToArray() -join ', ') + '.'
            return [int][ExitCode]::Usage
        }
        if ($ids.Length -eq 0) {
            [Ui]::Fail('Nothing to fix was chosen. Use -Fix with one or more of: ' + ([RepairCatalog]::Ids() -join ', '))
            $ctx.ResultMessage = 'Nothing to fix was chosen.'
            return [int][ExitCode]::Usage
        }
        $list = [System.Collections.Generic.List[RepairInfo]]::new()
        foreach ($id in $ids) { $list.Add([RepairCatalog]::Find($id)) }
        foreach ($l in [RepairCatalog]::Describe($list.ToArray())) { if ($l) { [Ui]::Info($l) } }
        if (-not [Ui]::Confirm('Start these repairs?', $ctx.Yes, $ctx.Interactive)) {
            $ctx.ResultMessage = 'Nothing was changed.'
            return [int][ExitCode]::Cancelled
        }
        $outs = ([Repairer]::new($ctx)).Run($ids)
        $state = [OfficeState]::new($ctx)
        $state.Refresh()
        $health = [Diagnoser]::Health($state, $ctx.Report)
        [EventBus]::Emit('health', @{ office = $health; blockers = 0 })
        $good = 0
        $bad = 0
        $restart = $false
        foreach ($o in $outs) {
            if ($o.Good()) { $good++ } elseif ($o.State -ne 'skipped') { $bad++ }
            if ($o.Restart) { $restart = $true }
        }
        [App]::WriteRepairReport($ctx, $outs, $health)
        $next = ''
        if ($health -ne 'healthy') { $next = 'Auto' }
        if ($restart -and -not $ctx.DryRun) {
            # after the restart the window says what comes next: Fix Office for me, or a new check to see it is fixed
            $after = $next
            if ($after.Length -eq 0) { $after = 'Diagnose' }
            [ResumeNote]::Write($ctx.WorkDir, $after, 'repairs')
        }
        $msg = ''
        if ($ctx.DryRun) { $msg = 'Preview finished. Nothing was changed.' }
        elseif ($bad -eq 0) { $msg = 'All done: ' + [string]$good + ' repair(s) finished.' }
        else { $msg = [string]$good + ' repair(s) worked, ' + [string]$bad + ' did not (see below).' }
        if ($restart -and -not $ctx.DryRun) { $msg = $msg + ' Restart Windows to finish.' }
        if ($next -eq 'Auto' -and -not $ctx.DryRun) {
            if ($restart) { $msg = $msg + ' After the restart, open OfficeRescue again and choose "Fix Office for me".' }
            else { $msg = $msg + ' Next: "Fix Office for me".' }
        }
        $ctx.ResultMessage = $msg
        if ($bad -gt 0) { return [int][ExitCode]::Failed }
        if ($restart -and -not $ctx.DryRun) { return [int][ExitCode]::RestartNeeded }
        return [int][ExitCode]::Success
    }

    # A short text file next to the other reports: what was repaired, and where the copies are.
    static [void] WriteRepairReport([Ctx]$ctx, [RepairOutcome[]]$outs, [string]$health) {
        if ([string]::IsNullOrEmpty($ctx.OutDir)) { return }
        try {
            $sb = [System.Text.StringBuilder]::new()
            [void]$sb.AppendLine('OfficeRescue repair report  v' + $ctx.Version)
            [void]$sb.AppendLine('generated: ' + [Fmt]::Iso([datetime]::Now))
            [void]$sb.AppendLine('All identity data (user, host, SID, e-mail, IP, MAC, keys) is redacted. Review before sharing.')
            [void]$sb.AppendLine('')
            foreach ($o in $outs) {
                [void]$sb.AppendLine('[' + $o.State.ToUpperInvariant() + '] ' + $o.Id + '  ' + $o.Title)
                [void]$sb.AppendLine('       ' + $ctx.Redactor.RedactText($o.Message))
            }
            [void]$sb.AppendLine('')
            [void]$sb.AppendLine('Office on this PC afterwards: ' + $health)
            if ($ctx.Log.Path) { [void]$sb.AppendLine('Log: ' + $ctx.Redactor.RedactText($ctx.Log.Path)) }
            $path = [EnvUtil]::Join($ctx.OutDir, 'OfficeRescue-repairs-' + $ctx.Stamp + '.txt')
            [System.IO.File]::WriteAllText($path, $sb.ToString(), [System.Text.UTF8Encoding]::new($true))
            [Ui]::Ok('Repair report saved: ' + $path)
            [EventBus]::Emit('report', @{ txt = $path; json = '' })
        }
        catch { [Ui]::Warn('Could not write the repair report: ' + $_.Exception.Message) }
    }

    static [void] DiagnoseAfterFailure([Ctx]$ctx, [string]$what) {
        if ($ctx.DryRun) { return }
        $keep = $ctx.ResultMessage
        if ([EventBus]::Enabled) {
            # the window has no prompt to answer: a failed run always leaves a report behind
            if ($ctx.Cancelled()) { return }
            [Ui]::Info('Collecting a health report to explain what went wrong...')
            [void][App]::Diagnose($ctx, $what)
            $ctx.ResultMessage = $keep
            return
        }
        [Ui]::Line('', '')
        if (-not [Ui]::Confirm('Run the full diagnosis now and save a report you can send for help?', $ctx.Yes, $ctx.Interactive)) { return }
        [void][App]::Diagnose($ctx, $what)
        $ctx.ResultMessage = $keep
    }

    static [int] Clean([Ctx]$ctx) {
        if (-not [App]::RequireAdmin($ctx)) { $ctx.ResultMessage = 'This needs administrator rights.'; return [int][ExitCode]::Usage }
        $state = [OfficeState]::new($ctx)
        $odt = [OdtManager]::new($ctx)
        $cleaner = [Cleaner]::new($ctx, $state, $odt)
        $r = $cleaner.Run($true)
        if ($r.Declined) { return [int][ExitCode]::Cancelled }
        if ($ctx.DryRun) {
            if ($state.HasOffice()) { $ctx.ResultMessage = 'Preview finished: nothing was removed. A real run would remove the Office listed in the details.' }
            else { $ctx.ResultMessage = 'Preview finished: no Office was found, so there is nothing to remove.' }
            [Ui]::Ok($ctx.ResultMessage)
            return [int][ExitCode]::Success
        }
        if ($r.NeedsReboot) { $ctx.ResultMessage = 'Office is removed. Restart Windows before installing.'; return [int][ExitCode]::RestartNeeded }
        if ($r.Clean) { $ctx.ResultMessage = 'Office is removed.'; return [int][ExitCode]::Success }
        $ctx.ResultMessage = 'Some traces remain: ' + ($r.Remaining -join ' ')
        return [int][ExitCode]::Failed
    }

    static [int] Verify([Ctx]$ctx, [object]$plan) {
        [Ui]::Head('Verify: is Office really installed?')
        [EventBus]::Phase('verify', 'start', 'Checking the installed apps')
        $state = [OfficeState]::new($ctx)
        # "Check and repair my Office" on its own: the services and Office checks decide which repairs to offer
        $standalone = ($ctx.Mode -eq 'Verify')
        if ($standalone) {
            [App]::NewReport($ctx)
            ([ServicesCheck]::new($ctx)).Execute()
            ([OfficeCheck]::new($ctx, $state)).Execute()
        }
        $v = [Verifier]::new($ctx, $state)
        $res = $v.Run($plan)
        foreach ($l in $res.Lines) { [Ui]::Ok($l) }
        foreach ($n in $res.Notes) { [Ui]::Info($n) }
        foreach ($p in $res.Problems) { [Ui]::Fail($p) }
        $offers = [RepairInfo[]]@()
        if ($standalone) {
            [App]::PrintFindings($ctx.Report)
            $offers = [App]::OffersFor($ctx, $state, 'Verify')
            if (-not $res.Ok) {
                foreach ($o in $offers) {
                    if ($o.Id -eq 'OFFICEQUICK') { $o.Ticked = $true; $o.Reason = 'Office problems found: ' + ($res.Problems -join ' ') }
                }
            }
            [App]::PublishOffers($ctx, $offers)
            [EventBus]::Emit('health', @{ office = [Diagnoser]::Health($state, $ctx.Report); blockers = 0 })
        }
        if ($res.Ok) {
            [Ui]::Ok('Everything expected is installed.')
            [Ui]::Info('Open Excel and activate under File > Account. This tool never activates anything.')
            [EventBus]::Phase('verify', 'ok', 'Everything expected is installed')
            if ($standalone) { $ctx.ResultMessage = 'Everything you chose is installed. If an Office app still crashes or will not open, tick a repair below and press "Fix the ticked problems".' }
            else { $ctx.ResultMessage = 'Office is installed. Open Word or Excel and sign in (or enter your licence) to activate it.' }
            return [int][ExitCode]::Success
        }
        [EventBus]::Phase('verify', 'fail', 'Something is missing')
        if ($standalone) {
            $quick = $false
            foreach ($o in $offers) { if ($o.Id -eq 'OFFICEQUICK') { $quick = $true } }
            if ($quick) { $ctx.ResultMessage = 'Something is wrong with Office: ' + ($res.Problems -join ' ') + ' Microsoft''s Quick Repair usually puts it right: it is ticked below.' }
            else { $ctx.ResultMessage = 'Something is wrong with Office: ' + ($res.Problems -join ' ') + ' Office''s own repair tool is not there, so choose "Fix Office for me".' }
        }
        else { $ctx.ResultMessage = 'The install finished but this is missing: ' + ($res.Problems -join ' ') }
        return [int][ExitCode]::Failed
    }

    # Shared tail of Install and Auto.
    static [int] Finish([Ctx]$ctx, [Installer]$inst, [InstallResult]$r) {
        if ($r.Declined) { return [int][ExitCode]::Cancelled }
        if ($r.Cancelled) {
            $ctx.ResultMessage = 'Cancelled. Nothing more was changed.'
            return [int][ExitCode]::Cancelled
        }
        if (-not $r.Ok) {
            $ctx.ResultMessage = $r.Message
            [App]::DiagnoseAfterFailure($ctx, $r.Message)
            return [int][ExitCode]::Failed
        }
        if ($ctx.DryRun) {
            $ctx.ResultMessage = 'Preview finished: nothing was changed. The steps and "Your options" show what a real run would do.'
            [Ui]::Ok($ctx.ResultMessage)
            return [int][ExitCode]::Success
        }
        $v = [App]::Verify($ctx, $r.Plan)
        if ($v -eq [int][ExitCode]::Success) { $inst.Cleanup() }
        if ($r.NeedsReboot) {
            [Ui]::Warn('Restart Windows to finish the installation.')
            if ($v -eq [int][ExitCode]::Success) {
                $ctx.ResultMessage = 'Office is installed. Restart Windows to finish, then open Word or Excel and sign in to activate.'
                return [int][ExitCode]::RestartNeeded
            }
        }
        return $v
    }

    static [int] Install([Ctx]$ctx) {
        if (-not [App]::RequireAdmin($ctx)) { $ctx.ResultMessage = 'This needs administrator rights.'; return [int][ExitCode]::Usage }
        $pp = [App]::PrepareProduct($ctx)
        if ($pp -ne [int][ExitCode]::Success) { return $pp }
        $state = [OfficeState]::new($ctx)
        $state.Refresh()
        if ($state.HasOffice()) {
            [Ui]::Warn('Office files or registrations are already present. If the install fails, run -Mode Clean (or -Mode Auto) first.')
        }
        $odt = [OdtManager]::new($ctx)
        $cleaner = [Cleaner]::new($ctx, $state, $odt)
        $inst = [Installer]::new($ctx, $state, $odt, $cleaner)
        $r = $inst.Run()
        return [App]::Finish($ctx, $inst, $r)
    }

    static [int] Auto([Ctx]$ctx) {
        if (-not [App]::RequireAdmin($ctx)) { $ctx.ResultMessage = 'This needs administrator rights.'; return [int][ExitCode]::Usage }
        [Ui]::Head('Auto: preflight, clean, install, verify')
        [App]::NewReport($ctx)
        $state = [OfficeState]::new($ctx)
        $diag = [Diagnoser]::new($ctx, $state)
        [Ui]::Step('Preflight checks')
        [EventBus]::Phase('preflight', 'start', 'Checking this PC before changing anything')
        $diag.Run($true)
        # small, harmless problems (a service switched off, the clock, a dead proxy) are fixed on the way
        $quick = [App]::QuickFixIds($ctx, $state)
        if ($quick.Length -gt 0) {
            if ($ctx.DryRun) {
                [Ui]::Info('[dry-run] would fix first: ' + ($quick -join ', '))
                $names = [System.Collections.Generic.List[string]]::new()
                foreach ($id in $quick) { $names.Add(([RepairCatalog]::Find($id)).Title) }
                [Ui]::Choice('Preview: these small problems would be fixed first: ' + ($names.ToArray() -join '; ') + '.')
            }
            else {
                [Ui]::Step('Fixing small problems first')
                [EventBus]::Phase('preflight', 'note', 'Fixing small problems first')
                [void]([Repairer]::new($ctx)).Run($quick)
                [App]::NewReport($ctx)
                [EventBus]::Phase('preflight', 'note', 'Checking this PC again')
                $diag.Run($true)
            }
        }
        [App]::PrintFindings($ctx.Report)
        $blockers = @($ctx.Report.Blockers())
        if ($blockers.Count -gt 0 -and (-not $ctx.Force)) {
            $hyps = $diag.Hypotheses()
            $offers = [App]::OffersFor($ctx, $state, 'Auto')
            $next = $diag.Recommend($hyps, $offers.Length)
            [Ui]::Line('', '')
            [Ui]::Fail('Stopping before any change: ' + [string]$blockers.Count + ' blocking problem(s) found (add -Force to try anyway).')
            [Ui]::Info($next)
            [App]::PublishOffers($ctx, $offers)
            [EventBus]::Emit('health', @{ office = $diag.OfficeHealth(); blockers = [int]$blockers.Count })
            $paths = [App]::WriteReports($ctx, $hyps, $next)
            if ($paths.Length -ge 2) { [Ui]::Info('Preflight report: ' + $paths[0]) }
            [EventBus]::Phase('preflight', 'fail', ([string]$blockers.Count + ' problem(s) block the install'))
            $ctx.ResultMessage = 'Nothing was changed. ' + [string]$blockers.Count + ' problem(s) would stop the install: ' + (($blockers | ForEach-Object { $_.Title }) -join '; ') + '. ' + $next
            return [int][ExitCode]::Failed
        }
        $warns = [int]$ctx.Report.Count([Severity]::Warn) + [int]$ctx.Report.Count([Severity]::Fail)
        if ($warns -gt 0) { [EventBus]::Phase('preflight', 'warn', ([string]$warns + ' warning(s), nothing blocks the install')) }
        else { [EventBus]::Phase('preflight', 'ok', 'Nothing in the way') }
        $pp = [App]::PrepareProduct($ctx)
        if ($pp -ne [int][ExitCode]::Success) { return $pp }

        $state.Refresh()
        $odt = [OdtManager]::new($ctx)
        $cleaner = [Cleaner]::new($ctx, $state, $odt)
        if ($state.HasOffice()) {
            $cr = $cleaner.Run($true)
            if ($cr.Declined) { return [int][ExitCode]::Cancelled }
            if ($cr.NeedsReboot -and (-not $ctx.DryRun)) {
                [Ui]::Warn('Restart Windows now, then run -Mode Auto again. The cleaning is done.')
                $ctx.ResultMessage = 'The old Office is removed. Restart Windows now, then start OfficeRescue again to install the new one.'
                return [int][ExitCode]::RestartNeeded
            }
            if ((-not $cr.Clean) -and (-not $ctx.DryRun)) {
                $go = $ctx.Force
                if (-not $go) { $go = [Ui]::Confirm('Some Office traces could not be removed. Try the installation anyway?', $ctx.Yes, $ctx.Interactive) }
                if (-not $go) {
                    $ctx.ResultMessage = 'Some traces of the old Office could not be removed: ' + ($cr.Remaining -join ' ') + ' Restart Windows and run OfficeRescue again.'
                    return [int][ExitCode]::Failed
                }
            }
        }
        else {
            [Ui]::Ok('No old Office found: nothing to clean.')
            [EventBus]::Phase('clean', 'skip', 'No old Office found')
        }
        $inst = [Installer]::new($ctx, $state, $odt, $cleaner)
        $r = $inst.Run()
        return [App]::Finish($ctx, $inst, $r)
    }

    static [int] Menu([Ctx]$ctx) {
        $done = $false
        while (-not $done) {
            $dry = 'off'
            if ($ctx.DryRun) { $dry = 'ON' }
            $agg = 'off'
            if ($ctx.Aggressive) { $agg = 'ON' }
            [Ui]::Head('OfficeRescue ' + $ctx.Version + ' - main menu')
            [Ui]::Line('  [1] Check and fix     health report, then fix what it can (start here)', 'White')
            [Ui]::Line('  [2] Auto              clean old Office, install, verify', 'White')
            [Ui]::Line('  [3] Clean             remove Office the official way', 'White')
            [Ui]::Line('  [4] Install           install Word, Excel and PowerPoint only', 'White')
            [Ui]::Line('  [5] Check my Office   check the apps and offer Office''s own repair', 'White')
            [Ui]::Line('  [6] Scan a template   which Office version does an Excel file need?', 'White')
            [Ui]::Line('  [7] Self-test         check the tool itself (changes nothing)', 'White')
            [Ui]::Line('  [D] Dry run: ' + $dry + '     [A] Aggressive cleanup: ' + $agg + '     [0] Quit', 'Gray')
            $choice = ([Ui]::Ask('Choose', '')).Trim().ToUpper()
            $ran = $false
            try {
                switch ($choice) {
                    '1' { $ctx.Mode = 'Diagnose'; [void][App]::Diagnose($ctx, ''); $ran = $true }
                    '2' { $ctx.Mode = 'Auto'; [void][App]::Auto($ctx); $ran = $true }
                    '3' { $ctx.Mode = 'Clean'; [void][App]::Clean($ctx); $ran = $true }
                    '4' { $ctx.Mode = 'Install'; [void][App]::Install($ctx); $ran = $true }
                    '5' { $ctx.Mode = 'Verify'; [void][App]::Verify($ctx, $null); $ran = $true }
                    '6' { $ctx.Mode = 'ScanTemplate'; $ctx.TemplatePath = ''; [void][App]::ScanTemplate($ctx); $ran = $true }
                    '7' { $ctx.Mode = 'SelfTest'; [void][SelfTest]::RunAll(); $ran = $true }
                    'D' { $ctx.DryRun = (-not $ctx.DryRun) }
                    'A' { $ctx.Aggressive = (-not $ctx.Aggressive) }
                    '0' { $done = $true }
                    'Q' { $done = $true }
                    default { [Ui]::Warn('Please type one of the numbers shown.') }
                }
            }
            catch {
                [Ui]::Fail('That action stopped with an error: ' + $_.Exception.Message)
                $ctx.Log.Error('menu action failed: ' + $_.Exception.Message)
                $ran = $true
            }
            if ($ran -and (-not $done)) { [void][Ui]::Ask('Press Enter to return to the menu', '') }
        }
        return [int][ExitCode]::Success
    }

    static [void] PlanFor([Ctx]$ctx) {
        switch ($ctx.Mode) {
            'Auto' { [EventBus]::Plan([string[]]@('preflight|Check this PC', 'clean|Remove old Office', 'download|Download Office', 'install|Install Office', 'verify|Check the result')) }
            'Install' { [EventBus]::Plan([string[]]@('download|Download Office', 'install|Install Office', 'verify|Check the result')) }
            'Clean' { [EventBus]::Plan([string[]]@('clean|Remove old Office')) }
            'Diagnose' { [EventBus]::Plan([string[]]@('diagnose|Check this PC')) }
            'Repair' {
                $steps = [System.Collections.Generic.List[string]]::new()
                foreach ($id in [RepairCatalog]::Parse($ctx.Fix, $null)) { $steps.Add('fix-' + $id.ToLowerInvariant() + '|' + ([RepairCatalog]::Find($id)).Title) }
                if ($steps.Count -gt 0) { [EventBus]::Plan($steps.ToArray()) }
            }
            'Verify' { [EventBus]::Plan([string[]]@('verify|Check the result')) }
            'ScanTemplate' { [EventBus]::Plan([string[]]@('scan|Read the Excel file')) }
        }
    }

    # Only one run at a time may change Office on this PC. Returns the held lock, or $null when another run has it.
    static [object] TakeEngineLock() {
        try {
            $m = New-Object System.Threading.Mutex($false, 'Global\OfficeRescue.Engine')
            $got = $false
            try { $got = $m.WaitOne(0) }
            catch [System.Threading.AbandonedMutexException] { $got = $true }
            if ($got) { return $m }
            $m.Dispose()
            return $null
        }
        catch {
            # a lock that cannot be created must not stop the work
            return [object]'none'
        }
        return [object]'none'   # not reached; keeps every code path returning
    }

    static [void] ReleaseEngineLock([object]$lock) {
        if ($null -eq $lock) { return }
        if ($lock -is [System.Threading.Mutex]) {
            try { $lock.ReleaseMutex() } catch { }
            try { $lock.Dispose() } catch { }
        }
    }

    static [int] Dispatch([Ctx]$ctx) {
        $code = [int][ExitCode]::Failed
        if ($ctx.Demo) {
            [App]::PlanFor($ctx)
            return ([DemoEngine]::new($ctx)).Run()
        }
        [App]::PlanFor($ctx)
        $lock = $null
        if ((@('Auto', 'Clean', 'Install') -contains $ctx.Mode) -and (-not $ctx.DryRun) -and $ctx.WorkProblem) {
            [Ui]::Fail($ctx.WorkProblem)
            $ctx.ResultMessage = 'Nothing was changed. ' + $ctx.WorkProblem + ' Restart Windows and try again; if it keeps happening, run "Check and fix this PC" and send the report.'
            return [int][ExitCode]::Failed
        }
        if ((@('Auto', 'Clean', 'Install') -contains $ctx.Mode) -and $ctx.DryRun) {
            [Ui]::Choice('Preview only: nothing on this PC is changed. The steps show what a real run would do.')
        }
        if ((@('Auto', 'Clean', 'Install', 'Repair') -contains $ctx.Mode) -and (-not $ctx.DryRun)) {
            $lock = [App]::TakeEngineLock()
            if ($null -eq $lock) {
                [Ui]::Fail('Another OfficeRescue run is already working on this PC. Wait for it to finish (or close its window), then try again.')
                $ctx.ResultMessage = 'Another OfficeRescue run is already working on this PC. Wait for it to finish, then try again.'
                return [int][ExitCode]::Failed
            }
        }
        try {
            switch ($ctx.Mode) {
                'Gui' { $code = [App]::Gui($ctx) }
                'GuiCheck' { $code = ([GuiCheck]::new($ctx)).Run() }
                'Menu' { $code = [App]::Menu($ctx) }
                'Diagnose' { $code = [App]::Diagnose($ctx, '') }
                'Repair' { $code = [App]::Repair($ctx) }
                'Clean' { $code = [App]::Clean($ctx) }
                'Install' { $code = [App]::Install($ctx) }
                'Auto' { $code = [App]::Auto($ctx) }
                'Verify' { $code = [App]::Verify($ctx, $null) }
                'Shortcut' { $code = [App]::Shortcut($ctx) }
                'ScanTemplate' { $code = [App]::TemplateMode($ctx) }
                'SelfTest' {
                    [SelfTest]::ScriptPath = [string]$ctx.ScriptPath
                    if ([SelfTest]::RunAll() -eq 0) { $code = [int][ExitCode]::Success } else { $code = [int][ExitCode]::Failed }
                }
            }
        }
        finally { [App]::ReleaseEngineLock($lock) }
        return $code
    }

    static [int] TemplateMode([Ctx]$ctx) {
        [Ui]::Head('Excel template: which Office version does it need?')
        [EventBus]::Phase('scan', 'start', 'Reading the Excel file')
        $need = [App]::ScanTemplate($ctx)
        if ($need -ge 0) {
            $level = [FunctionTable]::LevelName($need)
            if ([EventBus]::Enabled) {
                $res = [TemplateScanner]::Scan(([string]$ctx.TemplatePath).Trim().Trim([char]'"'))
                $lines = [TemplateScanner]::Lines($res, [System.IO.Path]::GetFileName([string]$ctx.TemplatePath))
                $suggest = ''
                foreach ($l in $lines) { if ($l.StartsWith('Suggested -Product:')) { $suggest = $l } }
                [EventBus]::Emit('finding', @{ id = 'TEMPLATE.LEVEL'; severity = 'Info'; title = ('Minimum edition for this file: ' + $level); detail = ($lines -join [Environment]::NewLine); fix = $suggest; blocking = $false })
            }
            [EventBus]::Phase('scan', 'ok', ('Needs ' + $level))
            $ctx.ResultMessage = 'This Excel file needs: ' + $level + '.'
            return [int][ExitCode]::Success
        }
        if ([string]::IsNullOrWhiteSpace($ctx.TemplatePath) -and (-not $ctx.Interactive)) {
            $ctx.ResultMessage = 'Choose an Excel file first.'
            return [int][ExitCode]::Usage
        }
        [EventBus]::Phase('scan', 'fail', 'The file could not be read')
        $ctx.ResultMessage = 'The Excel file could not be read. Is it open in Excel, protected by a password, or not a real .xlsx file?'
        return [int][ExitCode]::Failed
    }

    # Opens the window; the text menu is the fallback when the window cannot be created.
    static [int] Gui([Ctx]$ctx) {
        $problem = ''
        try {
            $gui = [GuiApp]::new($ctx)
            return $gui.Run()
        }
        catch { $problem = $_.Exception.Message }
        [void][NativeProbe]::ShowConsole($true)
        $ctx.Log.Error('window failed: ' + $problem)
        try { [System.IO.File]::AppendAllText([EnvUtil]::Join([System.IO.Path]::GetTempPath(), 'OfficeRescue-gui-error.log'), ([datetime]::Now.ToString('s') + '  ' + $problem + [Environment]::NewLine)) } catch { }
        [Ui]::Fail('The window could not be opened: ' + $problem)
        [Ui]::Info('Using the text menu instead. (Details were saved in OfficeRescue-gui-error.log in your Temp folder.)')
        $ctx.Mode = 'Menu'
        $ctx.Interactive = $true
        return [App]::Menu($ctx)
    }

    static [int] Shortcut([Ctx]$ctx) {
        $made = [ShortcutMaker]::Create($ctx)
        if ($made.Length -gt 0) {
            [Ui]::Ok('Shortcut created: ' + $made)
            $ctx.ResultMessage = 'Shortcut created on your desktop.'
            return [int][ExitCode]::Success
        }
        [Ui]::Fail('Could not create the shortcut: ' + [ShortcutMaker]::LastError)
        $ctx.ResultMessage = 'Could not create the shortcut.'
        return [int][ExitCode]::Failed
    }

    static [int] Run([Ctx]$ctx, [string]$workReq, [string]$outReq) {
        [App]::EnableTls()
        [App]::Prepare($ctx, $workReq, $outReq)
        [App]::Banner($ctx)
        [EventBus]::Emit('hello', @{ version = $ctx.Version; mode = $ctx.Mode; elevated = $ctx.IsAdmin; powershell = $ctx.PSVer; demo = $ctx.Demo; workDir = $ctx.WorkDir; outDir = $ctx.OutDir })
        $code = [int][ExitCode]::Failed
        try { $code = [App]::Dispatch($ctx) }
        catch {
            [Ui]::Fail('Unexpected error: ' + $_.Exception.Message)
            $ctx.Log.Error('unexpected error: ' + $_.Exception.Message)
            $ctx.Log.Error([string]$_.ScriptStackTrace)
            $ctx.ResultMessage = 'The tool hit an unexpected error: ' + $_.Exception.Message
            $code = [int][ExitCode]::Failed
        }
        [Ui]::Line('', '')
        if ($ctx.Log.Path) { [Ui]::Info('Log file: ' + $ctx.Log.Path) }
        $good = ($code -eq [int][ExitCode]::Success -or $code -eq [int][ExitCode]::RestartNeeded)
        if ([string]::IsNullOrEmpty($ctx.ResultMessage)) {
            if ($good) { $ctx.ResultMessage = 'Done.' } else { $ctx.ResultMessage = 'It did not finish. See the details above.' }
        }
        [EventBus]::Done($code, $good, ($code -eq [int][ExitCode]::RestartNeeded), $ctx.ResultMessage)
        return $code
    }
}
# Entry point. Plain script code on purpose: it is the only place that can see the
# param block, so it copies every parameter into the Ctx object the classes use.
$script:RescueExit = 1
try {
    $runMode = $Mode
    $demoRun = (-not [string]::IsNullOrEmpty($Demo))
    if ((-not $script:OnWindows) -and (@('SelfTest', 'ScanTemplate') -notcontains $runMode) -and (-not $demoRun)) {
        Write-Host 'OfficeRescue manages Microsoft Office, so it needs Windows. On this system only -Mode SelfTest and -Mode ScanTemplate (and -Demo) work.' -ForegroundColor Yellow
        $script:RescueExit = 2
    }
    else {
        $interactive = $false
        try { $interactive = ([Environment]::UserInteractive -and (-not [Console]::IsInputRedirected)) } catch { $interactive = $false }
        if ($Host.Name -match 'ISE') { $interactive = $true }
        if ($EventStream) {
            $interactive = $false
            [EventBus]::Enabled = $true
        }
        if (($runMode -eq 'Menu') -and (-not $interactive)) { $runMode = 'Diagnose' }
        if (($runMode -eq 'Gui') -and ((-not [Environment]::UserInteractive) -or $EventStream)) { $runMode = 'Diagnose' }

        $main = [Ctx]::new()
        $main.Mode = $runMode
        if ($PSCommandPath) { $main.ScriptDir = Split-Path -Parent $PSCommandPath } else { $main.ScriptDir = (Get-Location).Path }
        $main.Version = $script:ToolVersion
        $main.PSVer = $PSVersionTable.PSVersion.ToString()
        $main.PSEdition = [string]$PSVersionTable.PSEdition
        $main.IsAdmin = [bool](Test-RescueAdmin)
        $main.Interactive = $interactive
        $main.EventStream = $EventStream.IsPresent
        $main.Deep = $Deep.IsPresent
        $main.DryRun = $DryRun.IsPresent
        $main.Yes = $Yes.IsPresent
        $main.Force = $Force.IsPresent
        $main.Aggressive = $Aggressive.IsPresent
        $main.Escalate = ($Aggressive.IsPresent -or (($runMode -eq 'Auto') -and (-not $NoEscalate.IsPresent)))
        $main.Silent = $Silent.IsPresent
        $main.NoUpdates = $NoUpdates.IsPresent
        $main.NoRestorePoint = $NoRestorePoint.IsPresent
        $main.NoClipboard = $NoClipboard.IsPresent -or $EventStream.IsPresent
        $main.HideConsole = $HideConsole.IsPresent
        $main.KeepSource = $KeepSource.IsPresent
        $main.SkipSig = $SkipSignatureCheck.IsPresent
        $main.OdtPath = $OdtPath
        $main.ProductKey = $Product
        $main.Arch = $Architecture
        $main.Channel = $Channel
        $main.Language = $Language
        $main.Apps = $Apps
        $main.AddOns = $AddOns
        $main.TemplatePath = $TemplatePath
        $main.Fix = $Fix
        $main.StallMinutes = $StallMinutes
        $main.MaxAttempts = $MaxAttempts
        $main.Demo = $Demo
        $main.DemoFast = $DemoFast.IsPresent
        $main.CancelFile = $CancelFile
        $main.ParentPid = $ParentPid
        $main.ScriptPath = [string]$PSCommandPath
        $script:RescueExit = [App]::Run($main, $WorkDir, $OutDir)
    }
}
catch {
    $script:StartFailure = $_.Exception.Message
    if ($script:StartFailure -match '^$') { $script:StartFailure = [string]$_ }
    try { [System.IO.File]::AppendAllText((Join-Path ([System.IO.Path]::GetTempPath()) 'OfficeRescue-gui-error.log'), ([datetime]::Now.ToString('s') + '  ' + $script:StartFailure + [Environment]::NewLine)) } catch { }
    if ($Mode -eq 'Gui') {
        try { [void][NativeProbe]::ShowConsole($true) } catch { }
    }
    Write-Host ('OfficeRescue stopped: ' + $script:StartFailure) -ForegroundColor Red
    $script:RescueExit = 1
}

# a window that was opened for the user (and would vanish at once) waits for a key press
$windowOwned = ($ElevatedChild -or ($Mode -eq 'Gui')) -and [Environment]::UserInteractive -and (-not $EventStream) -and (-not $Yes)
if ($windowOwned -and (($script:RescueExit -ne 0) -and ($script:RescueExit -ne 10)) -and (-not [string]::IsNullOrEmpty($script:StartFailure))) {
    try { [void](Read-Host 'Press Enter to close this window') } catch { }
}
elseif ($ElevatedChild -and ($Mode -ne 'Gui') -and [Environment]::UserInteractive -and (-not $EventStream)) {
    try { [void](Read-Host 'Press Enter to close this window') } catch { }
}
exit $script:RescueExit
