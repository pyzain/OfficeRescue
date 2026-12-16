<#
.SYNOPSIS
    Checks the installer script (installer\OfficeRescue.iss) by reading it. Nothing is built, installed or run.

.DESCRIPTION
    Some installer mistakes only show on a person's PC. The build machine cannot see them, because it runs with
    full administrator rights and no permission prompt. This check reads the installer script and fails when one
    of these comes back:

      * The "Open OfficeRescue now" box on the last page starts the program without administrator rights.
        OfficeRescue.exe asks Windows for those rights, so Windows refuses with "CreateProcess failed; code 740".
        That was the error in version 2.0.0.
      * The AppId changes, or a setting that lets a new installer find and update the old copy is switched off.
        An update would then install a second copy next to the old one.
      * A program file would not be replaced when the copy on the disk is damaged or read-only.
      * The names the installer waits for ("OfficeRescue is open") are not the names the program really uses.

    It needs only PowerShell, so it also runs on Linux in the test workflow.

.PARAMETER Root
    The repository folder to check. Defaults to the folder above this script.
#>
[CmdletBinding()]
param([string]$Root = '')

$ErrorActionPreference = 'Stop'
if ([string]::IsNullOrEmpty($Root)) { $Root = Split-Path -Parent $PSScriptRoot }

# The identity of the app on a PC. It must never change, or an update cannot find the copy that is installed.
$expectedAppId = '5D50803A-EEC3-48C3-BD48-BE529E39C4D6'

$issPath = Join-Path $Root 'installer/OfficeRescue.iss'
$manifestPath = Join-Path $Root 'installer/launcher/OfficeRescue.manifest'
$launcherPath = Join-Path $Root 'installer/launcher/OfficeRescue.cs'
$installerTestPath = Join-Path $Root 'installer/Test-Installer.ps1'
$srcDir = Join-Path $Root 'src'

$script:total = 0
$script:failed = 0

function Check([string]$Name, [bool]$Ok, [string]$Detail) {
    $script:total++
    if ($Ok) {
        Write-Host ('  [PASS] ' + $Name) -ForegroundColor Green
    }
    else {
        $script:failed++
        Write-Host ('  [FAIL] ' + $Name) -ForegroundColor Red
        if ($Detail) { Write-Host ('         ' + $Detail) -ForegroundColor Red }
    }
}

if (-not (Test-Path -LiteralPath $issPath)) { throw ('The installer script was not found: ' + $issPath) }

# Read the script into its sections. Comments and preprocessor lines are left out, #define lines are kept.
$defines = @{}
$sections = @{}
$knownSections = @('Setup', 'Languages', 'Messages', 'CustomMessages', 'Files', 'Dirs', 'Icons', 'INI', 'InstallDelete',
    'LangOptions', 'Registry', 'Run', 'Tasks', 'Types', 'Components', 'UninstallDelete', 'UninstallRun', 'Code')
$current = ''
foreach ($raw in @(Get-Content -LiteralPath $issPath)) {
    $line = $raw.Trim()
    if ($line.Length -eq 0 -or $line.StartsWith(';')) { continue }
    if ($line -match '^#define\s+(\w+)\s+"([^"]*)"') { $defines[$Matches[1]] = $Matches[2]; continue }
    if ($line.StartsWith('#')) { continue }
    if ($line -match '^\[(\w+)\]$' -and ($knownSections -contains $Matches[1])) {
        $current = $Matches[1]
        if (-not $sections.ContainsKey($current)) { $sections[$current] = New-Object System.Collections.Generic.List[string] }
        continue
    }
    if ($current -ne '') { $sections[$current].Add($line) }
}

function Get-Entries([string]$Section) {
    if ($sections.ContainsKey($Section)) { return @($sections[$Section]) }
    return @()
}

# The value of a [Setup] line such as Name=Value, or $null when the script does not set it.
function Get-Setting([string]$Name) {
    foreach ($l in @(Get-Entries 'Setup')) {
        $eq = $l.IndexOf('=')
        if ($eq -gt 0 -and $l.Substring(0, $eq).Trim() -ieq $Name) { return $l.Substring($eq + 1).Trim() }
    }
    return $null
}

# The value of one parameter of an entry such as   Source: "x"; DestDir: "{app}"; Flags: a b
function Get-Param([string]$Entry, [string]$Name) {
    $m = [regex]::Match($Entry, '(?i)(?:^|;)\s*' + $Name + ':\s*(?:"([^"]*)"|([^;]*))')
    if (-not $m.Success) { return $null }
    if ($m.Groups[1].Success) { return $m.Groups[1].Value }
    return $m.Groups[2].Value.Trim()
}

function Get-Flags([string]$Entry) {
    $f = Get-Param $Entry 'Flags'
    if ($null -eq $f) { return @() }
    return @($f -split '\s+' | Where-Object { $_ })
}

# Fills in {#Name} for the #define lines of the script.
function Expand-Macros([string]$Text) {
    if ($null -eq $Text) { return '' }
    foreach ($k in @($defines.Keys)) { $Text = $Text.Replace('{#' + $k + '}', [string]$defines[$k]) }
    return $Text
}

Write-Host ''
Write-Host ('Checking ' + $issPath) -ForegroundColor White

Write-Host ''
Write-Host '== Identity: an update has to find the copy that is installed' -ForegroundColor Cyan
$appId = Get-Setting 'AppId'
Check 'the AppId is the one earlier versions used' (($null -ne $appId) -and $appId.ToUpper().Contains($expectedAppId)) ('AppId is "' + $appId + '" but must contain ' + $expectedAppId + '. Changing it makes every update install a second copy.')
if (Test-Path -LiteralPath $installerTestPath) {
    $testText = Get-Content -Raw -LiteralPath $installerTestPath
    Check 'the installer test looks for the same AppId' ($testText.ToUpper().Contains($expectedAppId)) 'installer\Test-Installer.ps1 uses another AppId'
}
foreach ($name in @('UsePreviousAppDir', 'UsePreviousTasks', 'Uninstallable', 'CreateUninstallRegKey')) {
    $v = Get-Setting $name
    $off = ($null -ne $v) -and ($v -imatch '^(no|false|0)$')
    Check ($name + ' is not turned off') (-not $off) ('[Setup] says ' + $name + '=' + $v)
}

Write-Host ''
Write-Host '== Where it goes' -ForegroundColor Cyan
$dirName = Get-Setting 'DefaultDirName'
Check 'it installs under Program Files, where only an administrator can change the files' (($null -ne $dirName) -and ($dirName -imatch '^\{(auto|common)?pf(32|64)?\}')) ('DefaultDirName is "' + $dirName + '"')
Check 'Setup asks for administrator rights' ((Get-Setting 'PrivilegesRequired') -ieq 'admin') ('PrivilegesRequired is "' + (Get-Setting 'PrivilegesRequired') + '"')

Write-Host ''
Write-Host '== The last page: opening OfficeRescue' -ForegroundColor Cyan
$needsAdmin = $false
if (Test-Path -LiteralPath $manifestPath) {
    $needsAdmin = ((Get-Content -Raw -LiteralPath $manifestPath) -match 'level="requireAdministrator"')
}
$postInstall = 0
foreach ($e in @(Get-Entries 'Run')) {
    $flags = @(Get-Flags $e)
    if (-not ($flags -contains 'postinstall')) { continue }
    $file = Expand-Macros (Get-Param $e 'Filename')
    if ($file -notmatch '^\{app\}') { continue }
    $postInstall++
    $label = 'the "run after install" entry for ' + $file
    if ($needsAdmin) {
        $ok = ($flags -contains 'runascurrentuser') -or ($flags -contains 'shellexec')
        Check ($label + ' can start a program that needs administrator rights') $ok ('Its flags are "' + ($flags -join ' ') + '". Setup starts such an entry without administrator rights unless it says runascurrentuser (or shellexec), and Windows then refuses with error 740.')
    }
    Check ($label + ' is skipped by a silent setup') ($flags -contains 'skipifsilent') ('Its flags are "' + ($flags -join ' ') + '". Add skipifsilent, so automated installs do not open a window.')
}
Check 'the last page offers to open OfficeRescue' ($postInstall -gt 0) 'there is no [Run] entry with postinstall for a file in {app}'

Write-Host ''
Write-Host '== Files: whatever is on the disk is replaced' -ForegroundColor Cyan
$fileEntries = 0
foreach ($e in @(Get-Entries 'Files')) {
    $flags = @(Get-Flags $e)
    if ($flags -contains 'dontcopy') { continue }
    $dest = Get-Param $e 'DestDir'
    if (($null -eq $dest) -or ($dest -notmatch '^\{app\}')) { continue }
    $fileEntries++
    $source = Expand-Macros (Get-Param $e 'Source')
    $leaf = ($source -split '[\\/]')[-1]
    $ok = ($flags -contains 'ignoreversion') -and ($flags -contains 'overwritereadonly')
    Check ('an installed ' + $leaf + ' is replaced even when it is damaged or read-only') $ok ('Its flags are "' + ($flags -join ' ') + '". It needs ignoreversion and overwritereadonly.')
}
Check 'the script installs files into the program folder' ($fileEntries -gt 0) 'no [Files] entry with DestDir {app}'

Write-Host ''
Write-Host '== Shortcuts' -ForegroundColor Cyan
$iconCount = 0
foreach ($e in @(Get-Entries 'Icons')) {
    $name = Expand-Macros (Get-Param $e 'Name')
    if ($name -notmatch 'desktop') { continue }
    $iconCount++
    $task = Get-Param $e 'Tasks'
    Check 'the desktop icon belongs to a task the person can untick' (-not [string]::IsNullOrEmpty($task)) 'the desktop icon has no Tasks: parameter'
}
Check 'the script makes a desktop icon' ($iconCount -gt 0) 'no desktop icon entry in [Icons]'
# the window gives itself a taskbar id; a shortcut with the same id is what Windows pins and groups it under
$windowId = ''
$kitFile = Join-Path $srcDir '83-gui-kit.ps1'
if (Test-Path -LiteralPath $kitFile) {
    $m = [regex]::Match((Get-Content -Raw -LiteralPath $kitFile), "static \[string\] Id\(\) \{ return '([^']+)' \}")
    if ($m.Success) { $windowId = $m.Groups[1].Value }
}
Check 'the program names its taskbar id' ($windowId.Length -gt 0) 'TaskbarIdentity.Id() was not found in src\83-gui-kit.ps1'
foreach ($e in @(Get-Entries 'Icons')) {
    $name = Expand-Macros (Get-Param $e 'Name')
    $aumid = Get-Param $e 'AppUserModelID'
    Check ('the shortcut ' + $name + ' carries the taskbar id of the window') ($aumid -ceq $windowId) ('Its AppUserModelID is "' + $aumid + '" but the window uses "' + $windowId + '", so the taskbar would show PowerShell''s icon and pin the wrong thing.')
}

Write-Host ''
Write-Host '== "OfficeRescue is open": the names Setup waits for' -ForegroundColor Cyan
$listed = @()
$appMutex = Get-Setting 'AppMutex'
if ($appMutex) { $listed = @($appMutex -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
$used = New-Object System.Collections.Generic.List[string]
$codeFiles = @()
if (Test-Path -LiteralPath $srcDir) { $codeFiles += @(Get-ChildItem -LiteralPath $srcDir -Filter '*.ps1') }
if (Test-Path -LiteralPath $launcherPath) { $codeFiles += @(Get-Item -LiteralPath $launcherPath) }
foreach ($f in $codeFiles) {
    $text = Get-Content -Raw -LiteralPath $f.FullName
    foreach ($m in [regex]::Matches($text, 'Global\\+OfficeRescue\.\w+')) {
        $n = ($m.Value -replace '\\+', '\')
        if (-not ($used -ccontains $n)) { $used.Add($n) }
    }
}
Check 'the program creates a named lock that Setup can wait on' ($used.Count -gt 0) 'no Global\OfficeRescue.* name found in src\ or the launcher'
foreach ($n in @($used)) {
    Check ('Setup waits for ' + $n + ', which the program creates') ($listed -ccontains $n) 'AppMutex in installer\OfficeRescue.iss does not list it, so Setup would replace the program while it runs.'
}
foreach ($n in $listed) {
    Check ($n + ' in the installer is a name the program really uses') ($used -ccontains $n) 'no source file creates it, so Setup would never notice that OfficeRescue is open (a typo?).'
}

Write-Host ''
Write-Host '== The file itself' -ForegroundColor Cyan
$nonAscii = 0
foreach ($b in [System.IO.File]::ReadAllBytes($issPath)) { if ($b -gt 127) { $nonAscii++ } }
Check 'the installer script is plain ASCII' ($nonAscii -eq 0) ($nonAscii.ToString() + ' bytes are not ASCII. Older Inno Setup versions read the file as ANSI and show those characters wrongly.')

Write-Host ''
if ($script:failed -eq 0) {
    Write-Host ('Installer script check: all ' + $script:total + ' checks passed.') -ForegroundColor Green
}
else {
    Write-Host ('Installer script check: ' + $script:failed + ' of ' + $script:total + ' checks failed.') -ForegroundColor Red
}
exit $script:failed
