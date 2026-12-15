<#
.SYNOPSIS
    Tries OfficeRescue-Setup.exe on this PC: update from the previous release, install, start, install over it,
    uninstall.

.DESCRIPTION
    Run it in a PowerShell window that was opened as administrator, after installer\Build-Installer.ps1.
    First, when a previous installer is given, it does what a person who updates goes through: it installs the
    previous release, damages that copy (a missing program, a changed read-only script, a missing shortcut, a
    lost entry in Settings > Apps), runs the new setup over it without uninstalling anything, and checks that the
    copy is whole again and that nothing was installed twice. Then it installs OfficeRescue on a clean PC, starts
    it, checks that a second copy and a second installer behave, installs over it, and removes it again. It never
    touches Microsoft Office. The same script runs in the build on GitHub.

    It refuses to run when OfficeRescue is already installed on this PC, because it would remove that copy.

.PARAMETER SetupPath
    The installer to test. Defaults to dist\OfficeRescue-Setup.exe.

.PARAMETER StageDir
    The folder Build-Installer.ps1 filled. Defaults to dist\stage.

.PARAMETER PreviousSetupPath
    The installer of the previous release. Without it, the update part is skipped with a warning. The installer
    workflow downloads the latest release for this.

.PARAMETER SoftLaunch
    Report a window that does not show up as a warning instead of a failure. For automated machines where
    nobody can see the desktop.

.PARAMETER Force
    Test even if OfficeRescue is installed. That installation is removed.
#>
[CmdletBinding()]
param(
    [string]$SetupPath = '',
    [string]$StageDir = '',
    [string]$PreviousSetupPath = '',
    [switch]$SoftLaunch,
    [switch]$Force
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
if ([string]::IsNullOrEmpty($SetupPath)) { $SetupPath = Join-Path $root 'dist\OfficeRescue-Setup.exe' }
if ([string]::IsNullOrEmpty($StageDir)) { $StageDir = Join-Path $root 'dist\stage' }

$appId = '{5D50803A-EEC3-48C3-BD48-BE529E39C4D6}_is1'
$uninstallKey = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\' + $appId
$installDir = Join-Path $env:ProgramFiles 'OfficeRescue'
$startMenuLink = Join-Path $env:ProgramData 'Microsoft\Windows\Start Menu\Programs\OfficeRescue.lnk'
$desktopLink = Join-Path $env:PUBLIC 'Desktop\OfficeRescue.lnk'
$shotDir = Join-Path (Split-Path -Parent $SetupPath) 'test-shots'
$logDir = Join-Path (Split-Path -Parent $SetupPath) 'test-logs'

$script:results = New-Object System.Collections.Generic.List[object]

function Add-Result([string]$Name, [string]$State, [string]$Detail) {
    $script:results.Add([pscustomobject]@{ Name = $Name; State = $State; Detail = $Detail })
    $color = 'Green'
    if ($State -eq 'FAIL') { $color = 'Red' }
    if ($State -eq 'WARN') { $color = 'Yellow' }
    $line = '  [' + $State + '] ' + $Name
    if ($Detail) { $line += '   ' + $Detail }
    Write-Host $line -ForegroundColor $color
}

function Check([string]$Name, [bool]$Ok, [string]$Detail) {
    if ($Ok) { Add-Result $Name 'PASS' '' } else { Add-Result $Name 'FAIL' $Detail }
}

function Test-Admin {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    return (New-Object Security.Principal.WindowsPrincipal($id)).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Invoke-Program([string]$Path, [string[]]$ProgramArgs, [int]$TimeoutSeconds) {
    $p = Start-Process -FilePath $Path -ArgumentList $ProgramArgs -PassThru
    $null = $p.Handle   # keeps the exit code readable in Windows PowerShell 5.1
    if (-not $p.WaitForExit($TimeoutSeconds * 1000)) {
        try { $p.Kill() } catch { }
        return -999
    }
    return $p.ExitCode
}

$silent = @('/VERYSILENT', '/SUPPRESSMSGBOXES', '/NORESTART')

function Install-Silently([string]$LogName, [int]$TimeoutSeconds, [string]$Path = '') {
    if ([string]::IsNullOrEmpty($Path)) { $Path = $SetupPath }
    if (-not (Test-Path -LiteralPath $logDir)) { [void](New-Item -ItemType Directory -Path $logDir) }
    $log = Join-Path $logDir $LogName
    return (Invoke-Program $Path ($silent + @('/LOG="' + $log + '"')) $TimeoutSeconds)
}

function Wait-Until([scriptblock]$Condition, [int]$Seconds) {
    $until = [DateTime]::UtcNow.AddSeconds($Seconds)
    while ([DateTime]::UtcNow -lt $until) {
        if (& $Condition) { return $true }
        Start-Sleep -Milliseconds 500
    }
    return [bool](& $Condition)
}

function Save-Screenshot([string]$Name) {
    try {
        Add-Type -AssemblyName System.Windows.Forms
        Add-Type -AssemblyName System.Drawing
        if (-not (Test-Path -LiteralPath $shotDir)) { [void](New-Item -ItemType Directory -Path $shotDir) }
        $b = [System.Windows.Forms.SystemInformation]::VirtualScreen
        $bmp = New-Object System.Drawing.Bitmap($b.Width, $b.Height)
        $g = [System.Drawing.Graphics]::FromImage($bmp)
        $g.CopyFromScreen($b.Left, $b.Top, 0, 0, $bmp.Size)
        $bmp.Save((Join-Path $shotDir ($Name + '.png')), [System.Drawing.Imaging.ImageFormat]::Png)
        $g.Dispose(); $bmp.Dispose()
    }
    catch { }
}

# The OfficeRescue window belongs to the PowerShell process that the launcher started, so only look at that one.
function Find-RescueWindow([int]$LauncherId) {
    foreach ($child in @(Get-CimInstance Win32_Process -Filter ('ParentProcessId=' + $LauncherId) -ErrorAction SilentlyContinue)) {
        $p = Get-Process -Id ([int]$child.ProcessId) -ErrorAction SilentlyContinue
        if ($null -eq $p) { continue }
        try {
            if ($p.MainWindowTitle -and $p.MainWindowTitle.StartsWith('OfficeRescue')) { return $p }
        }
        catch { }
    }
    return $null
}

function Stop-Tree([int]$ProcessId) {
    foreach ($child in @(Get-CimInstance Win32_Process -Filter ('ParentProcessId=' + $ProcessId) -ErrorAction SilentlyContinue)) {
        Stop-Tree ([int]$child.ProcessId)
    }
    try { Stop-Process -Id $ProcessId -Force -ErrorAction Stop } catch { }
}

# How many entries called OfficeRescue Settings > Apps lists. A second copy would show up as a second entry.
function Get-ListedCopies {
    $count = 0
    foreach ($hive in @('HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall')) {
        if (-not (Test-Path -LiteralPath $hive)) { continue }
        foreach ($key in @(Get-ChildItem -LiteralPath $hive -ErrorAction SilentlyContinue)) {
            try { if ($key.GetValue('DisplayName') -eq 'OfficeRescue') { $count++ } } catch { }
        }
    }
    return $count
}

function Remove-Installation {
    $uninstaller = Join-Path $installDir 'unins000.exe'
    if (Test-Path -LiteralPath $uninstaller) {
        [void](Invoke-Program $uninstaller $silent 300)
        [void](Wait-Until { -not (Test-Path -LiteralPath $installDir) } 90)
    }
}

# The installed copy is whole: the files are the ones that were built, the shortcuts are there, nothing is
# read-only, and Settings > Apps lists OfficeRescue once, with the new version.
function Test-WholeCopy([string]$When, [string]$StagedExe, [string]$StagedScript) {
    $exe = Join-Path $installDir 'OfficeRescue.exe'
    $ps1 = Join-Path $installDir 'OfficeRescue.ps1'
    $exeOk = (Test-Path -LiteralPath $exe) -and ((Get-FileHash -LiteralPath $exe -Algorithm SHA256).Hash -eq (Get-FileHash -LiteralPath $StagedExe -Algorithm SHA256).Hash)
    Check ($When + ': OfficeRescue.exe is there and is the one that was built') $exeOk ('looked at ' + $exe)
    $ps1Ok = (Test-Path -LiteralPath $ps1) -and ((Get-FileHash -LiteralPath $ps1 -Algorithm SHA256).Hash -eq (Get-FileHash -LiteralPath $StagedScript -Algorithm SHA256).Hash)
    Check ($When + ': OfficeRescue.ps1 is there and is the one that was built') $ps1Ok ('looked at ' + $ps1)
    Check ($When + ': the script is not left read-only') ((Test-Path -LiteralPath $ps1) -and (-not (Get-Item -LiteralPath $ps1).IsReadOnly)) ''
    Check ($When + ': the Start menu shortcut is there') (Test-Path -LiteralPath $startMenuLink) $startMenuLink
    Check ($When + ': the desktop shortcut is there') (Test-Path -LiteralPath $desktopLink) $desktopLink
    $listed = Get-ListedCopies
    Check ($When + ': Settings > Apps lists OfficeRescue once') ($listed -eq 1) ('it is listed ' + $listed + ' times')
    $entry = $null
    try { $entry = Get-ItemProperty -LiteralPath $uninstallKey -ErrorAction Stop } catch { }
    $version = (Get-Item -LiteralPath $StagedExe).VersionInfo.ProductVersion
    Check ($When + ': the listed version is the new one') (($null -ne $entry) -and ($entry.DisplayVersion -eq $version)) ('expected ' + $version)
    $uninstallers = @(Get-ChildItem -LiteralPath $installDir -Filter 'unins*.exe' -ErrorAction SilentlyContinue)
    Check ($When + ': there is a single uninstaller') ($uninstallers.Count -eq 1) ('found ' + $uninstallers.Count)
    if (${env:ProgramFiles(x86)}) {
        $other = Join-Path ${env:ProgramFiles(x86)} 'OfficeRescue'
        Check ($When + ': no second copy was put in another folder') (-not (Test-Path -LiteralPath $other)) ($other + ' exists')
    }
}

# What a person who updates goes through: the previous release is on the PC, something is wrong with that copy,
# and the new setup is run over it. Nothing is uninstalled first.
function Test-Update([string]$PreviousSetup, [string]$StagedExe, [string]$StagedScript) {
    try {
        $code = Install-Silently 'OfficeRescue-test-previous-install.log' 300 $PreviousSetup
        $before = $null
        try { $before = (Get-ItemProperty -LiteralPath $uninstallKey -ErrorAction Stop).DisplayVersion } catch { }
        if (($code -ne 0) -or ($null -eq $before)) {
            Add-Result 'update from the previous release' 'WARN' ('the previous release did not install here (exit code ' + $code + '), so updating from it was not tested')
            return
        }
        Add-Result 'the previous release installs' 'PASS' ('version ' + $before)
        $exe = Join-Path $installDir 'OfficeRescue.exe'
        $ps1 = Join-Path $installDir 'OfficeRescue.ps1'

        # A damaged copy: no program, a changed script that is read-only, no shortcuts.
        Remove-Item -LiteralPath $exe -Force
        [System.IO.File]::WriteAllText($ps1, 'damaged on purpose by the installer test')
        Set-ItemProperty -LiteralPath $ps1 -Name IsReadOnly -Value $true
        Remove-Item -LiteralPath $startMenuLink -Force -ErrorAction SilentlyContinue
        Remove-Item -LiteralPath $desktopLink -Force -ErrorAction SilentlyContinue
        $code = Install-Silently 'OfficeRescue-test-update.log' 300
        Check 'the new setup finishes over the damaged copy (exit code 0)' ($code -eq 0) ('exit code ' + $code)
        Test-WholeCopy 'after the update' $StagedExe $StagedScript
        $log = Join-Path $logDir 'OfficeRescue-test-update.log'
        $noticed = (Test-Path -LiteralPath $log) -and [bool](Select-String -LiteralPath $log -SimpleMatch ('Found OfficeRescue ' + $before) -Quiet)
        Check 'Setup noticed the installed copy and treated this as an update' $noticed ('the setup log has no line "Found OfficeRescue ' + $before + '"')

        # Windows loses its list entry for the program: the setup puts it back, still as one copy.
        Remove-Item -LiteralPath $uninstallKey -Recurse -Force
        Remove-Item -LiteralPath $exe -Force
        $code = Install-Silently 'OfficeRescue-test-update-2.log' 300
        Check 'the new setup finishes when Windows has lost its entry (exit code 0)' ($code -eq 0) ('exit code ' + $code)
        Test-WholeCopy 'after the entry was lost' $StagedExe $StagedScript

        # The uninstaller removes what both installs put there.
        $uninstaller = Join-Path $installDir 'unins000.exe'
        if (Test-Path -LiteralPath $uninstaller) {
            $code = Invoke-Program $uninstaller $silent 300
            Check 'the uninstaller finishes after an update (exit code 0)' ($code -eq 0) ('exit code ' + $code)
            $gone = Wait-Until { -not (Test-Path -LiteralPath $installDir) } 90
            Check 'the uninstaller removes the whole program folder' $gone ($installDir + ' is still there')
            Check 'the shortcuts are removed' (-not ((Test-Path -LiteralPath $startMenuLink) -or (Test-Path -LiteralPath $desktopLink))) ''
            Check 'nothing is left in Settings > Apps' ((Get-ListedCopies) -eq 0) ''
        }
    }
    catch {
        Add-Result 'update from the previous release' 'WARN' ('stopped by a problem in the test itself: ' + $_.Exception.Message)
    }
    finally {
        Remove-Installation
    }
}

if (-not (Test-Admin)) { throw 'Please run this in a PowerShell window that was opened as administrator (right-click PowerShell, Run as administrator).' }
if (-not (Test-Path -LiteralPath $SetupPath)) { throw ('The installer was not found: ' + $SetupPath + '. Run installer\Build-Installer.ps1 first.') }
if ((Test-Path -LiteralPath $uninstallKey) -and -not $Force) {
    throw 'OfficeRescue is already installed on this PC. This test installs it and removes it again, so it would remove that copy. Use -Force if that is what you want.'
}

$launcherProcess = $null
try {
    Write-Host ''
    Write-Host ('Testing ' + $SetupPath) -ForegroundColor White

    Write-Host ''
    Write-Host '== The built files' -ForegroundColor Cyan
    $stagedExe = Join-Path $StageDir 'OfficeRescue.exe'
    $stagedScript = Join-Path $StageDir 'OfficeRescue.ps1'
    Check 'the staged launcher and script exist' ((Test-Path -LiteralPath $stagedExe) -and (Test-Path -LiteralPath $stagedScript)) ('looked in ' + $StageDir)
    if (Test-Path -LiteralPath $stagedExe) {
        $code = Invoke-Program $stagedExe @('--check') 60
        Check 'the launcher finds its script, PowerShell and loading picture (OfficeRescue.exe --check)' ($code -eq 0) ('exit code ' + $code + ' (4 = script, 5 = PowerShell, 6 = picture)')
    }

    Write-Host ''
    Write-Host '== Update from the previous release (nothing is uninstalled first)' -ForegroundColor Cyan
    if ([string]::IsNullOrEmpty($PreviousSetupPath)) {
        Add-Result 'update from the previous release' 'WARN' 'skipped: no previous installer was given (-PreviousSetupPath)'
    }
    elseif (-not (Test-Path -LiteralPath $PreviousSetupPath)) {
        Add-Result 'update from the previous release' 'WARN' ('skipped: the file was not found: ' + $PreviousSetupPath)
    }
    elseif (-not ((Test-Path -LiteralPath $stagedExe) -and (Test-Path -LiteralPath $stagedScript))) {
        Add-Result 'update from the previous release' 'WARN' 'skipped: the built files are missing'
    }
    else {
        Remove-Installation   # only does anything with -Force, when a copy was already installed
        Test-Update $PreviousSetupPath $stagedExe $stagedScript
    }

    Write-Host ''
    Write-Host '== Install' -ForegroundColor Cyan
    $code = Install-Silently 'OfficeRescue-test-install.log' 300
    Check 'silent install finishes with exit code 0' ($code -eq 0) ('exit code ' + $code)
    $installedExe = Join-Path $installDir 'OfficeRescue.exe'
    $installedScript = Join-Path $installDir 'OfficeRescue.ps1'
    foreach ($f in @('OfficeRescue.exe', 'OfficeRescue.ps1', 'LICENSE', 'unins000.exe')) {
        Check ('installed: ' + $f) (Test-Path -LiteralPath (Join-Path $installDir $f)) ('not in ' + $installDir)
    }
    if ((Test-Path -LiteralPath $installedScript) -and (Test-Path -LiteralPath $stagedScript)) {
        $same = ((Get-FileHash -LiteralPath $installedScript -Algorithm SHA256).Hash -eq (Get-FileHash -LiteralPath $stagedScript -Algorithm SHA256).Hash)
        Check 'the installed script is the one that was built' $same ''
    }
    Check 'Start menu shortcut exists' (Test-Path -LiteralPath $startMenuLink) $startMenuLink
    Check 'desktop shortcut exists' (Test-Path -LiteralPath $desktopLink) $desktopLink
    if (Test-Path -LiteralPath $startMenuLink) {
        $target = (New-Object -ComObject WScript.Shell).CreateShortcut($startMenuLink).TargetPath
        Check 'the Start menu shortcut opens OfficeRescue.exe' ($target -ieq $installedExe) ('points at ' + $target)
    }
    $entry = $null
    try { $entry = Get-ItemProperty -LiteralPath $uninstallKey -ErrorAction Stop } catch { }
    Check 'it is listed under Settings > Apps' ($null -ne $entry) ''
    if ($null -ne $entry) {
        Check 'the listed name is OfficeRescue' ($entry.DisplayName -eq 'OfficeRescue') ('name is ' + $entry.DisplayName)
        Check 'the listed version matches the program' ($entry.DisplayVersion -eq (Get-Item -LiteralPath $stagedExe).VersionInfo.ProductVersion) ('listed ' + $entry.DisplayVersion)
    }
    if (Test-Path -LiteralPath $installDir) {
        $acl = Get-Acl -LiteralPath $installDir
        $writable = @($acl.Access | Where-Object {
                $_.AccessControlType -eq 'Allow' -and
                ($_.IdentityReference.Value -match '(?i)(\\Users|Everyone|Authenticated Users)$') -and
                (($_.FileSystemRights.ToString() -match 'Write|Modify|FullControl|CreateFiles|AppendData'))
            })
        Check 'ordinary users cannot change the installed files' ($writable.Count -eq 0) ('write access for ' + (($writable | ForEach-Object { $_.IdentityReference.Value }) -join ', '))
    }
    if (Test-Path -LiteralPath $installedExe) {
        $code = Invoke-Program $installedExe @('--check') 60
        Check 'the installed launcher passes its own check' ($code -eq 0) ('exit code ' + $code)
    }

    Write-Host ''
    Write-Host '== Start' -ForegroundColor Cyan
    $found = $null
    if (Test-Path -LiteralPath $installedExe) {
        $launcherProcess = Start-Process -FilePath $installedExe -PassThru
        $null = $launcherProcess.Handle
        Start-Sleep -Seconds 2
        Save-Screenshot 'loading-screen'
        $null = Wait-Until { $null -ne (Find-RescueWindow $launcherProcess.Id) } 120
        $found = Find-RescueWindow $launcherProcess.Id
        if ($null -ne $found) {
            Add-Result 'the OfficeRescue window opens' 'PASS' ('window: ' + $found.MainWindowTitle)
            Start-Sleep -Seconds 3
            Save-Screenshot 'window'
        }
        elseif ($SoftLaunch -and -not $launcherProcess.HasExited) {
            Add-Result 'the OfficeRescue window opens' 'WARN' 'no window could be seen from here, but the launcher kept running (this PC may have no visible desktop)'
        }
        else {
            Add-Result 'the OfficeRescue window opens' 'FAIL' ('no window within 120 seconds; the launcher ' + $(if ($launcherProcess.HasExited) { 'stopped with exit code ' + $launcherProcess.ExitCode } else { 'was still running' }))
        }

        if (-not $launcherProcess.HasExited) {
            $started = Get-Date
            $second = Start-Process -FilePath $installedExe -PassThru
            $null = $second.Handle
            $done = $second.WaitForExit(40000)
            if (-not $done) { try { $second.Kill() } catch { } }
            $took = ((Get-Date) - $started).TotalSeconds
            Check 'a second copy does not start a second OfficeRescue' ($done -and $second.ExitCode -eq 0) ('exit code ' + $(if ($done) { $second.ExitCode } else { 'none (still running)' }))
            Check 'the first copy was not disturbed' (-not $launcherProcess.HasExited) ''

            $code = Install-Silently 'OfficeRescue-test-busy.log' 90
            Check 'Setup will not replace OfficeRescue while it runs' ($code -ne 0) 'the installer went ahead while OfficeRescue was open'
            Check 'the installed files are still there' (Test-Path -LiteralPath $installedScript) ''
        }
    }

    Write-Host ''
    Write-Host '== Close it again' -ForegroundColor Cyan
    if ($null -ne $launcherProcess) {
        Stop-Tree $launcherProcess.Id
        if ($null -ne $found) { Stop-Tree $found.Id }
        Start-Sleep -Seconds 2
    }
    Check 'nothing of OfficeRescue is left running' (-not (Get-Process -Name 'OfficeRescue' -ErrorAction SilentlyContinue)) ''

    Write-Host ''
    Write-Host '== Install over the top (an update)' -ForegroundColor Cyan
    $code = Install-Silently 'OfficeRescue-test-update.log' 300
    Check 'installing again finishes with exit code 0' ($code -eq 0) ('exit code ' + $code)
    Check 'the files are still there' ((Test-Path -LiteralPath $installedExe) -and (Test-Path -LiteralPath $installedScript)) ''

    Write-Host ''
    Write-Host '== Uninstall' -ForegroundColor Cyan
    $uninstaller = Join-Path $installDir 'unins000.exe'
    if (Test-Path -LiteralPath $uninstaller) {
        $code = Invoke-Program $uninstaller $silent 300
        Check 'silent uninstall finishes with exit code 0' ($code -eq 0) ('exit code ' + $code)
        # The uninstaller hands over to a copy of itself, so wait for the files to go.
        $gone = Wait-Until { -not (Test-Path -LiteralPath $installDir) } 90
        Check 'the program folder is removed' $gone ($installDir + ' is still there')
        Check 'the Start menu shortcut is removed' (-not (Test-Path -LiteralPath $startMenuLink)) ''
        Check 'the desktop shortcut is removed' (-not (Test-Path -LiteralPath $desktopLink)) ''
        Check 'it is no longer listed under Settings > Apps' (-not (Test-Path -LiteralPath $uninstallKey)) ''
    }
    else {
        Add-Result 'uninstall' 'FAIL' 'unins000.exe was not installed'
    }
}
finally {
    if ($null -ne $launcherProcess) { Stop-Tree $launcherProcess.Id }
    # Leave the PC as it was found, even when a check above threw.
    $leftover = Join-Path $installDir 'unins000.exe'
    if (Test-Path -LiteralPath $leftover) {
        Write-Host 'Cleaning up: removing the test installation.' -ForegroundColor Yellow
        [void](Invoke-Program $leftover $silent 300)
        [void](Wait-Until { -not (Test-Path -LiteralPath $installDir) } 90)
    }
}

$failed = @($script:results | Where-Object { $_.State -eq 'FAIL' }).Count
$warned = @($script:results | Where-Object { $_.State -eq 'WARN' }).Count
Write-Host ''
if ($failed -eq 0) {
    $message = 'Installer test: all ' + $script:results.Count + ' checks passed'
    if ($warned -gt 0) { $message += ' (' + $warned + ' warning)' }
    Write-Host ($message + '.') -ForegroundColor Green
}
else {
    Write-Host ('Installer test: ' + $failed + ' of ' + $script:results.Count + ' checks failed.') -ForegroundColor Red
}
exit $failed
