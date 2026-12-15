<#
.SYNOPSIS
    Tries OfficeRescue-Setup.exe on this PC: install, start, install over it, uninstall.

.DESCRIPTION
    Run it in a PowerShell window that was opened as administrator, after installer\Build-Installer.ps1.
    The test installs OfficeRescue, starts it, checks that a second copy and a second installer behave, installs
    over it, and removes it again. It never touches Microsoft Office. The same script runs in the build on GitHub.

    It refuses to run when OfficeRescue is already installed on this PC, because it would remove that copy.

.PARAMETER SetupPath
    The installer to test. Defaults to dist\OfficeRescue-Setup.exe.

.PARAMETER StageDir
    The folder Build-Installer.ps1 filled. Defaults to dist\stage.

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

function Install-Silently([string]$LogName, [int]$TimeoutSeconds) {
    if (-not (Test-Path -LiteralPath $logDir)) { [void](New-Item -ItemType Directory -Path $logDir) }
    $log = Join-Path $logDir $LogName
    return (Invoke-Program $SetupPath ($silent + @('/LOG="' + $log + '"')) $TimeoutSeconds)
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
