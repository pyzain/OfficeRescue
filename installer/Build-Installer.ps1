<#
.SYNOPSIS
    Builds OfficeRescue-Setup.exe, the installer people download from GitHub.

.DESCRIPTION
    1. Builds OfficeRescue.ps1 from the parts in src\ (the same step as build\Build-OfficeRescue.ps1).
    2. Compiles OfficeRescue.exe, the small launcher with the loading screen, using the C# compiler that
       ships with Windows. Nothing extra has to be installed for this step.
    3. Prepares the wizard pictures: plain PNG copies, and a bitmap for the loading picture of Setup.
    4. Compiles the installer with Inno Setup 6.6 or newer. If Inno Setup is missing, the script offers to
       install it with winget (unless -NonInteractive is used).

    The result is in dist\ : OfficeRescue-Setup.exe and SHA256SUMS.txt. dist\stage holds the files that go
    into the installer. Run installer\Test-Installer.ps1 afterwards to try the installer on this PC.

.PARAMETER Version
    Version number to build, for example 2.0.1. Defaults to the version written in src\00-header.ps1.

.PARAMETER OutDir
    Where to put the results. Defaults to the dist folder in the repository root.

.PARAMETER NonInteractive
    Never ask questions and never install anything. Used by the build on GitHub.
#>
[CmdletBinding()]
param(
    [string]$Version = '',
    [string]$OutDir = '',
    [switch]$NonInteractive
)

$ErrorActionPreference = 'Stop'
$timer = [System.Diagnostics.Stopwatch]::StartNew()

$root = Split-Path -Parent $PSScriptRoot
if ([string]::IsNullOrEmpty($OutDir)) { $OutDir = Join-Path $root 'dist' }
$OutDir = [System.IO.Path]::GetFullPath($OutDir)
$stage = Join-Path $OutDir 'stage'
$work = Join-Path $OutDir 'build'

function Write-Step([string]$text) {
    Write-Host ''
    Write-Host ('== ' + $text) -ForegroundColor Cyan
}

function Get-ToolVersion {
    $header = Join-Path (Join-Path $root 'src') '00-header.ps1'
    $text = [System.IO.File]::ReadAllText($header)
    $m = [regex]::Match($text, '\$script:ToolVersion\s*=\s*''([0-9]+\.[0-9]+\.[0-9]+)''')
    if (-not $m.Success) { throw 'Could not find the version number ($script:ToolVersion) in src\00-header.ps1.' }
    return $m.Groups[1].Value
}

# Same idea as in build\Build-OfficeRescue.ps1: keep only the parts of a PNG that are needed to draw it. Files
# written through some tools carry extra metadata, and the installer should not depend on which tool saved them.
function Copy-PlainPng([string]$From, [string]$To) {
    $bytes = [System.IO.File]::ReadAllBytes($From)
    $signature = @(137, 80, 78, 71, 13, 10, 26, 10)
    if ($bytes.Length -lt 20) { throw ('Not a PNG file (too short): ' + $From) }
    for ($i = 0; $i -lt 8; $i++) { if ($bytes[$i] -ne $signature[$i]) { throw ('Not a PNG file: ' + $From) } }
    $needed = @('IHDR', 'PLTE', 'tRNS', 'IDAT', 'IEND')
    $ms = New-Object System.IO.MemoryStream
    $ms.Write($bytes, 0, 8)
    $pos = 8
    while ($pos + 12 -le $bytes.Length) {
        $len = ([long]$bytes[$pos] * 16777216) + ([long]$bytes[$pos + 1] * 65536) + ([long]$bytes[$pos + 2] * 256) + [long]$bytes[$pos + 3]
        $type = [System.Text.Encoding]::ASCII.GetString($bytes, $pos + 4, 4)
        if ($pos + 12 + $len -gt $bytes.Length) { throw ('PNG file is cut off: ' + $From) }
        if ($needed -ccontains $type) { $ms.Write($bytes, $pos, [int]($len + 12)) }
        $pos += [int]($len + 12)
    }
    [System.IO.File]::WriteAllBytes($To, $ms.ToArray())
}

function Find-Csc {
    $win = $env:WINDIR
    if ([string]::IsNullOrEmpty($win)) { $win = 'C:\Windows' }
    $candidates = @(
        (Join-Path $win 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'),
        (Join-Path $win 'Microsoft.NET\Framework\v4.0.30319\csc.exe')
    )
    foreach ($c in $candidates) { if (Test-Path -LiteralPath $c) { return $c } }
    throw 'The C# compiler (csc.exe) that comes with .NET Framework 4 was not found. It is part of Windows 10 and 11; this PC may need its Windows features repaired.'
}

function Find-Iscc {
    if ($env:OFFICERESCUE_ISCC -and (Test-Path -LiteralPath $env:OFFICERESCUE_ISCC)) { return $env:OFFICERESCUE_ISCC }
    $folders = New-Object System.Collections.Generic.List[string]
    foreach ($key in @(
            'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Inno Setup 6_is1',
            'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\Inno Setup 6_is1',
            'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Inno Setup 6_is1')) {
        try {
            $item = Get-ItemProperty -LiteralPath $key -ErrorAction Stop
            if ($item.InstallLocation) { $folders.Add([string]$item.InstallLocation) }
        }
        catch { }
    }
    $bases = New-Object System.Collections.Generic.List[string]
    $pf86 = [Environment]::GetEnvironmentVariable('ProgramFiles(x86)')
    if ($pf86) { $bases.Add($pf86) }
    if ($env:ProgramFiles) { $bases.Add($env:ProgramFiles) }
    if ($env:LOCALAPPDATA) { $bases.Add((Join-Path $env:LOCALAPPDATA 'Programs')) }
    foreach ($b in $bases) {
        foreach ($d in @(Get-ChildItem -LiteralPath $b -Filter 'Inno Setup *' -Directory -ErrorAction SilentlyContinue | Sort-Object Name -Descending)) {
            $folders.Add($d.FullName)
        }
    }
    foreach ($f in $folders) {
        $exe = Join-Path $f 'ISCC.exe'
        if (Test-Path -LiteralPath $exe) { return $exe }
    }
    $onPath = Get-Command 'ISCC.exe' -ErrorAction SilentlyContinue
    if ($onPath) { return $onPath.Source }
    return ''
}

function Install-InnoSetup {
    $winget = Get-Command 'winget.exe' -ErrorAction SilentlyContinue
    if (-not $winget) { return $false }
    Write-Host 'Installing Inno Setup with winget (this needs a few minutes the first time)...'
    & $winget.Source install --id JRSoftware.InnoSetup --exact --silent --accept-package-agreements --accept-source-agreements
    return ($LASTEXITCODE -eq 0)
}

if ([string]::IsNullOrEmpty($Version)) { $Version = Get-ToolVersion }
if ($Version -notmatch '^[0-9]+\.[0-9]+\.[0-9]+$') { throw ('The version must look like 2.0.1 (got "' + $Version + '").') }
Write-Host ('Building the OfficeRescue installer, version ' + $Version) -ForegroundColor White

Write-Step 'Preparing the folders'
# Old build folders are replaced, but only when an earlier run of this script made them. A stage or build folder
# in an output folder that was chosen by hand could belong to something else.
$marker = Join-Path $OutDir '.officerescue-build'
if (((Test-Path -LiteralPath $stage) -or (Test-Path -LiteralPath $work)) -and -not (Test-Path -LiteralPath $marker)) {
    throw ('The folder ' + $OutDir + ' already has a stage or build folder that this script did not create. Choose another -OutDir.')
}
if (Test-Path -LiteralPath $stage) { Remove-Item -LiteralPath $stage -Recurse -Force }
if (Test-Path -LiteralPath $work) { Remove-Item -LiteralPath $work -Recurse -Force }
foreach ($d in @($OutDir, $stage, (Join-Path $stage 'art'), $work)) {
    if (-not (Test-Path -LiteralPath $d)) { [void](New-Item -ItemType Directory -Path $d) }
}
[System.IO.File]::WriteAllText($marker, "Made by installer\Build-Installer.ps1. Folders here named stage and build are replaced on every build.`r`n")

Write-Step 'Building OfficeRescue.ps1 from the parts in src'
$builtScript = Join-Path $stage 'OfficeRescue.ps1'
& (Join-Path $root 'build\Build-OfficeRescue.ps1') -Root $root -Output $builtScript
$committed = Join-Path $root 'OfficeRescue.ps1'
if (Test-Path -LiteralPath $committed) {
    $a = (Get-FileHash -LiteralPath $committed -Algorithm SHA256).Hash
    $b = (Get-FileHash -LiteralPath $builtScript -Algorithm SHA256).Hash
    if ($a -ne $b) {
        Write-Warning 'The OfficeRescue.ps1 in the repository root is not what src\ builds. The installer uses the fresh build. Run build\Build-OfficeRescue.ps1 and commit the result.'
    }
}
Copy-Item -LiteralPath (Join-Path $root 'LICENSE') -Destination (Join-Path $stage 'LICENSE')

Write-Step 'Preparing the pictures'
$art = Join-Path $stage 'art'
foreach ($name in @('wizard.png', 'wizard-small.png', 'splash.png')) {
    $from = Join-Path (Join-Path $root 'assets') $name
    if (-not (Test-Path -LiteralPath $from)) { throw ('Picture not found: ' + $from + '. Run tools\make_installer_art.py to create it.') }
    Copy-PlainPng -From $from -To (Join-Path $art $name)
    Write-Host ('  ' + $name)
}
# Setup can only show a bitmap in its loading picture, so make one from the splash PNG.
Add-Type -AssemblyName System.Drawing
$image = [System.Drawing.Image]::FromFile((Join-Path $art 'splash.png'))
try { $image.Save((Join-Path $art 'splash.bmp'), [System.Drawing.Imaging.ImageFormat]::Bmp) }
finally { $image.Dispose() }
Write-Host '  splash.bmp'

Write-Step 'Compiling OfficeRescue.exe (the launcher)'
$csc = Find-Csc
Write-Host ('  compiler: ' + $csc)
$launcherDir = Join-Path $PSScriptRoot 'launcher'
$assemblyInfo = Join-Path $work 'AssemblyInfo.g.cs'
$info = @(
    'using System.Reflection;',
    '[assembly: AssemblyTitle("OfficeRescue")]',
    '[assembly: AssemblyDescription("Fix a stuck Microsoft Office install")]',
    '[assembly: AssemblyCompany("Zain Raza")]',
    '[assembly: AssemblyProduct("OfficeRescue")]',
    '[assembly: AssemblyCopyright("Copyright (c) 2026 pyzain")]',
    ('[assembly: AssemblyVersion("' + $Version + '.0")]'),
    ('[assembly: AssemblyFileVersion("' + $Version + '.0")]'),
    ('[assembly: AssemblyInformationalVersion("' + $Version + '")]')
)
[System.IO.File]::WriteAllText($assemblyInfo, (($info -join "`r`n") + "`r`n"), (New-Object System.Text.UTF8Encoding($false)))
$exe = Join-Path $stage 'OfficeRescue.exe'
$cscArgs = @(
    '/nologo', '/target:winexe', '/platform:anycpu', '/optimize+', '/warn:4',
    ('/out:' + $exe),
    ('/win32icon:' + (Join-Path $root 'assets\officerescue.ico')),
    ('/win32manifest:' + (Join-Path $launcherDir 'OfficeRescue.manifest')),
    ('/resource:' + (Join-Path $art 'splash.png') + ',OfficeRescue.splash.png'),
    '/reference:System.Windows.Forms.dll', '/reference:System.Drawing.dll',
    (Join-Path $launcherDir 'OfficeRescue.cs'),
    $assemblyInfo
)
& $csc @cscArgs
if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $exe)) { throw ('The launcher did not compile (compiler exit code ' + $LASTEXITCODE + ').') }
Write-Host ('  built ' + $exe + ' (' + [math]::Round((Get-Item -LiteralPath $exe).Length / 1KB) + ' KB)')

Write-Step 'Compiling the installer with Inno Setup'
$iscc = Find-Iscc
if (-not $iscc) {
    if ($NonInteractive) { throw 'Inno Setup was not found. Install Inno Setup 6.6 or newer (https://jrsoftware.org/isdl.php) and run this again.' }
    Write-Host 'Inno Setup is not installed on this PC.' -ForegroundColor Yellow
    $answer = Read-Host 'Install it now with winget? (y/n)'
    if ($answer -match '^[yY]') {
        if (-not (Install-InnoSetup)) { throw 'The installation with winget did not work. Install Inno Setup from https://jrsoftware.org/isdl.php and run this again.' }
        $iscc = Find-Iscc
    }
    if (-not $iscc) { throw 'Inno Setup was not found. Install Inno Setup 6.6 or newer (https://jrsoftware.org/isdl.php) and run this again.' }
}
Write-Host ('  compiler: ' + $iscc)
$issArgs = @(
    ('/DAppVersion=' + $Version),
    ('/DStageDir=' + $stage),
    ('/DOutDir=' + $OutDir),
    (Join-Path $PSScriptRoot 'OfficeRescue.iss')
)
& $iscc @issArgs
if ($LASTEXITCODE -ne 0) {
    Write-Host ''
    Write-Host 'Inno Setup stopped with an error (see above). If it says that 6.6 or newer is required, update it:' -ForegroundColor Yellow
    Write-Host '  winget upgrade --id JRSoftware.InnoSetup' -ForegroundColor Yellow
    throw ('Inno Setup failed (exit code ' + $LASTEXITCODE + ').')
}
$setup = Join-Path $OutDir 'OfficeRescue-Setup.exe'
if (-not (Test-Path -LiteralPath $setup)) { throw 'Inno Setup finished but OfficeRescue-Setup.exe is not there.' }

Write-Step 'Writing the checksum'
$hash = (Get-FileHash -LiteralPath $setup -Algorithm SHA256).Hash.ToLowerInvariant()
$sums = Join-Path $OutDir 'SHA256SUMS.txt'
[System.IO.File]::WriteAllText($sums, ($hash + '  OfficeRescue-Setup.exe' + "`n"), (New-Object System.Text.UTF8Encoding($false)))
Write-Host ('  ' + $hash + '  OfficeRescue-Setup.exe')

$timer.Stop()
Write-Host ''
Write-Host ('Done in ' + [math]::Round($timer.Elapsed.TotalSeconds) + ' seconds.') -ForegroundColor Green
Write-Host ('  Installer: ' + $setup + ' (' + [math]::Round((Get-Item -LiteralPath $setup).Length / 1MB, 1) + ' MB)')
Write-Host '  Try it on this PC:  installer\Test-Installer.ps1  (run it in a PowerShell window opened as administrator)'
