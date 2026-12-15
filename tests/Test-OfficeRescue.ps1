<#
.SYNOPSIS
    Runs OfficeRescue's own checks on this PC. Nothing is installed or removed.

.DESCRIPTION
    1. -Mode SelfTest: the program's logic, the window model and the engine-to-window pipeline.
    2. -Mode GuiCheck: builds the real window without showing it, plays the demo runs through it and
       saves a picture of each page in OfficeRescue-Reports\gui-check (Windows only).

.PARAMETER SkipWindow
    Run only the self-test.

.PARAMETER Script
    The program to test. Default: OfficeRescue.ps1 in the repository root (build it first).
#>
[CmdletBinding()]
param(
    [switch]$SkipWindow,
    [string]$Script = ''
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
if ([string]::IsNullOrEmpty($Script)) { $Script = Join-Path $root 'OfficeRescue.ps1' }
if (-not (Test-Path -LiteralPath $Script)) {
    throw ('OfficeRescue.ps1 was not found at ' + $Script + '. Build it first: powershell -NoProfile -File build\Build-OfficeRescue.ps1')
}

$hostExe = (Get-Process -Id $PID).Path
$sta = @()
if ($env:OS -eq 'Windows_NT') { $sta = @('-STA') }
$failed = New-Object System.Collections.Generic.List[string]

function Invoke-Check {
    param([string]$Name, [string[]]$Arguments)
    Write-Host ''
    Write-Host ('=== ' + $Name) -ForegroundColor Cyan
    & $hostExe -NoProfile -ExecutionPolicy Bypass @sta -File $Script @Arguments
    $code = $LASTEXITCODE
    if ($code -ne 0) {
        Write-Host ($Name + ' failed (exit code ' + $code + ')') -ForegroundColor Red
        $failed.Add($Name)
    }
    else {
        Write-Host ($Name + ' passed') -ForegroundColor Green
    }
}

Invoke-Check -Name 'Self-test' -Arguments @('-Mode', 'SelfTest', '-NoElevate')
if (-not $SkipWindow) {
    Invoke-Check -Name 'Window check' -Arguments @('-Mode', 'GuiCheck', '-NoElevate')
    $pictures = Join-Path (Join-Path (Split-Path -Parent (Resolve-Path -LiteralPath $Script)) 'OfficeRescue-Reports') 'gui-check'
    if (Test-Path -LiteralPath $pictures) { Write-Host ('Pictures of the window: ' + $pictures) }
}

Write-Host ''
if ($failed.Count -gt 0) {
    Write-Host ('Failed: ' + ($failed.ToArray() -join ', ')) -ForegroundColor Red
    exit 1
}
Write-Host 'All checks passed.' -ForegroundColor Green
exit 0
