<#
.SYNOPSIS
    Builds the single-file OfficeRescue.ps1 from the parts in src\.

.DESCRIPTION
    The parts are joined in file-name order, the icon placeholder is replaced with the Base64 PNG from
    assets/officerescue-embed.png (wrapped to 100 characters per line), the result is written as ASCII with CRLF line endings (Windows PowerShell 5.1
    reads BOM-less UTF-8 as ANSI, so the script stays pure ASCII) and parsed once to catch syntax errors.

    Only the chunks a PNG needs to be drawn are embedded (header, palette, transparency, pixel data, end).
    Metadata that a picture editor or a file system tool may have added to the file is left out, so the
    built script is the same whichever program last saved the picture.

.PARAMETER Root
    Repository root. Defaults to the folder above this script.

.PARAMETER Output
    Output file. Defaults to OfficeRescue.ps1 in the repository root.
#>
[CmdletBinding()]
param(
    [string]$Root = '',
    [string]$Output = ''
)

$ErrorActionPreference = 'Stop'
if ([string]::IsNullOrEmpty($Root)) { $Root = Split-Path -Parent $PSScriptRoot }
if ([string]::IsNullOrEmpty($Output)) { $Output = Join-Path $Root 'OfficeRescue.ps1' }

$srcDir = Join-Path $Root 'src'
$parts = @(Get-ChildItem -Path $srcDir -Filter '*.ps1' | Sort-Object -Property Name)
if ($parts.Count -eq 0) { throw ('No source files found in ' + $srcDir) }

$sb = New-Object System.Text.StringBuilder
foreach ($p in $parts) {
    $text = [System.IO.File]::ReadAllText($p.FullName, [System.Text.Encoding]::UTF8)
    $text = $text.TrimStart([char]0xFEFF).Replace("`r`n", "`n").Trim("`n")
    [void]$sb.Append($text).Append("`n`n")
}
$all = $sb.ToString().TrimEnd("`n") + "`n"

function Get-PlainPng {
    param([byte[]]$Bytes)
    $signature = @(137, 80, 78, 71, 13, 10, 26, 10)
    if ($Bytes.Length -lt 20) { throw 'The icon file is too short to be a PNG.' }
    for ($i = 0; $i -lt 8; $i++) { if ($Bytes[$i] -ne $signature[$i]) { throw 'The icon file is not a PNG.' } }
    $needed = @('IHDR', 'PLTE', 'tRNS', 'IDAT', 'IEND')
    $ms = New-Object System.IO.MemoryStream
    $ms.Write($Bytes, 0, 8)
    $pos = 8
    while ($pos + 12 -le $Bytes.Length) {
        $len = ([long]$Bytes[$pos] * 16777216) + ([long]$Bytes[$pos + 1] * 65536) + ([long]$Bytes[$pos + 2] * 256) + [long]$Bytes[$pos + 3]
        $type = [System.Text.Encoding]::ASCII.GetString($Bytes, $pos + 4, 4)
        if ($pos + 12 + $len -gt $Bytes.Length) { throw 'The icon file is cut off.' }
        if ($needed -ccontains $type) { $ms.Write($Bytes, $pos, [int]($len + 12)) }
        $pos += [int]($len + 12)
    }
    return , $ms.ToArray()
}

$iconFile = Join-Path (Join-Path $Root 'assets') 'officerescue-embed.png'
if ($all.Contains('@@ICON_PNG_B64@@')) {
    if (-not (Test-Path -LiteralPath $iconFile)) { throw ('Icon not found: ' + $iconFile) }
    $plain = Get-PlainPng -Bytes ([System.IO.File]::ReadAllBytes($iconFile))
    $b64 = [Convert]::ToBase64String($plain)
    $wrapped = New-Object System.Collections.Generic.List[string]
    for ($i = 0; $i -lt $b64.Length; $i += 100) { $wrapped.Add($b64.Substring($i, [Math]::Min(100, $b64.Length - $i))) }
    $all = $all.Replace('@@ICON_PNG_B64@@', ($wrapped.ToArray() -join "`n"))
}

$lineNo = 0
$bad = New-Object System.Collections.Generic.List[string]
foreach ($line in $all.Split("`n")) {
    $lineNo++
    foreach ($ch in $line.ToCharArray()) {
        if ([int]$ch -gt 126 -or ([int]$ch -lt 32 -and $ch -ne [char]9)) { $bad.Add(('line ' + $lineNo + ': character code ' + [int]$ch)); break }
    }
}
if ($bad.Count -gt 0) { throw ('Non-ASCII or control characters found: ' + (($bad | Select-Object -First 10) -join '; ')) }

$bytes = [System.Text.Encoding]::ASCII.GetBytes($all.Replace("`n", "`r`n"))
[System.IO.File]::WriteAllBytes($Output, $bytes)

$errors = $null
$tokens = $null
[void][System.Management.Automation.Language.Parser]::ParseFile($Output, [ref]$tokens, [ref]$errors)
if ($errors -and $errors.Count -gt 0) {
    foreach ($e in ($errors | Select-Object -First 10)) { Write-Host ('  line ' + $e.Extent.StartLineNumber + ': ' + $e.Message) -ForegroundColor Red }
    throw ('Parse errors in ' + $Output)
}

$hash = (Get-FileHash -LiteralPath $Output -Algorithm SHA256).Hash.Substring(0, 12).ToLower()
Write-Host ('Built ' + $Output + ': ' + $parts.Count + ' parts, ' + $all.Split("`n").Count + ' lines, ' + $bytes.Length + ' bytes, sha256 ' + $hash)
