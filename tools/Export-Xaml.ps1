# Writes every piece of window markup (the main window and the per-row snippets) to one JSON file, so
# tools/xaml_check.py can check it on any computer. No window is opened.
param([Parameter(Mandatory = $true)][string]$Out)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$parts = Get-ChildItem -Path (Join-Path $root 'src') -Filter '*.ps1' | Sort-Object Name |
    Where-Object { $_.Name -notlike '00-*' -and $_.Name -notlike '99-*' -and $_.Name -notlike '9*-selftest*' -and $_.Name -notlike '90-*' }
$text = New-Object System.Text.StringBuilder
foreach ($p in $parts) { [void]$text.AppendLine([System.IO.File]::ReadAllText($p.FullName)) }
$png = [Convert]::ToBase64String([System.IO.File]::ReadAllBytes((Join-Path (Join-Path $root 'assets') 'officerescue-embed.png')))
$code = $text.ToString().Replace('@@ICON_PNG_B64@@', $png)
$tmp = Join-Path ([System.IO.Path]::GetTempPath()) ('or-xaml-' + [guid]::NewGuid().ToString('N') + '.ps1')
[System.IO.File]::WriteAllText($tmp, $code)
try {
    . $tmp
    $o = [ordered]@{}
    $o['window'] = [GuiXaml]::Window()
    foreach ($s in 'pending', 'start', 'ok', 'warn', 'fail', 'skip') { $o['step-' + $s] = [GuiXaml]::StepRow($s) }
    foreach ($t in 'info', 'warn', 'bad', 'good') { $o['finding-' + $t] = [GuiXaml]::FindingCard($t) }
    $o['cause'] = [GuiXaml]::CauseCard()
    $o['fix'] = [GuiXaml]::FixRow()
    $o['names'] = [string[]][GuiXaml]::Names()
    [System.IO.File]::WriteAllText($Out, ($o | ConvertTo-Json -Depth 4))
}
finally { Remove-Item -Path $tmp -ErrorAction SilentlyContinue }
