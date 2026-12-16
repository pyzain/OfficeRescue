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
