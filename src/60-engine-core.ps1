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
