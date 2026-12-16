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
