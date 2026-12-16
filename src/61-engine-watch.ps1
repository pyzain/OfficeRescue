enum PulseState {
    Starting
    Active
    Busy
    Waiting
    Quiet
    Stalled
}

# One finding of the failure analysis. Strength: 1 = possible, 2 = likely, 3 = shown by evidence from this run.
class Cause {
    [string] $Id = ''
    [string] $Title = ''
    [string] $Detail = ''
    [string] $Fix = ''
    [int] $Strength = 1
    [bool] $NoRetry = $false
    [bool] $Restart = $false

    Cause([string]$id, [int]$strength, [string]$title, [string]$detail, [string]$fix) {
        $this.Id = $id
        $this.Strength = $strength
        $this.Title = $title
        $this.Detail = $detail
        $this.Fix = $fix
    }

    [string] StrengthText() {
        if ($this.Strength -ge 3) { return 'shown by evidence from this run' }
        if ($this.Strength -eq 2) { return 'likely' }
        return 'possible'
    }
}

class Evidence {
    [WatchEvent[]] $Events = @()
    [LockHolder[]] $Lockers = @()
    [SecurityProduct[]] $Security = @()
    [SetupIssue[]] $Issues = @()
    [string] $LogPath = ''
    [long] $FreeSystem = -1
    [long] $FreeWork = -1
    [bool] $CdnChecked = $false
    [bool] $CdnOk = $true
    [string] $CdnError = ''
    [bool] $ProcAlive = $false
    [bool] $PendingReboot = $false
    [double] $DiskMBps = -1
    [double] $IdleSeconds = 0
}

# Gathers what is knowable about a stuck or failed run and ranks the causes. Everything it reports is
# evidence read from this PC during the run (disk events since the start, the program that holds a file,
# the setup log, free space, reachability); nothing is guessed from a single symptom.
class FailureAnalyzer {
    [Ctx] $Ctx
    [RunWatch] $Watch
    [string[]] $Roots = @()
    [string] $OwnLogDir = ''
    [string] $WorkDir = ''
    [datetime] $Since
    hidden [object] $SecurityCache = $null
    hidden [double] $SpeedCache = -2

    FailureAnalyzer([Ctx]$ctx, [RunWatch]$watch) {
        $this.Ctx = $ctx
        $this.Watch = $watch
        $this.Since = $watch.Since
        $this.WorkDir = $ctx.WorkDir
    }

    hidden [long] FreeBytes([string]$path) {
        try {
            $root = [System.IO.Path]::GetPathRoot($path)
            if ([string]::IsNullOrEmpty($root)) { return [long]-1 }
            return [long]([System.IO.DriveInfo]::new($root)).AvailableFreeSpace
        }
        catch { return [long]-1 }
        return [long]-1   # not reached; keeps every code path returning
    }

    [Evidence] Gather([bool]$procAlive, [double]$idleSeconds) {
        $ev = [Evidence]::new()
        $ev.ProcAlive = $procAlive
        $ev.IdleSeconds = $idleSeconds
        try { $ev.Events = $this.Watch.Events() } catch { $this.Ctx.Log.Warn('evidence: events: ' + $_.Exception.Message) }
        try { $ev.Lockers = [LockFinder]::Find($this.Roots, 300) } catch { $this.Ctx.Log.Warn('evidence: lock search: ' + $_.Exception.Message) }
        try {
            if ($null -eq $this.SecurityCache) { $this.SecurityCache = [SecurityScan]::new($this.Ctx).Run() }
            $ev.Security = [SecurityProduct[]]$this.SecurityCache
        }
        catch { $this.Ctx.Log.Warn('evidence: security scan: ' + $_.Exception.Message) }
        $ev.FreeSystem = $this.FreeBytes([EnvUtil]::Get('SystemDrive') + '\')
        if ($this.WorkDir) { $ev.FreeWork = $this.FreeBytes($this.WorkDir) }
        $http = [NetUtil]::HttpProbe('https://officecdn.microsoft.com/', 8000)
        $ev.CdnChecked = $true
        $ev.CdnOk = [bool]$http.Answered
        $ev.CdnError = [string]$http.Error
        $ev.LogPath = [SetupLog]::Newest([SetupLog]::Dirs($this.OwnLogDir), $this.Since.AddMinutes(-2), $this.OwnLogDir)
        $ev.Issues = [SetupLog]::Issues($ev.LogPath, 6)
        $ev.PendingReboot = [RegUtil]::KeyExists('HKLM', '64', 'SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending') -or [RegUtil]::KeyExists('HKLM', '64', 'SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired')
        if ($idleSeconds -ge 120 -and $this.WorkDir) {
            if ($this.SpeedCache -lt -1) { $this.SpeedCache = [DiskSpeed]::Measure($this.WorkDir, 16) }
            $ev.DiskMBps = $this.SpeedCache
        }
        return $ev
    }

    static [bool] IsOfficeOwn([string]$app) {
        return [bool]($app -match '(?i)^(setup|OfficeClickToRun|OfficeC2RClient|IntegratedOffice|AppVShNotify|msiexec|TrustedInstaller|svchost|System|explorer|OfficeSvcMgr|Microsoft Office Click-to-Run|WINWORD|EXCEL|POWERPNT|OUTLOOK|ONENOTE)')
    }

    [Cause[]] Analyze([Evidence]$ev, [string]$phase, [bool]$stalled) {
        $list = [System.Collections.Generic.List[Cause]]::new()
        $sharing = $false
        foreach ($i in $ev.Issues) {
            if ($i.Code -match '0x80070020|\(32\)') { $sharing = $true }
        }

        $sysDisk = [DiskEvents]::SystemDisk()
        $workDisk = -1
        if ($this.WorkDir.Length -ge 2 -and $this.WorkDir[1] -eq [char]':') { $workDisk = [DiskEvents]::DiskOfDrive($this.WorkDir.Substring(0, 1)) }
        $disk = [System.Collections.Generic.List[WatchEvent]]::new()
        foreach ($w in $ev.Events) {
            if ($w.Kind -eq 'FileSystem') { $disk.Add($w); continue }
            if ($w.Kind -ne 'Disk') { continue }
            if ([DiskEvents]::Counts($w.Disk, $sysDisk) -or ($workDisk -ge 0 -and $w.Disk -eq $workDisk)) { $disk.Add($w) }
        }
        if ($disk.Count -gt 0) {
            $first = $disk[0].Line()
            $c = [Cause]::new('DISK.ERRORS', 3, 'Windows logged disk errors while this was running', ([string]$disk.Count + ' disk or file-system error event(s) appeared since the run started, for example: ' + $first + '. This points at the drive, its cable or its controller, not at the network or at Office.'), 'Back up your important files now. Run "chkdsk C: /scan" and check the drive health in the report (SMART). If the system drive is the faulty one, replace it; if only the work folder drive is faulty, choose another drive for the work folder.')
            $c.NoRetry = $true
            $list.Add($c)
        }
        $hw = @($ev.Events | Where-Object { $_.Kind -eq 'Hardware' })
        if ($hw.Count -gt 0) {
            $c = [Cause]::new('HARDWARE.WHEA', 3, 'Windows reported a hardware error while this was running', ([string]$hw.Count + ' hardware error event(s) since the run started, for example: ' + $hw[0].Line() + '. Memory, processor or the motherboard are involved.'), 'Run the Windows Memory Diagnostic, update the BIOS and chipset drivers, and check cooling. Repeated errors need a technician.')
            $c.NoRetry = $true
            $list.Add($c)
        }
        $crash = @($ev.Events | Where-Object { $_.Kind -eq 'Crash' })
        if ($crash.Count -gt 0) {
            $list.Add([Cause]::new('SETUP.CRASH', 2, 'A setup program crashed', ('Windows recorded a crash of the installer since the run started: ' + $crash[0].Line()), 'Restart Windows and run again. If it repeats, run the diagnosis and send the report.'))
        }

        foreach ($p in $ev.Security) {
            if ($p.Microsoft -or -not $p.Running) { continue }
            $held = $false
            foreach ($h in $ev.Lockers) {
                foreach ($pn in $p.Processes) { if ($h.App -like ($pn + '*')) { $held = $true } }
                foreach ($sv in $p.Services) { if ($h.Service -ieq $sv) { $held = $true } }
            }
            $strength = 2
            if ($held -or ($sharing -and ($p.SelfProtected -or $p.Unwanted))) { $strength = 3 }
            if ($p.Unwanted -or $p.SelfProtected) {
                $detail = $p.Name + ' is running'
                if (-not $p.Registered) { $detail = $detail + ' and Windows does not list it as an antivirus, so most tools cannot see it' }
                if ($p.SelfProtected) { $detail = $detail + '. It protects itself from being stopped, even by an administrator' }
                $detail = $detail + '.'
                if ($held) { $detail = $detail + ' It holds Office installer files open right now.' }
                elseif ($sharing) { $detail = $detail + ' The setup log reports a sharing violation (error 32), which is what this kind of program causes.' }
                if ($p.Note) { $detail = $detail + ' ' + $p.Note }
                $fix = 'Uninstall ' + $p.Name + ' with its own uninstaller or from Settings > Apps, restart Windows, then run OfficeRescue again. Stopping it from Task Manager does not work for self-protected software.'
                $c = [Cause]::new('SECURITY.BLOCK', $strength, ($p.Name + ' is blocking the installer'), $detail, $fix)
                $c.NoRetry = ($strength -ge 3)
                $list.Add($c)
            }
            elseif ($held -or $sharing) {
                $detail = $p.Name + ' is running and scans every file the installer writes.'
                if ($held) { $detail = $p.Name + ' holds Office installer files open right now.' }
                $c = [Cause]::new('SECURITY.SCAN', $strength, ($p.Name + ' may be in the way'), $detail, ('Pause real-time protection of ' + $p.Name + ' (or add the Office and work folders as exclusions), run again, then switch it back on. If it is managed by your employer, ask your IT team.'))
                $list.Add($c)
            }
        }

        $others = [System.Collections.Generic.List[string]]::new()
        foreach ($h in $ev.Lockers) {
            if ([FailureAnalyzer]::IsOfficeOwn($h.App)) { continue }
            $known = $false
            foreach ($p in $ev.Security) { foreach ($pn in $p.Processes) { if ($h.App -like ($pn + '*')) { $known = $true } } }
            if (-not $known) { $others.Add($h.Label()) }
        }
        if ($others.Count -gt 0) {
            $names = ($others.ToArray() | Select-Object -First 4) -join ', '
            $list.Add([Cause]::new('LOCK.HOLDER', 3, 'Another program holds Office files open', ('Windows Restart Manager shows these programs using files the installer needs: ' + $names + '.'), 'Close those programs (or end them in Task Manager), then run again. If they come back by themselves, restart Windows first.'))
        }

        $gb = [long]1073741824
        $lowSys = ($ev.FreeSystem -ge 0 -and $ev.FreeSystem -lt (2 * $gb))
        $lowWork = ($ev.FreeWork -ge 0 -and $ev.FreeWork -lt $gb)
        if ($lowSys -or $lowWork) {
            $what = 'The system drive has only ' + [Fmt]::Bytes([double]$ev.FreeSystem) + ' free.'
            if ($lowWork -and -not $lowSys) { $what = 'The work folder drive has only ' + [Fmt]::Bytes([double]$ev.FreeWork) + ' free.' }
            $c = [Cause]::new('SPACE.LOW', 3, 'The disk is almost full', ($what + ' Office needs several gigabytes for the download and the install.'), 'Free space (Settings > System > Storage > Temporary files), or choose a work folder on another drive, then run again.')
            $c.NoRetry = $true
            $list.Add($c)
        }

        if ($ev.CdnChecked -and -not $ev.CdnOk -and ($phase -eq 'download' -or $phase -eq 'install' -or $stalled)) {
            $e = $ev.CdnError
            if ([string]::IsNullOrEmpty($e)) { $e = 'no answer' }
            $list.Add([Cause]::new('NET.CDN', 3, 'Microsoft''s Office download servers are not reachable', ('A direct test of officecdn.microsoft.com failed (' + $e + '). The cause is on the network path: a VPN, a proxy, a firewall, DNS, or no connection.'), 'Disconnect any VPN, check the proxy settings, try another network (for example a phone hotspot), then run again.'))
        }

        if ($ev.DiskMBps -ge 0 -and $ev.DiskMBps -lt 5) {
            $list.Add([Cause]::new('DISK.SLOW', 2, 'The drive is extremely slow', ('A short write test ran at only ' + [string]$ev.DiskMBps + ' MB/s (a healthy drive does 50 MB/s or more). Office writes several gigabytes, so this alone can make setup look stuck.'), 'Close other programs that use the disk, check the drive health in the report, and consider an SSD. A drive this slow is often a failing drive.'))
        }

        if ($ev.PendingReboot) {
            $c = [Cause]::new('REBOOT.PENDING', 2, 'Windows is waiting for a restart', 'An earlier installation or update asked for a restart that did not happen yet, which can block new installs.', 'Restart Windows, then run OfficeRescue again.')
            $c.Restart = $true
            $list.Add($c)
        }

        $coded = $false
        foreach ($c in $list) { if ($c.Strength -ge 3) { $coded = $true } }
        foreach ($i in $ev.Issues) {
            $s = 2
            if ($coded) { $s = 1 }
            $c = [Cause]::new('LOG.ERROR', $s, ('Setup reported error ' + $i.Code), $i.Text, '')
            $list.Add($c)
        }

        if ($stalled -and $list.Count -eq 0) {
            $detail = 'Setup is running but nothing has changed on the disk, in its log or in its own activity'
            if (-not $ev.ProcAlive) { $detail = 'The setup program is no longer running and left no result' }
            $list.Add([Cause]::new('IDLE.UNKNOWN', 1, 'No cause could be proven', ($detail + ', and no disk error, lock, low space or network problem was found.'), 'Restart Windows and run again. If it repeats, run the diagnosis (it checks the drive and the installer state in depth) and send the report.'))
        }

        $sorted = @($list | Sort-Object -Property @{ Expression = { $_.Strength }; Descending = $true })
        $res = [System.Collections.Generic.List[Cause]]::new()
        foreach ($c in $sorted) { $res.Add($c) }
        return $res.ToArray()
    }

    static [void] Publish([Cause[]]$causes) {
        foreach ($c in $causes) {
            [EventBus]::Emit('cause', @{ id = $c.Id; strength = $c.Strength; title = $c.Title; detail = $c.Detail; fix = $c.Fix; noRetry = $c.NoRetry; restart = $c.Restart })
            $line = $c.Title + '  [' + $c.StrengthText() + ']'
            if ($c.Strength -ge 3) { [Ui]::Fail($line) } else { [Ui]::Warn($line) }
            if ($c.Detail) { [Ui]::Info('why: ' + $c.Detail) }
            if ($c.Fix) { [Ui]::Info('fix: ' + $c.Fix) }
        }
    }
}

class RunOutcome {
    [bool] $Started = $false
    [int] $ExitCode = -1
    [bool] $Stalled = $false
    [bool] $TimedOut = $false
    [bool] $Cancelled = $false
    [double] $Seconds = 0
    [string] $Error = ''
    [Cause[]] $Causes = @()
    [string] $LogPath = ''

    [bool] Ok() {
        $good = ($this.ExitCode -eq 0 -or $this.ExitCode -eq 3010)
        return ($this.Started -and (-not $this.Stalled) -and (-not $this.TimedOut) -and (-not $this.Cancelled) -and $good)
    }

    [bool] RebootNeeded() { return ($this.ExitCode -eq 3010) }

    [bool] NoRetry() {
        foreach ($c in $this.Causes) { if ($c.NoRetry -and $c.Strength -ge 3) { return $true } }
        return $false
    }

    [Cause] Top() {
        if ($this.Causes.Length -gt 0) { return $this.Causes[0] }
        return $null
    }

    [string] Describe() {
        $t = ''
        if (-not $this.Started) { $t = 'did not start: ' + $this.Error }
        elseif ($this.Cancelled) { $t = 'cancelled by you' }
        elseif ($this.Stalled) { $t = 'no sign of activity, stopped by the tool' }
        elseif ($this.TimedOut) { $t = 'time limit reached, stopped by the tool' }
        elseif ($this.ExitCode -eq 0) { $t = 'finished ok' }
        elseif ($this.ExitCode -eq 3010) { $t = 'finished ok, a restart is required' }
        else { $t = 'exit code ' + [string]$this.ExitCode + '. ' + [Hresult]::Describe([string]$this.ExitCode) }
        return $t
    }
}

class PulseSample {
    [datetime] $At = [datetime]::Now
    [long] $Bytes = 0
    [long] $Files = 0
    [long] $NewestTicks = 0
    [long] $LogBytes = 0
    [long] $LogTicks = 0
    [long] $IoBytes = 0
    [double] $CpuMs = 0
    [int] $Procs = 0
}

# Reads every sign of life of a running installer: the watched folders, the log files and the
# read/write/CPU counters of the setup processes.
class PulseSampler {
    [string[]] $WatchDirs
    [string] $OwnLogDir
    [string[]] $ProcNames
    [datetime] $Start
    [int] $Ticks = 0
    hidden [long] $HeavyBytes = 0
    hidden [long] $HeavyFiles = 0
    hidden [long] $HeavyNewest = 0
    hidden [string] $Filter = ''

    PulseSampler([string[]]$watchDirs, [string]$logDir, [string[]]$procNames) {
        $this.WatchDirs = $watchDirs
        $this.OwnLogDir = $logDir
        $this.ProcNames = $procNames
        $this.Start = [datetime]::Now
        $parts = [System.Collections.Generic.List[string]]::new()
        foreach ($n in $procNames) { $parts.Add("Name='" + $n.Replace("'", '') + ".exe'") }
        $this.Filter = ($parts.ToArray() -join ' OR ')
    }

    static [bool] IsOurProcess([string]$name, [string]$cmd, [string]$path) {
        if ($name -ine 'setup.exe') { return $true }
        if ($cmd -match '(?i)/(configure|download|packager|customize)') { return $true }
        if ($path -match '(?i)OfficeRescue|ClickToRun|Microsoft Office') { return $true }
        return $false
    }

    hidden [void] ScanFolders([PulseSample]$s) {
        if (($this.Ticks % 3) -eq 1 -or $this.Ticks -le 1) {
            $bytes = [long]0
            $files = [long]0
            $newest = [long]0
            foreach ($d in $this.WatchDirs) {
                if ([string]::IsNullOrEmpty($d)) { continue }
                $m = [FsUtil]::Measure($d, 30000, 2)
                $bytes += [long]$m.Bytes
                $files += [long]$m.Files
                if ([long]$m.NewestTicks -gt $newest) { $newest = [long]$m.NewestTicks }
            }
            $this.HeavyBytes = $bytes
            $this.HeavyFiles = $files
            $this.HeavyNewest = $newest
        }
        $s.Bytes = $this.HeavyBytes
        $s.Files = $this.HeavyFiles
        $s.NewestTicks = $this.HeavyNewest
    }

    hidden [void] ScanLogs([PulseSample]$s) {
        $cut = $this.Start.AddMinutes(-2).ToUniversalTime()
        foreach ($d in [SetupLog]::Dirs($this.OwnLogDir)) {
            if ([string]::IsNullOrEmpty($d) -or -not [System.IO.Directory]::Exists($d)) { continue }
            $n = 0
            try {
                foreach ($f in [System.IO.Directory]::EnumerateFiles($d, '*.log')) {
                    $n++
                    if ($n -gt 3000) { break }
                    try {
                        $fi = [System.IO.FileInfo]::new($f)
                        if ($fi.LastWriteTimeUtc -lt $cut) { continue }
                        if ($d -ne $this.OwnLogDir -and -not [SetupLog]::LooksLikeSetupLog($fi.Name)) { continue }
                        $s.LogBytes += $fi.Length
                        $tk = $fi.LastWriteTimeUtc.Ticks
                        if ($tk -gt $s.LogTicks) { $s.LogTicks = $tk }
                    }
                    catch { }
                }
            }
            catch { }
        }
    }

    hidden [void] ScanProcesses([PulseSample]$s) {
        if ($this.Filter.Length -eq 0) { return }
        foreach ($r in [CimUtil]::Query('Win32_Process', '', $this.Filter)) {
            if (-not [PulseSampler]::IsOurProcess([string]$r.Name, [string]$r.CommandLine, [string]$r.ExecutablePath)) { continue }
            $s.Procs++
            try {
                $s.IoBytes += [long]$r.ReadTransferCount + [long]$r.WriteTransferCount
                $s.CpuMs += ([double]$r.KernelModeTime + [double]$r.UserModeTime) / 10000.0
            }
            catch { }
        }
    }

    [PulseSample] Take() {
        $this.Ticks++
        $s = [PulseSample]::new()
        $this.ScanFolders($s)
        $this.ScanLogs($s)
        $this.ScanProcesses($s)
        return $s
    }
}

# Turns the stream of samples into one honest state: Active (data is moving), Busy (setup is working but
# not writing, for example checking files), Waiting (nothing new for under two minutes, normal between steps)
# and Quiet (no sign at all for longer than that, which starts the investigation).
class Pulse {
    [PulseSample] $Prev
    [datetime] $StartedAt = [datetime]::Now
    [datetime] $LastSign = [datetime]::Now
    [datetime] $LastData = [datetime]::Now
    [PulseState] $State = [PulseState]::Starting
    [double] $RateBps = 0
    [double] $IoBps = 0
    [string] $Why = 'starting'
    [int] $QuietSeconds = 120
    hidden [System.Collections.Generic.List[long]] $WinTicks = [System.Collections.Generic.List[long]]::new()
    hidden [System.Collections.Generic.List[long]] $WinBytes = [System.Collections.Generic.List[long]]::new()

    Pulse([int]$quietSeconds) { $this.QuietSeconds = $quietSeconds }

    [double] IdleSeconds([datetime]$now) { return [Math]::Max(0, ($now - $this.LastSign).TotalSeconds) }

    [PulseState] Update([PulseSample]$s) {
        $now = $s.At
        if ($null -eq $this.Prev) {
            $this.Prev = $s
            $this.LastSign = $now
            $this.LastData = $now
            $this.StartedAt = $now
            $this.WinTicks.Add($now.Ticks)
            $this.WinBytes.Add($s.Bytes)
            $this.State = [PulseState]::Starting
            return $this.State
        }
        $p = $this.Prev
        $dt = ($now - $p.At).TotalSeconds
        if ($dt -lt 0.2) { $dt = 0.2 }
        $dio = $s.IoBytes - $p.IoBytes
        if ($dio -lt 0) { $dio = 0 }
        $this.IoBps = $dio / $dt
        $data = (($s.Bytes -ne $p.Bytes) -or ($s.Files -ne $p.Files) -or ($s.NewestTicks -gt $p.NewestTicks))
        if ($data) {
            $this.LastData = $now
            $this.LastSign = $now
            $this.Why = 'files are being written'
        }
        elseif ($dio -ge 65536) {
            $this.LastSign = $now
            $this.Why = 'setup is reading and checking files'
        }
        elseif (($s.CpuMs - $p.CpuMs) -ge 100) {
            $this.LastSign = $now
            $this.Why = 'setup is working (processor time)'
        }
        elseif (($s.LogBytes -ne $p.LogBytes) -or ($s.LogTicks -gt $p.LogTicks)) {
            $this.LastSign = $now
            $this.Why = 'setup is writing its log'
        }
        elseif ($s.Procs -ne $p.Procs) {
            $this.LastSign = $now
            $this.Why = 'a setup process started or ended'
        }

        $this.WinTicks.Add($now.Ticks)
        $this.WinBytes.Add($s.Bytes)
        while ($this.WinTicks.Count -gt 2 -and (($now.Ticks - $this.WinTicks[0]) -gt 200000000)) {
            $this.WinTicks.RemoveAt(0)
            $this.WinBytes.RemoveAt(0)
        }
        $span = ($now.Ticks - $this.WinTicks[0]) / 10000000.0
        if ($span -ge 3) {
            $d = $s.Bytes - $this.WinBytes[0]
            if ($d -lt 0) { $d = 0 }
            $this.RateBps = $d / $span
        }
        else { $this.RateBps = 0 }

        $sinceStart = ($now - $this.StartedAt).TotalSeconds
        $sinceData = ($now - $this.LastData).TotalSeconds
        $idle = $this.IdleSeconds($now)
        if ($idle -gt $this.QuietSeconds) { $this.State = [PulseState]::Quiet }
        elseif ($sinceStart -lt 12) { $this.State = [PulseState]::Starting }
        elseif ($sinceData -le 30) { $this.State = [PulseState]::Active }
        elseif ($idle -le 30) { $this.State = [PulseState]::Busy }
        else { $this.State = [PulseState]::Waiting }
        $this.Prev = $s
        return $this.State
    }

    static [string] Label([PulseState]$st) {
        if ($st -eq [PulseState]::Active) { return 'working: data is moving' }
        if ($st -eq [PulseState]::Busy) { return 'working: checking files' }
        if ($st -eq [PulseState]::Waiting) { return 'waiting: nothing new for a moment' }
        if ($st -eq [PulseState]::Quiet) { return 'quiet: no activity' }
        if ($st -eq [PulseState]::Stalled) { return 'stuck' }
        return 'starting'
    }
}

# Runs a long installer and keeps the person informed: a live state, the evidence behind it, and,
# when nothing moves, a diagnosis that names the cause.
class Monitor {
    static [void] Stop([Ctx]$ctx, [object]$proc) {
        try { [NativeProc]::KillTree([int]$proc.Id) } catch { }
        [ProcUtil]::Kill([ProcUtil]::ServiceNames())
        $ctx.Log.Warn('stopped the installer processes (stall, cancel or time limit)')
    }

    static [string] Phase([string]$label) {
        $l = $label.ToLower()
        if ($l -match 'download') { return 'download' }
        if ($l -match 'remov|scrub') { return 'clean' }
        return 'install'
    }

    static [void] Report([Ctx]$ctx, [string]$label, [Pulse]$pulse, [PulseSample]$s, [System.Diagnostics.Stopwatch]$sw) {
        $now = $s.At
        $idle = $pulse.IdleSeconds($now)
        [EventBus]::Emit('pulse', @{
                label = $label
                state = [string]$pulse.State
                text = [Pulse]::Label($pulse.State)
                why = $pulse.Why
                elapsed = [Math]::Round($sw.Elapsed.TotalSeconds, 0)
                bytes = $s.Bytes
                files = $s.Files
                rate = [Math]::Round($pulse.RateBps, 0)
                io = [Math]::Round($pulse.IoBps, 0)
                idle = [Math]::Round($idle, 0)
                procs = $s.Procs
            })
        $line = $label + ': ' + [Fmt]::Dur($sw.Elapsed.TotalSeconds) + ' | ' + [Pulse]::Label($pulse.State)
        if ($s.Bytes -gt 0) { $line = $line + ' | ' + [Fmt]::Bytes([double]$s.Bytes) }
        if ($pulse.RateBps -ge 1024) { $line = $line + ' (' + [Fmt]::Bytes($pulse.RateBps) + '/s)' }
        $line = $line + ' | last sign ' + [Fmt]::Dur($idle) + ' ago'
        [Ui]::Progress($line)
    }

    static [RunOutcome] Run([Ctx]$ctx, [string]$exe, [string[]]$argv, [string]$label, [string[]]$watchDirs, [string]$logDir, [string[]]$procNames, [int]$maxMinutes) {
        $o = [RunOutcome]::new()
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $p = $null
        $phase = [Monitor]::Phase($label)
        try {
            $ctx.Log.Info('run: ' + $exe + ' ' + [NativeProc]::JoinArgs($argv))
            $psi = New-Object System.Diagnostics.ProcessStartInfo
            $psi.FileName = $exe
            $psi.Arguments = [NativeProc]::JoinArgs($argv)
            $psi.UseShellExecute = $false
            $psi.WorkingDirectory = [System.IO.Path]::GetDirectoryName($exe)
            $p = [System.Diagnostics.Process]::Start($psi)
            $o.Started = $true

            $quiet = [Math]::Max(60, [Math]::Min(180, [int](($ctx.StallMinutes * 60) / 3)))
            $sampler = [PulseSampler]::new($watchDirs, $logDir, $procNames)
            $pulse = [Pulse]::new($quiet)
            $watch = [RunWatch]::new($ctx)
            $analyzer = [FailureAnalyzer]::new($ctx, $watch)
            $analyzer.Roots = $watchDirs
            $analyzer.OwnLogDir = $logDir
            $nextProbe = [datetime]::MaxValue
            $finished = $false
            $last = $null
            while (-not $finished) {
                if ($p.WaitForExit(2000)) { $finished = $true; continue }
                if ($ctx.Cancelled()) { $o.Cancelled = $true; break }
                $s = $sampler.Take()
                $state = $pulse.Update($s)
                $last = $s
                [Monitor]::Report($ctx, $label, $pulse, $s, $sw)
                $idle = $pulse.IdleSeconds($s.At)

                if ($state -eq [PulseState]::Quiet -and [datetime]::Now -ge $nextProbe) {
                    [Ui]::EndProgress()
                    $ev = $analyzer.Gather($true, $idle)
                    $o.Causes = $analyzer.Analyze($ev, $phase, $false)
                    $o.LogPath = $ev.LogPath
                    [FailureAnalyzer]::Publish($o.Causes)
                    $nextProbe = [datetime]::Now.AddSeconds(90)
                }
                elseif ($state -eq [PulseState]::Quiet -and $nextProbe -eq [datetime]::MaxValue) {
                    $nextProbe = [datetime]::Now
                }
                elseif ($state -ne [PulseState]::Quiet) { $nextProbe = [datetime]::MaxValue }

                if ($idle -ge ($ctx.StallMinutes * 60)) {
                    [Ui]::EndProgress()
                    $wait = $false
                    if ($ctx.Interactive -and (-not $ctx.Yes) -and (-not $ctx.Silent) -and (-not [EventBus]::Enabled)) {
                        $wait = [Ui]::Confirm(('No sign of activity for ' + [string][int]($idle / 60) + ' minutes. Keep waiting?'), $false, $true)
                    }
                    if ($wait) { $pulse.LastSign = [datetime]::Now }
                    else {
                        $o.Stalled = $true
                        $pulse.State = [PulseState]::Stalled
                        break
                    }
                }
                if ($sw.Elapsed.TotalMinutes -ge $maxMinutes) { $o.TimedOut = $true; break }
            }
            [Ui]::EndProgress()
            if ($finished) { $o.ExitCode = $p.ExitCode }
            else {
                if ($o.Stalled -or $o.TimedOut) {
                    $idleNow = 0
                    if ($null -ne $last) { $idleNow = $pulse.IdleSeconds($last.At) }
                    $ev2 = $analyzer.Gather((-not $p.HasExited), $idleNow)
                    $o.Causes = $analyzer.Analyze($ev2, $phase, $true)
                    $o.LogPath = $ev2.LogPath
                    [FailureAnalyzer]::Publish($o.Causes)
                }
                [Monitor]::Stop($ctx, $p)
            }
        }
        catch { $o.Error = $_.Exception.Message; $ctx.Log.Error('monitor failed: ' + $o.Error) }
        finally {
            if ($null -ne $p) { $p.Dispose() }
            $sw.Stop()
            $o.Seconds = [Math]::Round($sw.Elapsed.TotalSeconds, 1)
        }
        $ctx.Log.Info($label + ' -> ' + $o.Describe() + ' after ' + [Fmt]::Dur($o.Seconds))
        return $o
    }
}
