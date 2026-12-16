class BugCheckInfo {
    static [string] Describe([string]$hex) {
        switch ($hex.ToUpper()) {
            '0X0000000A' { return 'IRQL_NOT_LESS_OR_EQUAL: a driver or faulty RAM' }
            '0X0000001A' { return 'MEMORY_MANAGEMENT: faulty RAM or a driver' }
            '0X0000001E' { return 'KMODE_EXCEPTION_NOT_HANDLED: a driver' }
            '0X0000003B' { return 'SYSTEM_SERVICE_EXCEPTION: a driver' }
            '0X00000050' { return 'PAGE_FAULT_IN_NONPAGED_AREA: faulty RAM or a driver' }
            '0X0000007A' { return 'KERNEL_DATA_INPAGE_ERROR: disk, cable, storage controller or RAM' }
            '0X0000007B' { return 'INACCESSIBLE_BOOT_DEVICE: storage driver or failing disk' }
            '0X0000007E' { return 'SYSTEM_THREAD_EXCEPTION_NOT_HANDLED: a driver' }
            '0X0000009F' { return 'DRIVER_POWER_STATE_FAILURE: a driver or power management' }
            '0X000000C2' { return 'BAD_POOL_CALLER: a driver' }
            '0X000000D1' { return 'DRIVER_IRQL_NOT_LESS_OR_EQUAL: a driver' }
            '0X000000F4' { return 'CRITICAL_OBJECT_TERMINATION: a critical process died, often the disk' }
            '0X00000124' { return 'WHEA_UNCORRECTABLE_ERROR: hardware fault (CPU, RAM, board) or overheating' }
            '0X00000133' { return 'DPC_WATCHDOG_VIOLATION: a driver or SSD firmware' }
            '0X00000139' { return 'KERNEL_SECURITY_CHECK_FAILURE: a driver or faulty RAM' }
            '0X00000154' { return 'UNEXPECTED_STORE_EXCEPTION: the storage stack failed (SSD or disk driver, or a failing drive)' }
            '0X000000EF' { return 'CRITICAL_PROCESS_DIED: a critical Windows process ended, often because of the disk or a driver' }
        }
        return ''
    }
}

class OfficeLogCheck : DiagCheck {
    OfficeLogCheck([Ctx]$ctx) {
        $this.Ctx = $ctx; $this.Name = 'officelogs'; $this.Title = 'Recent Office setup logs (error codes and error lines only)'; $this.Category = 'Office'
    }

    hidden [object[]] FindLogs() {
        $dirs = [System.Collections.Generic.List[string]]::new()
        foreach ($d in @([EnvUtil]::Get('TEMP'), [EnvUtil]::Join([EnvUtil]::Get('SystemRoot'), 'Temp'))) {
            if ($d -and [System.IO.Directory]::Exists($d) -and -not $dirs.Contains($d)) { $dirs.Add($d) }
        }
        $comp = [EnvUtil]::Get('COMPUTERNAME')
        $patterns = [System.Collections.Generic.List[string]]::new()
        if ($comp) { $patterns.Add($comp + '-*.log') }
        foreach ($p in @('SetupExe*.log', 'OfficeSetup*.log', 'Microsoft Office*Setup*.txt')) { $patterns.Add($p) }
        $cutoff = [datetime]::Now.AddDays(-60)
        $found = [System.Collections.Generic.List[object]]::new()
        foreach ($d in $dirs) {
            foreach ($p in $patterns) {
                try {
                    foreach ($f in [System.IO.Directory]::EnumerateFiles($d, $p)) {
                        $fi = [System.IO.FileInfo]::new($f)
                        if ($fi.LastWriteTime -ge $cutoff -and $fi.Length -gt 0) { $found.Add($fi) }
                    }
                }
                catch { }
            }
        }
        $sorted = @($found | Sort-Object -Property LastWriteTime -Descending)
        return $sorted
    }

    hidden [void] Count([hashtable]$counts, [string]$key) {
        if ($counts.ContainsKey($key)) { $counts[$key] = [int]$counts[$key] + 1 } else { $counts[$key] = 1 }
    }

    [void] Run() {
        $files = $this.FindLogs()
        $this.Fact('Recent Office setup logs found (last 60 days)', $files.Count)
        if ($files.Count -eq 0) { return }
        $counts = @{}
        $shown = 0
        foreach ($fi in $files) {
            if ($shown -ge 3) { break }
            $lines = [FsUtil]::Tail($fi.FullName, 800, 600000)
            $relevant = $false
            foreach ($l in $lines) { if ($l -match '(?i)office|click-?to-?run|c2r|setup') { $relevant = $true; break } }
            if (-not $relevant) { continue }
            $shown++
            $errLines = [System.Collections.Generic.List[string]]::new()
            foreach ($l in $lines) {
                foreach ($m in [regex]::Matches($l, '0x[0-9A-Fa-f]{8}')) {
                    $this.Count($counts, ('0x' + ([Convert]::ToUInt32($m.Value.Substring(2), 16)).ToString('X8')))
                }
                foreach ($m in [regex]::Matches($l, '\b[1-9]\d{4}-\d{1,2}\b')) { $this.Count($counts, $m.Value) }
                if ($l -match '(?i)\b(error|exception|failed|failure)\b|0x[0-9A-Fa-f]{8}|\b[1-9]\d{4}-\d{1,2}\b') { $errLines.Add($l) }
            }
            $keep = [System.Collections.Generic.List[string]]::new()
            $from = [Math]::Max(0, $errLines.Count - 10)
            for ($i = $from; $i -lt $errLines.Count; $i++) { $keep.Add($errLines[$i]) }
            $name = 'Setup log ' + [string]$shown + ' (modified ' + $fi.LastWriteTime.ToString('yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture) + ')'
            if ($keep.Count -gt 0) { $this.Ctx.Report.AddExcerpt($name, $keep.ToArray()) }
        }
        $this.Fact('Logs analysed', $shown)
        if ($counts.Count -eq 0) { return }

        $rows = [System.Collections.Generic.List[string]]::new()
        $ordered = @($counts.GetEnumerator() | Sort-Object -Property Value -Descending)
        $noted = 0
        foreach ($e in $ordered) {
            $code = [string]$e.Key
            $n = [int]$e.Value
            $desc = [Hresult]::Describe($code)
            if ($desc -match 'not in the local table') { $desc = '' }
            $row = $code + ' x' + [string]$n
            if ($desc) { $row = $row + '  ' + $desc }
            $rows.Add($row)
            if ($noted -ge 6) { continue }
            if ($code -match '^0x[0-9A-Fa-f]{8}$' -and $code -ne '0x80004005' -and $desc) {
                $noted++
                $this.Note(('LOG.HR.' + $code.Substring(2)), [Severity]::Warn, ('Setup log contains ' + $code + ' (' + [string]$n + ' times)'), $desc, '')
            }
            elseif ($code -match '^\d{5}-\d{1,2}$') {
                $noted++
                $this.Note(('LOG.C2R.' + $code), [Severity]::Info, ('Setup log contains Office error ' + $code), [Hresult]::Describe($code), '')
            }
        }
        $this.Text('Error codes seen in setup logs (most frequent first)', $rows.ToArray())
    }
}

class EventCheck : DiagCheck {
    EventCheck([Ctx]$ctx) {
        $this.Ctx = $ctx; $this.Name = 'events'; $this.Title = 'Crash, power, disk and installer events (counts only)'; $this.Category = 'Events'
    }

    hidden [object[]] Fetch([string]$log, [string[]]$providers, [int[]]$ids, [int[]]$levels, [datetime]$since) {
        $out = @()
        try {
            $f = @{ LogName = $log; StartTime = $since }
            if ($providers.Length -gt 0) { $f['ProviderName'] = $providers }
            if ($ids.Length -gt 0) { $f['Id'] = $ids }
            if ($levels.Length -gt 0) { $f['Level'] = $levels }
            $out = @(Get-WinEvent -FilterHashtable $f -MaxEvents 400 -ErrorAction SilentlyContinue)
        }
        catch { $out = @() }
        return $out
    }

    hidden [string] Latest([object[]]$events) {
        $max = [datetime]::MinValue
        foreach ($e in $events) { if ($e.TimeCreated -gt $max) { $max = $e.TimeCreated } }
        if ($max -eq [datetime]::MinValue) { return 'n/a' }
        return $max.ToString('yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture)
    }

    hidden [object[]] MessageMatch([object[]]$events, [string]$pattern) {
        $hits = [System.Collections.Generic.List[object]]::new()
        foreach ($e in $events) {
            $msg = ''
            try { $msg = [string]$e.Message } catch { $msg = '' }
            if ($msg -match $pattern) { $hits.Add($e) }
        }
        return $hits.ToArray()
    }

    hidden [string] Summ([object[]]$events) {
        return ([string]$events.Count + ' (latest ' + $this.Latest($events) + ')')
    }

    # Disk events split by disk: @{ <disk number> = @{ Errors; Retries } }. Event 153 is a read or write that
    # Windows had to retry (and that then worked); 7, 11, 15 and 51 are real errors. -1 collects the unknown.
    static [hashtable] TallyDisks([int[]]$ids, [int[]]$disks) {
        $t = @{}
        for ($i = 0; $i -lt $ids.Length; $i++) {
            $d = -1
            if ($i -lt $disks.Length) { $d = [int]$disks[$i] }
            if (-not $t.ContainsKey($d)) { $t[$d] = @{ Errors = 0; Retries = 0 } }
            if ([int]$ids[$i] -eq 153) { $t[$d].Retries = [int]$t[$d].Retries + 1 }
            else { $t[$d].Errors = [int]$t[$d].Errors + 1 }
        }
        return $t
    }

    # "Disk 1 (USB, SanDisk Ultra)" from the physical disks Windows lists now.
    hidden [hashtable] DiskLabels() {
        $labels = @{}
        foreach ($d in [CimUtil]::Query('MSFT_PhysicalDisk', 'root\Microsoft\Windows\Storage')) {
            $bus = ''
            switch ([int]$d.BusType) {
                7 { $bus = 'USB' }
                12 { $bus = 'SD card' }
                13 { $bus = 'memory card' }
                17 { $bus = 'NVMe' }
                11 { $bus = 'SATA' }
            }
            $name = ([string]$d.FriendlyName).Trim()
            if ($bus.Length -gt 0) { $name = $bus + ', ' + $name }
            $labels[[int]$d.DeviceId] = $name
        }
        return $labels
    }

    hidden [void] DiskFindings([object[]]$disk) {
        $ids = [System.Collections.Generic.List[int]]::new()
        $nums = [System.Collections.Generic.List[int]]::new()
        foreach ($e in $disk) {
            $ids.Add([int]$e.Id)
            $nums.Add([DiskEvents]::DiskOf([DiskEvents]::DataOf($e), [string]$e.Message))
        }
        $tally = [EventCheck]::TallyDisks($ids.ToArray(), $nums.ToArray())
        $sys = [DiskEvents]::SystemDisk()
        $labels = $this.DiskLabels()
        $sysErrors = 0
        $sysRetries = 0
        $otherCount = 0
        $other = [System.Collections.Generic.List[string]]::new()
        $parts = [System.Collections.Generic.List[string]]::new()
        foreach ($k in @($tally.Keys | Sort-Object)) {
            $n = [int]$k
            $label = 'unknown disk'
            if ($n -ge 0) {
                $label = 'Disk ' + [string]$n
                if ($labels.ContainsKey($n)) { $label = $label + ' (' + [string]$labels[$n] + ')' } else { $label = $label + ' (not connected now)' }
                if ($n -eq $sys) { $label = $label + ' [Windows]' }
            }
            $parts.Add($label + ': ' + [string]$tally[$k].Errors + ' error(s), ' + [string]$tally[$k].Retries + ' retry(ies)')
            if ([DiskEvents]::Counts($n, $sys)) {
                $sysErrors += [int]$tally[$k].Errors
                $sysRetries += [int]$tally[$k].Retries
            }
            else {
                $otherCount += ([int]$tally[$k].Errors + [int]$tally[$k].Retries)
                $other.Add($label)
            }
        }
        if ($parts.Count -gt 0) { $this.Text('disk events by disk', $parts.ToArray()) }
        if ($sysErrors -gt 0) {
            $this.Note('EVT.DISKIO', [Severity]::Fail, ([string]$sysErrors + ' disk error event(s) on the drive Windows is on'), 'Windows had trouble reading or writing that drive (bad blocks, controller timeouts, paging errors). Freezes and installers that hang near the start are typical.', 'Back up your important files, then let OfficeRescue check the drive for errors. If errors keep coming, the drive (or its cable) needs replacing.')
        }
        elseif ($sysRetries -ge 10) {
            $this.Note('EVT.DISKRETRY', [Severity]::Warn, ('Windows had to retry ' + [string]$sysRetries + ' reads or writes on the drive Windows is on'), 'Each retry worked, so nothing was lost. Many retries come from a drive or cable that is starting to fail, or from power saving on some fast (NVMe) drives. Look at the drive health in the facts below: "Healthy" makes a failing drive less likely.', 'Back up your important files. If the number keeps growing from one report to the next, check the drive for errors and with its maker''s tool.')
        }
        elseif ($sysRetries -gt 0) {
            $this.Note('EVT.DISKRETRY', [Severity]::Info, ('Windows retried ' + [string]$sysRetries + ' read(s) or write(s) on the drive Windows is on'), 'A few retries that then worked are normal now and then.', '')
        }
        if ($otherCount -gt 0) {
            $this.Note('EVT.DISKIO.OTHER', [Severity]::Info, ([string]$otherCount + ' disk event(s) on another drive: ' + ($other.ToArray() -join ', ')), 'They are about a USB stick, a memory card or a second drive, not the drive Windows and Office are on, so they do not affect Office. A stick pulled out without "Eject" causes these.', '')
        }
    }

    [void] Run() {
        $days = 30
        if ($this.Ctx.Deep) { $days = 90 }
        $since = [datetime]::Now.AddDays(-$days)
        $this.Fact('Window analysed (days)', $days)
        $bad = 0

        $kp = $this.Fetch('System', @('Microsoft-Windows-Kernel-Power'), @(41), @(), $since)
        $dirty = $this.Fetch('System', @('EventLog'), @(6008), @(), $since)
        $bug = $this.Fetch('System', @('Microsoft-Windows-WER-SystemErrorReporting'), @(1001), @(), $since)
        $whea = $this.Fetch('System', @('Microsoft-Windows-WHEA-Logger'), @(), @(), $since)
        $disk = $this.Fetch('System', @('disk'), @(7, 11, 15, 51, 153), @(), $since)
        $ntfs = $this.Fetch('System', @('Ntfs'), @(), @(1, 2), $since)
        $msi = $this.Fetch('Application', @('MsiInstaller'), @(), @(1, 2), $since)
        $crash = $this.Fetch('Application', @('Application Error', 'Application Hang'), @(1000, 1002), @(), $since)
        $scm = $this.Fetch('System', @('Service Control Manager'), @(7000, 7009, 7011, 7023, 7024, 7031, 7034), @(), $since)
        $officeCrash = $this.MessageMatch($crash, '(?i)excel\.exe|winword\.exe|powerpnt\.exe|officeclicktorun|officec2rclient|integrator\.exe|\bsetup\.exe')
        $c2rScm = $this.MessageMatch($scm, '(?i)click-?to-?run')

        $this.Fact('Kernel-Power 41 - restarted without clean shutdown', $this.Summ($kp))
        $this.Fact('EventLog 6008 - unexpected shutdown', $this.Summ($dirty))
        $this.Fact('BugCheck 1001 - blue screens', $this.Summ($bug))
        $this.Fact('WHEA-Logger - hardware error reports', $this.Summ($whea))
        $this.Fact('disk 7/11/15/51/153 - disk I/O errors and retries', $this.Summ($disk))
        $this.Fact('Ntfs critical/error events', $this.Summ($ntfs))
        $this.Fact('MsiInstaller error events', $this.Summ($msi))
        $this.Fact('Office/setup application crashes and hangs', $this.Summ($officeCrash))
        $this.Fact('Click-to-Run service control events', $this.Summ($c2rScm))

        if ($kp.Count -gt 0 -or $dirty.Count -gt 0) {
            $bad++
            $n = [Math]::Max($kp.Count, $dirty.Count)
            $sev = [Severity]::Warn
            if ($n -ge 3) { $sev = [Severity]::Fail }
            $both = [System.Collections.Generic.List[object]]::new()
            foreach ($e in $kp) { $both.Add($e) }
            foreach ($e in $dirty) { $both.Add($e) }
            $this.Note('EVT.KERNELPOWER', $sev, ([string]$n + ' unexpected restart(s) in the last ' + [string]$days + ' days'), ('Windows restarted without a clean shutdown (power loss, hard reset, overheating, a crash or a hardware fault). One such restart is logged twice (Kernel-Power 41 and EventLog 6008), so it is counted once. Latest: ' + $this.Latest($both.ToArray())), 'If this happens during installs, look at power and hardware first: battery and charger, RAM, SSD health, cooling.')
        }
        if ($bug.Count -gt 0) {
            $bad++
            $codes = @{}
            foreach ($e in $bug) {
                $msg = ''
                try { $msg = [string]$e.Message } catch { $msg = '' }
                $m = [regex]::Match($msg, '(?i)0x[0-9a-f]{1,8}')
                if ($m.Success) {
                    $hex = '0x' + ([Convert]::ToUInt32($m.Value.Substring(2), 16)).ToString('X8')
                    if ($codes.ContainsKey($hex)) { $codes[$hex] = [int]$codes[$hex] + 1 } else { $codes[$hex] = 1 }
                }
            }
            $rows = [System.Collections.Generic.List[string]]::new()
            foreach ($k in $codes.Keys) {
                $d = [BugCheckInfo]::Describe([string]$k)
                $row = [string]$k + ' x' + [string]$codes[$k]
                if ($d) { $row = $row + '  ' + $d }
                $rows.Add($row)
            }
            $this.Text('Blue-screen codes', $rows.ToArray())
            $this.Note('EVT.BUGCHECK', [Severity]::Fail, ([string]$bug.Count + ' blue screen(s) in the last ' + [string]$days + ' days'), ('Codes: ' + ($rows.ToArray() -join '; ')), 'A crashing PC makes any big install unreliable. Fix the cause (see the codes: RAM, disk or driver) before installing.')
        }
        if ($whea.Count -gt 0) {
            $bad++
            $fatal = 0
            foreach ($e in $whea) { if ([int]$e.Level -le 2) { $fatal++ } }
            $sev = [Severity]::Warn
            if ($fatal -gt 0) { $sev = [Severity]::Fail }
            $this.Note('EVT.WHEA', $sev, ([string]$whea.Count + ' hardware error report(s) (WHEA), ' + [string]$fatal + ' fatal'), 'The CPU, memory or PCIe bus reported errors to Windows. Corrected ones are warnings, fatal ones cause restarts.', 'Hardware problem: test RAM (Windows Memory Diagnostic), check cooling and drivers; software cannot fix it.')
        }
        if ($disk.Count -gt 0) {
            $bad++
            $this.DiskFindings($disk)
        }
        if ($ntfs.Count -gt 0) {
            $bad++
            $this.Note('EVT.NTFS', [Severity]::Warn, ([string]$ntfs.Count + ' NTFS error event(s)'), 'The file system reported problems.', 'Run chkdsk /f on the system drive (it runs at next boot).')
        }
        if ($msi.Count -gt 0) {
            $this.Note('EVT.MSI', [Severity]::Info, ([string]$msi.Count + ' Windows Installer error event(s)'), 'Failed MSI transactions, including Office components. Latest: ' + $this.Latest($msi), '')
        }
        if ($officeCrash.Count -gt 0) {
            $this.Note('EVT.OFFICECRASH', [Severity]::Info, ([string]$officeCrash.Count + ' crash/hang event(s) involving Office or setup programs'), 'Latest: ' + $this.Latest($officeCrash), '')
        }
        if ($c2rScm.Count -gt 0) {
            $this.Note('EVT.C2RSVC', [Severity]::Warn, ([string]$c2rScm.Count + ' Click-to-Run service failure event(s)'), 'The service failed to start or terminated unexpectedly. Latest: ' + $this.Latest($c2rScm), 'Run -Mode Clean to remove the damaged service registration.')
        }
        if ($bad -eq 0) { $this.Pass('EVT.OK', ('No crash, power-loss or disk-error events in the last ' + [string]$days + ' days')) }
    }
}

class IntegrityCheck : DiagCheck {
    IntegrityCheck([Ctx]$ctx) {
        $this.Ctx = $ctx; $this.Name = 'integrity'; $this.Title = 'WMI repository and Windows component store health (read-only)'; $this.Category = 'Integrity'; $this.RequiresAdmin = $true
    }

    [void] Run() {
        $wm = [NativeProc]::Run([NativeProc]::Sys32('wbem\winmgmt.exe'), @('/verifyrepository'), 120)
        $wt = [Fmt]::Trunc($wm.Combined(), 160)
        $this.Fact('WMI repository check', $wt)
        if ($wm.TimedOut) { $this.Fact('WMI repository check', 'timed out') }
        elseif ($wt -match '(?i)inconsistent|not consistent') {
            $this.Note('INT.WMI', [Severity]::Fail, 'The WMI repository is inconsistent', 'Hardware, service and software queries (and Office detection) become unreliable.', 'From an elevated prompt: winmgmt /salvagerepository, then restart.')
        }
        elseif ($wt -match '(?i)consistent') { $this.Pass('INT.WMI.OK', 'WMI repository is consistent') }

        $dism = [NativeProc]::Run([NativeProc]::Sys32('dism.exe'), @('/Online', '/Cleanup-Image', '/CheckHealth'), 300)
        $dt = $dism.Combined()
        $this.Fact('DISM /CheckHealth exit code', $dism.ExitCode)
        if ($dism.TimedOut) { $this.Fact('DISM /CheckHealth', 'timed out') }
        elseif ($dt -match '(?i)no component store corruption detected') { $this.Pass('INT.DISM.OK', 'Windows component store reports no corruption') }
        elseif ($dt -match '(?i)repairable|corruption was detected') {
            $this.Note('INT.DISM', [Severity]::Fail, 'The Windows component store is damaged (repairable)', 'Windows servicing, and with it Windows Installer based setups, can fail.', 'Run: DISM /Online /Cleanup-Image /RestoreHealth, then sfc /scannow, then restart.')
        }
        elseif ($dism.ExitCode -ne 0) {
            $this.Note('INT.DISM', [Severity]::Info, ('DISM /CheckHealth returned exit code ' + [string]$dism.ExitCode), [Fmt]::Trunc($dt, 160), '')
        }

        if ($this.Ctx.Deep) {
            $sfc = [NativeProc]::Run([NativeProc]::Sys32('sfc.exe'), @('/verifyonly'), 1800)
            $st = $sfc.Combined().Replace([string][char]0, '')
            $this.Fact('sfc /verifyonly exit code', $sfc.ExitCode)
            if ($sfc.TimedOut) { $this.Fact('sfc /verifyonly', 'timed out after 30 minutes') }
            elseif ($st -match '(?i)did not find any integrity violations') { $this.Pass('INT.SFC.OK', 'System File Checker found no integrity violations') }
            elseif ($st -match '(?i)found integrity violations') {
                $this.Note('INT.SFC', [Severity]::Fail, 'System File Checker found damaged system files', 'Damaged system files can break installers.', 'Run: sfc /scannow (after DISM /RestoreHealth), then restart.')
            }
        }
        else { $this.Fact('sfc /verifyonly', 'skipped (add -Deep; it can take 10+ minutes on a slow PC)') }
    }
}
