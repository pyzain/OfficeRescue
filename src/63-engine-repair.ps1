# Repairs: the follow-up work a report used to only describe ("run DISM", "turn the service back on"),
# done with Windows' own tools. Nothing here runs unless the person picked it (or, for the few quick and
# harmless ones, started "Fix Office for me", which says so before it starts).

class RepairInfo {
    [string] $Id = ''
    [string] $Title = ''
    [string] $What = ''
    [string] $Time = ''
    [int] $Minutes = 1
    [bool] $Restart = $false
    [bool] $Internet = $false
    # quick and harmless: "Fix Office for me" may do it on its way without asking again
    [bool] $Quick = $false
    [bool] $Ticked = $true
    [string] $Caution = ''
    # never on a work or school PC: the setting usually comes from the organisation
    [bool] $NotOnManaged = $false
    # finding ids that ask for this repair
    [string[]] $For = @()
    # filled when it is offered: the problems it answers, in words
    [string] $Reason = ''

    RepairInfo([string]$id, [string]$title, [string]$what, [string]$time, [int]$minutes) {
        $this.Id = $id
        $this.Title = $title
        $this.What = $what
        $this.Time = $time
        $this.Minutes = $minutes
    }

    [RepairInfo] Copy() {
        $c = [RepairInfo]::new($this.Id, $this.Title, $this.What, $this.Time, $this.Minutes)
        $c.Restart = $this.Restart
        $c.Internet = $this.Internet
        $c.Quick = $this.Quick
        $c.Ticked = $this.Ticked
        $c.Caution = $this.Caution
        $c.NotOnManaged = $this.NotOnManaged
        $c.For = $this.For
        $c.Reason = $this.Reason
        return $c
    }
}

class RepairCatalog {
    # In the order they run: quick settings first, then the slow Windows repairs, Office's own repair last
    # (it needs a healthy Windows underneath).
    static [RepairInfo[]] All() {
        $l = [System.Collections.Generic.List[RepairInfo]]::new()

        $r = [RepairInfo]::new('SERVICES', 'Turn needed Windows services back on', 'Switches the Windows services that installers and Office need (Windows Installer, Cryptographic Services, Task Scheduler, WMI and the Office Click-to-Run service) back on if they were turned off. Nothing else is changed.', 'a few seconds', 1)
        $r.Quick = $true
        $r.For = @('SVC.MSI.DISABLED', 'SVC.CRYPT.DISABLED', 'SVC.WMI.DISABLED', 'SVC.SCHEDULE', 'OFFICE.C2R.SVC')
        $l.Add($r)

        $r = [RepairInfo]::new('TEMPDIR', 'Recreate the missing TEMP folder', 'Creates the folder for temporary files again. Installers cannot work without it.', 'a few seconds', 1)
        $r.Quick = $true
        $r.For = @('FS.TEMP')
        $l.Add($r)

        $r = [RepairInfo]::new('CLOCK', 'Set the clock from the internet', 'Turns on the Windows Time service and sets the clock from Microsoft''s time server. Downloads fail with certificate errors when the clock is wrong.', 'under a minute', 1)
        $r.Quick = $true
        $r.Internet = $true
        $r.For = @('NET.CLOCK')
        $l.Add($r)

        $r = [RepairInfo]::new('DNS', 'Clear the network name cache', 'Clears the list of website addresses Windows remembers (the DNS cache), so it looks them up again. It is harmless.', 'a few seconds', 1)
        $r.Quick = $true
        $r.For = @('NET.DNS')
        $l.Add($r)

        $r = [RepairInfo]::new('PROXY', 'Remove a system proxy that does not work', 'Windows sends downloads through a proxy server that does not answer. This switches that system setting back to a direct connection. Your browser settings are not changed.', 'a few seconds', 1)
        $r.Quick = $true
        $r.NotOnManaged = $true
        $r.For = @('NET.PROXY.DEAD')
        $l.Add($r)

        $r = [RepairInfo]::new('HOSTS', 'Unblock the servers Office needs in the hosts file', 'Turns off the lines in the Windows hosts file that block Microsoft''s download and sign-in servers. Lines that block other things (for example telemetry) stay. A copy of the file is saved first.', 'a few seconds', 1)
        $r.For = @('NET.HOSTS.BLOCK')
        $l.Add($r)

        $r = [RepairInfo]::new('TLS12', 'Turn TLS 1.2 back on', 'Microsoft''s download servers need TLS 1.2, a security setting that is switched off on this PC. This turns it back on. A copy of the setting is saved first.', 'a few seconds', 1)
        $r.Restart = $true
        $r.NotOnManaged = $true
        $r.For = @('NET.TLS12')
        $l.Add($r)

        $r = [RepairInfo]::new('MSIPOLICY', 'Remove the block on Windows Installer', 'A setting (DisableMSI) stops Windows Installer from installing programs. This removes it. A copy is saved first.', 'a few seconds', 1)
        $r.NotOnManaged = $true
        $r.For = @('SEC.POLICY.DISABLEMSI')
        $l.Add($r)

        $r = [RepairInfo]::new('UPDATESOURCE', 'Point Office back to Microsoft for updates', 'Office is told to get its files from a folder that no longer exists. This removes that setting, so Office uses Microsoft''s servers again.', 'a few seconds', 1)
        $r.Quick = $true
        $r.For = @('OFFICE.UPDATEURL', 'OFFICE.POLICY.UPDATEPATH')
        $l.Add($r)

        $r = [RepairInfo]::new('PAGEFILE', 'Let Windows manage the page file again', 'The page file (extra memory Windows keeps on the disk) is switched off. This lets Windows manage it again, as it does by default.', 'a few seconds', 1)
        $r.Restart = $true
        $r.For = @('HW.PAGEFILE.NONE')
        $l.Add($r)

        $r = [RepairInfo]::new('SPACE', 'Free up disk space', 'Deletes temporary files, old Windows Update downloads and the update-sharing cache. Your documents, photos and programs are not touched.', '1 to 5 minutes', 5)
        $r.For = @('HW.DISK.LOW', 'FS.TEMP.SPACE', 'LOG.HR.80070070')
        $l.Add($r)

        $r = [RepairInfo]::new('RECYCLE', 'Empty the Recycle Bin', 'Deletes the files in the Recycle Bin for good. Only tick this if you are sure you will not need them again.', 'a few seconds', 1)
        $r.Ticked = $false
        $l.Add($r)

        $r = [RepairInfo]::new('WMI', 'Repair the Windows management database (WMI)', 'Windows keeps information about the PC in a database that is damaged here. Windows'' own tool (winmgmt) checks it and rebuilds what is broken.', '1 to 3 minutes', 3)
        $r.Restart = $true
        $r.For = @('INT.WMI', 'SVC.WMI')
        $l.Add($r)

        $r = [RepairInfo]::new('DRIVE', 'Check the drive for errors', 'Windows'' own disk check (chkdsk) looks for file-system errors while Windows keeps running. Errors it cannot fix right away are fixed during the next restart.', '2 to 15 minutes', 15)
        $r.Caution = 'Back up important files first. If the next start of Windows shows a disk check, let it finish: do not turn the PC off.'
        $r.For = @('EVT.DISKIO', 'EVT.DISKRETRY', 'EVT.NTFS', 'HW.VOLUME.DIRTY')
        $l.Add($r)

        $r = [RepairInfo]::new('WINHEALTH', 'Repair Windows system files', 'Runs Windows'' own repair tools: DISM fixes the store of Windows files (it downloads good copies from Microsoft), then System File Checker (sfc) replaces damaged system files.', '15 to 45 minutes', 45)
        $r.Restart = $true
        $r.Internet = $true
        $r.Caution = 'It can stay at the same percentage for a long time. That is normal: do not turn the PC off.'
        $r.For = @('INT.DISM', 'INT.SFC', 'SVC.MSI.MISSING')
        $l.Add($r)

        $r = [RepairInfo]::new('OFFICEQUICK', 'Quick Repair of Office', 'Microsoft''s own Office repair: it finds and replaces damaged Office files on this PC, without the internet. Office apps that are open are closed first.', '5 to 15 minutes', 15)
        $r.For = @('OFFICE.C2R.LASTFAIL', 'EVT.OFFICECRASH')
        $l.Add($r)

        $r = [RepairInfo]::new('OFFICEONLINE', 'Online Repair of Office', 'Microsoft''s full Office repair: it downloads Office again and reinstalls it, keeping your licence. Use it when Quick Repair did not help. Office apps that are open are closed first.', '30 to 90 minutes', 90)
        $r.Internet = $true
        $r.Ticked = $false
        $r.Caution = 'It downloads about 3 GB. You may have to sign in to Office again afterwards.'
        $l.Add($r)

        return $l.ToArray()
    }

    static [string[]] Ids() {
        $ids = [System.Collections.Generic.List[string]]::new()
        foreach ($r in [RepairCatalog]::All()) { $ids.Add($r.Id) }
        return $ids.ToArray()
    }

    static [RepairInfo] Find([string]$id) {
        foreach ($r in [RepairCatalog]::All()) { if ($r.Id -ieq ([string]$id).Trim()) { return $r } }
        return $null
    }

    # The ids in "SPACE, winhealth,,DNS" in catalog order, each once. Unknown names land in $unknown.
    static [string[]] Parse([string]$text, [System.Collections.Generic.List[string]]$unknown) {
        $want = [System.Collections.Generic.List[string]]::new()
        foreach ($part in ([string]$text).Split([char[]]@(',', ';', ' '), [System.StringSplitOptions]::RemoveEmptyEntries)) {
            $r = [RepairCatalog]::Find($part)
            if ($null -eq $r) { if ($null -ne $unknown) { $unknown.Add($part.Trim()) } }
            elseif (-not $want.Contains($r.Id)) { $want.Add($r.Id) }
        }
        $ordered = [System.Collections.Generic.List[string]]::new()
        foreach ($id in [RepairCatalog]::Ids()) { if ($want.Contains($id)) { $ordered.Add($id) } }
        # Online Repair does everything Quick Repair does, so both at once means Online only
        if ($ordered.Contains('OFFICEONLINE') -and $ordered.Contains('OFFICEQUICK')) { [void]$ordered.Remove('OFFICEQUICK') }
        return $ordered.ToArray()
    }

    # A work or school PC: joined to a domain or to Microsoft Entra ID (Azure AD).
    static [bool] IsManaged() {
        $cs = [CimUtil]::First('Win32_ComputerSystem')
        if ($null -ne $cs -and [bool]$cs.PartOfDomain) { return $true }
        $joins = [RegUtil]::SubKeyNames('HKLM', '64', 'SYSTEM\CurrentControlSet\Control\CloudDomainJoin\JoinInfo')
        return ($joins.Length -gt 0)
    }

    # The repairs that answer the findings of a check. $office describes the Office on the PC
    # ('c2r' = Click-to-Run Office whose own repair tool is there, '' = none or damaged), $mode the run.
    static [RepairInfo[]] Offers([object[]]$findings, [string]$office, [string]$mode, [bool]$managed, [long]$freeable, [long]$recycle) {
        $out = [System.Collections.Generic.List[RepairInfo]]::new()
        foreach ($base in [RepairCatalog]::All()) {
            if ($base.NotOnManaged -and $managed) { continue }
            $why = [System.Collections.Generic.List[string]]::new()
            $hit = [System.Collections.Generic.List[string]]::new()
            foreach ($f in $findings) {
                if ($null -eq $f) { continue }
                if ([int]$f.Severity -lt 2) { continue }
                if ($base.For -contains [string]$f.Id) {
                    if (-not $hit.Contains([string]$f.Id)) { $hit.Add([string]$f.Id) }
                    if (-not $why.Contains([string]$f.Title)) { $why.Add([string]$f.Title) }
                }
            }
            $r = $base.Copy()
            $offer = ($why.Count -gt 0)
            switch ($r.Id) {
                'DRIVE' {
                    # reads Windows had to repeat are often the cable or a USB device, not the file system
                    if ($offer -and $hit.Count -eq 1 -and $hit[0] -eq 'EVT.DISKRETRY') {
                        $r.Ticked = $false
                        $why[0] = 'Optional: ' + $why[0]
                    }
                }
                'SPACE' {
                    if ((-not $offer) -and $freeable -ge 1073741824) {
                        $offer = $true
                        $r.Ticked = $false
                        $why.Add('Optional: ' + [Fmt]::Bytes([double]$freeable) + ' of temporary files can be cleared')
                    }
                    if ($freeable -gt 0) { $r.What = $r.What + ' About ' + [Fmt]::Bytes([double]$freeable) + ' can be freed.' }
                }
                'RECYCLE' {
                    $offer = ($recycle -ge 104857600)
                    if ($offer) {
                        $why.Add('The Recycle Bin holds ' + [Fmt]::Bytes([double]$recycle))
                        $r.What = $r.What + ' It holds ' + [Fmt]::Bytes([double]$recycle) + '.'
                    }
                }
                'OFFICEQUICK' {
                    if ($office -ne 'c2r') { $offer = $false }
                    elseif ($mode -eq 'Verify' -and -not $offer) {
                        $offer = $true
                        $r.Ticked = $false
                        $why.Add('Optional: for an Office app that crashes, freezes or will not open')
                    }
                }
                'OFFICEONLINE' {
                    $quickOffered = $false
                    foreach ($x in $out) { if ($x.Id -eq 'OFFICEQUICK') { $quickOffered = $true } }
                    $offer = (($office -eq 'c2r') -and (($mode -eq 'Verify') -or $quickOffered))
                    if ($offer) { $why.Add('If Quick Repair does not help') }
                }
            }
            if (-not $offer) { continue }
            $r.Reason = ($why.ToArray() -join '; ')
            $out.Add($r)
        }
        return $out.ToArray()
    }

    # Shows the offers: one event each for the window, a ticked list for the console.
    static [void] Publish([Ctx]$ctx, [RepairInfo[]]$offers) {
        if ($offers.Length -eq 0) { return }
        [Ui]::Line('', '')
        [Ui]::Step('What OfficeRescue can fix for you')
        $ids = [System.Collections.Generic.List[string]]::new()
        foreach ($o in $offers) {
            [EventBus]::Emit('offer', @{ id = $o.Id; title = $o.Title; what = $o.What; time = $o.Time; minutes = $o.Minutes; restart = $o.Restart; internet = $o.Internet; ticked = $o.Ticked; caution = $o.Caution; reason = $ctx.Redactor.RedactText($o.Reason) })
            $mark = '[ ]'
            if ($o.Ticked) { $mark = '[x]'; $ids.Add($o.Id) }
            [Ui]::Info($mark + ' ' + $o.Id + '  ' + $o.Title + ' (' + $o.Time + ')')
            if ($o.Reason) { [Ui]::Info('      for: ' + $o.Reason) }
        }
        if ($ids.Count -gt 0) { [Ui]::Info('To fix the ticked ones: .\OfficeRescue.ps1 -Mode Repair -Fix ' + ($ids.ToArray() -join ',')) }
    }

    # Plain lines for a confirmation or a report: what will happen, how long, what to know first.
    static [string[]] Describe([RepairInfo[]]$list) {
        $lines = [System.Collections.Generic.List[string]]::new()
        $n = 1
        $minutes = 0
        $restart = $false
        $internet = $false
        foreach ($r in $list) {
            $lines.Add('  ' + [string]$n + '. ' + $r.Title + ' (' + $r.Time + ')')
            $n++
            $minutes += $r.Minutes
            if ($r.Restart) { $restart = $true }
            if ($r.Internet) { $internet = $true }
        }
        $lines.Add('')
        if ($minutes -le 2) { $lines.Add('This takes about a minute.') }
        else { $lines.Add('This takes up to about ' + [string]$minutes + ' minutes, sometimes longer on a slow PC.') }
        if ($restart) { $lines.Add('Windows may need a restart at the end to finish. Nothing restarts by itself: you choose when.') }
        if ($internet) { $lines.Add('Keep the internet connected.') }
        foreach ($r in $list) { if ($r.Caution) { $lines.Add($r.Title + ': ' + $r.Caution) } }
        return $lines.ToArray()
    }
}

class RepairOutcome {
    [string] $Id = ''
    [string] $Title = ''
    # fixed | clean (nothing needed fixing) | scheduled (finishes at the next restart) | partial | failed | skipped
    [string] $State = 'failed'
    [string] $Message = ''
    [bool] $Restart = $false

    RepairOutcome([RepairInfo]$info) {
        $this.Id = $info.Id
        $this.Title = $info.Title
    }

    [RepairOutcome] Set([string]$state, [string]$message) {
        $this.State = $state
        $this.Message = $message
        return $this
    }

    [bool] Good() { return (@('fixed', 'clean', 'scheduled') -contains $this.State) }

    # The state of the window's step row.
    [string] StepState() {
        switch ($this.State) {
            'fixed' { return 'ok' }
            'clean' { return 'ok' }
            'scheduled' { return 'ok' }
            'partial' { return 'warn' }
            'skipped' { return 'skip' }
        }
        return 'fail'
    }
}

# Runs a console tool while it works: the last lines it printed, the last percentage it showed and a progress
# event every few seconds, so the window can say how far a 30-minute repair has got.
class LiveRun {
    [bool] $Started = $false
    [bool] $TimedOut = $false
    [bool] $Cancelled = $false
    [int] $ExitCode = -1
    [double] $Percent = -1
    [string] $Error = ''
    [System.Collections.Generic.List[string]] $Lines

    LiveRun() { $this.Lines = [System.Collections.Generic.List[string]]::new() }

    # The last percentage in a line of tool output ("62.3%", "Total: 8%", "45 % complete"), or -1.
    static [double] PercentIn([string]$line) {
        $ms = [regex]::Matches([string]$line, '(\d{1,3}(?:[\.,]\d+)?)\s?%')
        if ($ms.Count -eq 0) { return -1 }
        $v = 0.0
        $txt = $ms[$ms.Count - 1].Groups[1].Value.Replace(',', '.')
        if (-not [double]::TryParse($txt, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$v)) { return -1 }
        if ($v -lt 0 -or $v -gt 100) { return -1 }
        return $v
    }

    hidden [void] Take([string]$line) {
        $t = ([string]$line).Replace([string][char]0, '').Trim()
        if ($t.Length -eq 0) { return }
        $p = [LiveRun]::PercentIn($t)
        if ($p -ge 0) { $this.Percent = $p; return }
        $this.Lines.Add($t)
        if ($this.Lines.Count -gt 200) { $this.Lines.RemoveRange(0, 50) }
    }

    [string] Text() { return ($this.Lines.ToArray() -join [Environment]::NewLine) }

    # $cancellable: whether a Stop may end the tool half way. Windows' repair tools are left to finish.
    [void] Run([Ctx]$ctx, [string]$file, [string[]]$argv, [int]$timeoutMinutes, [string]$label, [System.Text.Encoding]$encoding, [bool]$cancellable) {
        $p = $null
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        try {
            $psi = New-Object System.Diagnostics.ProcessStartInfo
            $psi.FileName = $file
            $psi.Arguments = [NativeProc]::JoinArgs($argv)
            $psi.UseShellExecute = $false
            $psi.CreateNoWindow = $true
            $psi.RedirectStandardOutput = $true
            $psi.RedirectStandardError = $true
            $psi.RedirectStandardInput = $true
            if ($null -ne $encoding) { $psi.StandardOutputEncoding = $encoding }
            $p = [System.Diagnostics.Process]::Start($psi)
            $this.Started = $true
            try { $p.StandardInput.Close() } catch { }
            $out = $p.StandardOutput.ReadLineAsync()
            $err = $p.StandardError.ReadLineAsync()
            $lastNote = -10.0
            $stopNoted = $false
            while ($true) {
                $got = $false
                if ($null -ne $out -and $out.IsCompleted) {
                    $line = $null
                    if (-not $out.IsFaulted) { $line = $out.Result }
                    if ($null -eq $line) { $out = $null } else { $this.Take($line); $out = $p.StandardOutput.ReadLineAsync(); $got = $true }
                }
                if ($null -ne $err -and $err.IsCompleted) {
                    $line = $null
                    if (-not $err.IsFaulted) { $line = $err.Result }
                    if ($null -eq $line) { $err = $null } else { $this.Take($line); $err = $p.StandardError.ReadLineAsync(); $got = $true }
                }
                if ($null -eq $out -and $null -eq $err) { break }
                $secs = $sw.Elapsed.TotalSeconds
                if ($secs -gt ($timeoutMinutes * 60)) {
                    $this.TimedOut = $true
                    try { $p.Kill() } catch { }
                    break
                }
                if ($ctx.Cancelled()) {
                    if ($cancellable) {
                        $this.Cancelled = $true
                        try { $p.Kill() } catch { }
                        break
                    }
                    if (-not $stopNoted) {
                        $stopNoted = $true
                        [Ui]::Warn('Stop was pressed: ' + $label + ' is left to finish (stopping it half way could damage Windows), then nothing else runs.')
                    }
                }
                if ($secs - $lastNote -ge 3) {
                    $lastNote = $secs
                    $text = $label + ': working, ' + [Fmt]::Dur($secs)
                    if ($this.Percent -ge 0) { $text = $label + ': ' + [string][Math]::Round($this.Percent, 0) + '%, ' + [Fmt]::Dur($secs) }
                    [EventBus]::Emit('progress', @{ text = $text; done = [Math]::Max(0, [Math]::Round($this.Percent, 0)); total = 100 })
                    [Ui]::Progress($text)
                }
                if (-not $got) { Start-Sleep -Milliseconds 250 }
            }
            [void]$p.WaitForExit(15000)
            if ($p.HasExited) { $this.ExitCode = $p.ExitCode }
        }
        catch { $this.Error = $_.Exception.Message }
        finally {
            [Ui]::EndProgress()
            if ($null -ne $p) { $p.Dispose() }
        }
    }
}

class SweepResult {
    [long] $Bytes = 0
    [int] $Files = 0
    [int] $Skipped = 0
    [bool] $Partial = $false
}

# Measures, or deletes, old files below one folder. It never follows a junction or a symbolic link, never
# leaves the folder it was given, and stops at its limits.
class TempSweep {
    static [SweepResult] Walk([string]$root, [double]$minAgeHours, [bool]$delete, [int]$maxFiles, [int]$maxSeconds) {
        $res = [SweepResult]::new()
        if ([string]::IsNullOrWhiteSpace($root) -or -not [System.IO.Directory]::Exists($root)) { return $res }
        if ([FsClean]::IsReparse($root)) { return $res }
        $cut = [datetime]::UtcNow.AddHours(-$minAgeHours)
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $stack = [System.Collections.Generic.Stack[string]]::new()
        $dirs = [System.Collections.Generic.List[string]]::new()
        # when each folder was last changed before the sweep (deleting files inside changes it)
        $stamps = [System.Collections.Generic.List[datetime]]::new()
        $stack.Push($root)
        while ($stack.Count -gt 0) {
            if ($res.Files + $res.Skipped -ge $maxFiles -or $sw.Elapsed.TotalSeconds -ge $maxSeconds) { $res.Partial = $true; break }
            $dir = $stack.Pop()
            $files = @()
            $subs = @()
            try { $files = @([System.IO.Directory]::GetFiles($dir)) } catch { $res.Skipped++ }
            try { $subs = @([System.IO.Directory]::GetDirectories($dir)) } catch { }
            foreach ($f in $files) {
                if ($res.Files + $res.Skipped -ge $maxFiles) { $res.Partial = $true; break }
                try {
                    $fi = [System.IO.FileInfo]::new($f)
                    if (($fi.Attributes -band [System.IO.FileAttributes]::ReparsePoint) -ne 0) { continue }
                    if ($fi.LastWriteTimeUtc -gt $cut) { continue }
                    $len = [long]$fi.Length
                    if ($delete) {
                        if (($fi.Attributes -band [System.IO.FileAttributes]::ReadOnly) -ne 0) { $fi.Attributes = [System.IO.FileAttributes]::Normal }
                        $fi.Delete()
                    }
                    $res.Bytes += $len
                    $res.Files++
                }
                catch { $res.Skipped++ }
            }
            if ($res.Partial) { break }
            foreach ($s in $subs) {
                if ([FsClean]::IsReparse($s)) { continue }
                $stack.Push($s)
                $dirs.Add($s)
                $when = [datetime]::UtcNow
                try { $when = [System.IO.Directory]::GetLastWriteTimeUtc($s) } catch { }
                $stamps.Add($when)
            }
        }
        if ($delete) {
            # empty folders left behind go too, deepest first; the root itself stays
            for ($i = $dirs.Count - 1; $i -ge 0; $i--) {
                if ($stamps[$i] -gt $cut) { continue }
                try {
                    if (@([System.IO.Directory]::GetFileSystemEntries($dirs[$i])).Count -eq 0) { [System.IO.Directory]::Delete($dirs[$i], $false) }
                }
                catch { }
            }
        }
        return $res
    }

    # The folders "Free up disk space" works on: (folder, minimum age in hours) pairs.
    static [object[]] Places() {
        $l = [System.Collections.Generic.List[object]]::new()
        $l.Add(@([System.IO.Path]::GetTempPath(), 48.0))
        $win = [EnvUtil]::Get('SystemRoot')
        if ($win) {
            # a week, so the logs of a recent failed install stay for the next diagnosis
            $l.Add(@([EnvUtil]::Join($win, 'Temp'), 168.0))
            $l.Add(@([EnvUtil]::Join($win, 'SoftwareDistribution\Download'), 0.0))
            $l.Add(@([EnvUtil]::Join($win, 'ServiceProfiles\NetworkService\AppData\Local\Microsoft\Windows\DeliveryOptimization\Cache'), 0.0))
        }
        return $l.ToArray()
    }

    # What "Free up disk space" would free, measured within a few seconds.
    static [long] Freeable() {
        $total = [long]0
        foreach ($pl in [TempSweep]::Places()) {
            $r = [TempSweep]::Walk([string]$pl[0], [double]$pl[1], $false, 200000, 4)
            $total += $r.Bytes
        }
        return $total
    }

    # Size of the Recycle Bin of the account OfficeRescue runs as, or -1.
    static [long] RecycleBytes() {
        $sum = [long]-1
        try {
            $shell = New-Object -ComObject Shell.Application
            $bin = $shell.Namespace(10)
            if ($null -ne $bin) {
                $sum = 0
                $sw = [System.Diagnostics.Stopwatch]::StartNew()
                foreach ($it in $bin.Items()) {
                    try { $sum += [long]$it.Size } catch { }
                    if ($sw.Elapsed.TotalSeconds -gt 5) { break }
                }
            }
        }
        catch { $sum = -1 }
        return $sum
    }
}

# Where a repair keeps the copy of what it changes: the protected work folder, or the reports folder when
# no work folder could be made.
class RepairBackup {
    static [string] Dir([Ctx]$ctx) {
        $base = $ctx.WorkDir
        if ([string]::IsNullOrEmpty($base) -or $ctx.WorkProblem) { $base = $ctx.OutDir }
        if ([string]::IsNullOrEmpty($base)) { $base = [System.IO.Path]::GetTempPath() }
        return [FsUtil]::EnsureDir([EnvUtil]::Join($base, ('backup-' + $ctx.Stamp)))
    }

    # reg.exe export of one key below HKLM; returns the file, or '' when it failed.
    static [string] Key([Ctx]$ctx, [string]$subKey, [string]$name) {
        try {
            $file = [EnvUtil]::Join([RepairBackup]::Dir($ctx), ($name + '.reg'))
            $r = [NativeProc]::Run([NativeProc]::Sys32('reg.exe'), @('export', ('HKLM\' + $subKey), $file, '/y', '/reg:64'), 60)
            if ($r.Ok() -and [System.IO.File]::Exists($file)) { $ctx.Log.Info('saved a copy of HKLM\' + $subKey + ' to ' + $file); return $file }
            $ctx.Log.Warn('copy of HKLM\' + $subKey + ' failed: ' + $r.Combined())
        }
        catch { $ctx.Log.Warn('copy of HKLM\' + $subKey + ' failed: ' + $_.Exception.Message) }
        return ''
    }
}

# Remembers, across a restart, what the person should do next ("Fix Office for me"), so the window can say
# so when it is opened again. One small text file in the work folder.
class ResumeNote {
    static [string] Path([string]$workDir) {
        if ([string]::IsNullOrEmpty($workDir)) { return '' }
        return [EnvUtil]::Join($workDir, 'next-step.txt')
    }

    static [void] Write([string]$workDir, [string]$action, [string]$why) {
        $p = [ResumeNote]::Path($workDir)
        if ($p.Length -eq 0) { return }
        try {
            $text = [datetime]::UtcNow.ToString('o') + [Environment]::NewLine + $action + [Environment]::NewLine + ([string]$why).Replace([Environment]::NewLine, ' ')
            [System.IO.File]::WriteAllText($p, $text, [System.Text.UTF8Encoding]::new($false))
        }
        catch { }
    }

    # @{ Action; Why } when a note younger than three days exists, else $null.
    static [hashtable] Read([string]$workDir) {
        $p = [ResumeNote]::Path($workDir)
        if ($p.Length -eq 0 -or -not [System.IO.File]::Exists($p)) { return $null }
        try {
            $lines = [System.IO.File]::ReadAllLines($p)
            if ($lines.Length -lt 2) { return $null }
            $when = [datetime]::MinValue
            if (-not [datetime]::TryParse($lines[0], [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::RoundtripKind, [ref]$when)) { return $null }
            if (([datetime]::UtcNow - $when.ToUniversalTime()).TotalDays -gt 3) { return $null }
            $why = ''
            if ($lines.Length -ge 3) { $why = $lines[2] }
            return @{ Action = $lines[1].Trim(); Why = $why; When = $when.ToUniversalTime() }
        }
        catch { return $null }
        return $null   # not reached; keeps every code path returning
    }

    # Whether Windows has started again since a moment (UTC). When that cannot be told, it is assumed.
    static [bool] RestartedSince([datetime]$whenUtc) {
        $os = [CimUtil]::First('Win32_OperatingSystem')
        if ($null -eq $os -or $null -eq $os.LastBootUpTime) { return $true }
        try { return (([datetime]$os.LastBootUpTime).ToUniversalTime() -gt $whenUtc) } catch { return $true }
        return $true   # not reached; keeps every code path returning
    }

    static [void] Clear([string]$workDir) {
        $p = [ResumeNote]::Path($workDir)
        try { if ($p.Length -gt 0 -and [System.IO.File]::Exists($p)) { [System.IO.File]::Delete($p) } } catch { }
    }
}

class Repairer {
    [Ctx] $Ctx
    [bool] $Managed = $false
    [System.Collections.Generic.List[RepairOutcome]] $Done

    Repairer([Ctx]$ctx) {
        $this.Ctx = $ctx
        $this.Done = [System.Collections.Generic.List[RepairOutcome]]::new()
        try { $this.Managed = [RepairCatalog]::IsManaged() } catch { $this.Managed = $false }
    }

    hidden [void] Say([string]$line) {
        [Ui]::Info($line)
        $this.Ctx.Log.Info($line)
    }

    # Runs the repairs in catalog order. Each one is a step of its own in the window.
    [RepairOutcome[]] Run([string[]]$ids) {
        $c = $this.Ctx
        $stopped = $false
        foreach ($id in $ids) {
            $info = [RepairCatalog]::Find($id)
            if ($null -eq $info) { continue }
            $phase = 'fix-' + $info.Id.ToLowerInvariant()
            $o = [RepairOutcome]::new($info)
            if ($stopped -or $c.Cancelled()) {
                $stopped = $true
                [void]$o.Set('skipped', 'Not run: Stop was pressed.')
            }
            elseif ($info.NotOnManaged -and $this.Managed) {
                [void]$o.Set('skipped', 'Not changed: this is a work or school PC, where this setting usually comes from the organisation. Ask your IT team.')
            }
            else {
                [EventBus]::Phase($phase, 'start', $info.Time)
                [Ui]::Step($info.Title)
                try {
                    if ($c.DryRun) { [void]$o.Set('skipped', 'Preview only: nothing was changed.'); [Ui]::Info('[dry-run] would run: ' + $info.Title) }
                    else { $o = $this.RunOne($info) }
                }
                catch { [void]$o.Set('failed', ('It stopped with an error: ' + $_.Exception.Message)) }
            }
            if ($o.Good()) { [Ui]::Ok($info.Title + ': ' + $o.Message) }
            elseif ($o.State -eq 'skipped') { [Ui]::Info($info.Title + ': ' + $o.Message) }
            else { [Ui]::Warn($info.Title + ': ' + $o.Message) }
            $c.Log.Info('repair ' + $info.Id + ': ' + $o.State + ' - ' + $o.Message)
            [EventBus]::Phase($phase, $o.StepState(), $o.Message)
            [EventBus]::Emit('fixed', @{ id = $o.Id; title = $o.Title; state = $o.State; message = $o.Message; restart = $o.Restart })
            $this.Done.Add($o)
        }
        return $this.Done.ToArray()
    }

    hidden [RepairOutcome] RunOne([RepairInfo]$info) {
        switch ($info.Id) {
            'SERVICES' { return $this.Services($info) }
            'TEMPDIR' { return $this.TempDir($info) }
            'CLOCK' { return $this.Clock($info) }
            'DNS' { return $this.Dns($info) }
            'PROXY' { return $this.Proxy($info) }
            'HOSTS' { return $this.Hosts($info) }
            'TLS12' { return $this.Tls12($info) }
            'MSIPOLICY' { return $this.MsiPolicy($info) }
            'UPDATESOURCE' { return $this.UpdateSource($info) }
            'PAGEFILE' { return $this.PageFile($info) }
            'SPACE' { return $this.Space($info) }
            'RECYCLE' { return $this.Recycle($info) }
            'WMI' { return $this.Wmi($info) }
            'DRIVE' { return $this.Drive($info) }
            'WINHEALTH' { return $this.WinHealth($info) }
            'OFFICEQUICK' { return $this.OfficeRepair($info, 'QuickRepair', 45) }
            'OFFICEONLINE' { return $this.OfficeRepair($info, 'FullRepair', 150) }
        }
        return ([RepairOutcome]::new($info)).Set('failed', 'OfficeRescue does not know this repair.')
    }

    # services

    hidden [object] Service([string]$name) { return [CimUtil]::First('Win32_Service', '', ("Name='" + $name + "'")) }

    # Turns a disabled service back on. $start: demand (Manual) or auto (Automatic). Returns '' or the problem.
    hidden [string] Enable([string]$name, [string]$start, [bool]$run) {
        $svc = $this.Service($name)
        if ($null -eq $svc) { return '' }
        if ([string]$svc.StartMode -eq 'Disabled') {
            if (([RepairBackup]::Key($this.Ctx, ('SYSTEM\CurrentControlSet\Services\' + $name), ('service-' + $name))).Length -eq 0) {
                return 'a copy of its settings could not be saved first, so it was not changed'
            }
            $r = [NativeProc]::Run([NativeProc]::Sys32('sc.exe'), @('config', $name, 'start=', $start), 30)
            if (-not $r.Ok()) {
                # some services refuse sc.exe even for an administrator; their registry value still works
                $value = 3
                if ($start -eq 'auto') { $value = 2 }
                try {
                    $base = [RegEdit]::OpenBase('64')
                    try {
                        $k = $base.OpenSubKey(('SYSTEM\CurrentControlSet\Services\' + $name), $true)
                        if ($null -eq $k) { return ('its settings could not be opened (' + [Fmt]::Trunc($r.Combined(), 80) + ')') }
                        try { $k.SetValue('Start', $value, [Microsoft.Win32.RegistryValueKind]::DWord) } finally { $k.Dispose() }
                    }
                    finally { $base.Dispose() }
                }
                catch { return ('Windows refused the change: ' + $_.Exception.Message) }
            }
            $this.Ctx.Log.Info('service ' + $name + ' start type set to ' + $start)
        }
        if ($run) {
            $now = $this.Service($name)
            if ($null -ne $now -and [string]$now.State -ne 'Running') {
                try { Start-Service -Name $name -ErrorAction Stop } catch { return ('it is switched on, but it did not start yet (a restart starts it): ' + $_.Exception.Message) }
            }
        }
        return ''
    }

    hidden [RepairOutcome] Services([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        $targets = @(
            @('msiserver', 'demand', $false, 'Windows Installer'),
            @('CryptSvc', 'auto', $true, 'Cryptographic Services'),
            @('Winmgmt', 'auto', $true, 'Windows Management Instrumentation'),
            @('Schedule', 'auto', $true, 'Task Scheduler'),
            @('ClickToRunSvc', 'auto', $true, 'Office Click-to-Run')
        )
        $fixed = [System.Collections.Generic.List[string]]::new()
        $bad = [System.Collections.Generic.List[string]]::new()
        foreach ($t in $targets) {
            $svc = $this.Service([string]$t[0])
            if ($null -eq $svc) { continue }
            $was = [string]$svc.StartMode
            $problem = $this.Enable([string]$t[0], [string]$t[1], [bool]$t[2])
            if ($problem.Length -gt 0) { $bad.Add([string]$t[3] + ': ' + $problem) }
            elseif ($was -eq 'Disabled') { $fixed.Add([string]$t[3]) }
        }
        if ($bad.Count -gt 0) {
            $state = 'failed'
            if ($fixed.Count -gt 0) { $state = 'partial' }
            return $o.Set($state, ('Could not turn on: ' + ($bad.ToArray() -join '; ')))
        }
        if ($fixed.Count -eq 0) { return $o.Set('clean', 'All of them were already on.') }
        return $o.Set('fixed', ('Turned back on: ' + ($fixed.ToArray() -join ', ') + '.'))
    }

    hidden [RepairOutcome] TempDir([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        $made = [System.Collections.Generic.List[string]]::new()
        foreach ($n in @('TEMP', 'TMP')) {
            $p = [EnvUtil]::Get($n)
            if ([string]::IsNullOrEmpty($p)) { continue }
            if ([System.IO.Directory]::Exists($p)) { continue }
            try { [void][System.IO.Directory]::CreateDirectory($p); $made.Add($p) }
            catch { return $o.Set('failed', ('The folder ' + $p + ' could not be created: ' + $_.Exception.Message)) }
        }
        $tmp = [EnvUtil]::Get('TEMP')
        if ($tmp -and ([FsUtil]::FirstWritable([string[]]@($tmp))).Length -eq 0) {
            return $o.Set('failed', 'The TEMP folder exists, but Windows does not let this account write to it. Signing out and back in, or a new Windows user account, usually fixes that.')
        }
        if ($made.Count -eq 0) { return $o.Set('clean', 'The TEMP folder is there and writable.') }
        return $o.Set('fixed', ('Created ' + ($made.ToArray() -join ', ') + '.'))
    }

    # network

    hidden [double] Skew() {
        $http = [NetUtil]::HttpProbe('https://go.microsoft.com/', 8000)
        if (-not $http.Date) { $http = [NetUtil]::HttpProbe('https://download.microsoft.com/', 8000) }
        if (-not $http.Date) { return [double]::NaN }
        return [NetUtil]::SkewMinutes([string]$http.Date)
    }

    hidden [RepairOutcome] Clock([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        $problem = $this.Enable('W32Time', 'demand', $true)
        if ($problem.Length -gt 0) { return $o.Set('failed', ('The Windows Time service could not be started: ' + $problem)) }
        $w32 = [NativeProc]::Sys32('w32tm.exe')
        $r = [NativeProc]::Run($w32, @('/resync', '/force'), 60)
        if ((-not $r.Ok()) -and (-not $this.Managed)) {
            # no usable time server configured: use Microsoft's, which is also what Windows uses out of the box
            if (([RepairBackup]::Key($this.Ctx, 'SYSTEM\CurrentControlSet\Services\W32Time\Parameters', 'time-settings')).Length -gt 0) {
                [void][NativeProc]::Run($w32, @('/config', '/manualpeerlist:time.windows.com,0x8', '/syncfromflags:manual', '/update'), 60)
                Start-Sleep -Seconds 2
                $r = [NativeProc]::Run($w32, @('/resync', '/force'), 60)
            }
        }
        $skew = $this.Skew()
        if ([double]::IsNaN($skew)) {
            if ($r.Ok()) { return $o.Set('fixed', 'The clock was set from the internet.') }
            return $o.Set('failed', ('Windows could not reach a time server: ' + [Fmt]::Trunc($r.Combined(), 120)))
        }
        $abs = [Math]::Abs($skew)
        if ($abs -le 5) { return $o.Set('fixed', 'The clock is right now.') }
        if ($abs -ge 55 -and ([Math]::Abs($abs - [Math]::Round($abs / 60.0) * 60.0) -le 5)) {
            return $o.Set('partial', ('The clock is still about ' + [string][Math]::Round($abs / 60.0) + ' hour(s) off, which usually means the time zone is wrong. Set it in Settings > Time & language > Date & time.'))
        }
        return $o.Set('failed', ('The clock is still about ' + [string][Math]::Round($abs, 0) + ' minutes off. Set it in Settings > Time & language > Date & time ("Set time automatically", then "Sync now").'))
    }

    hidden [RepairOutcome] Dns([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        $r = [NativeProc]::Run([NativeProc]::Sys32('ipconfig.exe'), @('/flushdns'), 30)
        if ($r.Ok()) { return $o.Set('fixed', 'The cache is cleared.') }
        return $o.Set('failed', ('ipconfig did not clear it: ' + [Fmt]::Trunc($r.Combined(), 120)))
    }

    static [bool] WinHttpProxySet() {
        $blob = [RegUtil]::Get('HKLM', '64', 'SOFTWARE\Microsoft\Windows\CurrentVersion\Internet Settings\Connections', 'WinHttpSettings')
        if ($blob -is [byte[]] -and $blob.Length -gt 12) { return ((([int]$blob[8]) -band 2) -ne 0) }
        return $false
    }

    hidden [RepairOutcome] Proxy([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        if (-not [Repairer]::WinHttpProxySet()) { return $o.Set('clean', 'No system proxy is set any more.') }
        $copy = [RepairBackup]::Key($this.Ctx, 'SOFTWARE\Microsoft\Windows\CurrentVersion\Internet Settings\Connections', 'proxy-settings')
        if ($copy.Length -eq 0) { return $o.Set('failed', 'A copy of the setting could not be saved first, so it was not changed.') }
        $netsh = [NativeProc]::Sys32('netsh.exe')
        $before = [NativeProc]::Run($netsh, @('winhttp', 'show', 'proxy'), 30)
        $this.Ctx.Log.Info('system proxy before the reset: ' + $before.Combined())
        $r = [NativeProc]::Run($netsh, @('winhttp', 'reset', 'proxy'), 30)
        if ((-not $r.Ok()) -or [Repairer]::WinHttpProxySet()) { return $o.Set('failed', ('netsh did not reset it: ' + [Fmt]::Trunc($r.Combined(), 120))) }
        return $o.Set('fixed', 'Windows connects directly again. (Before, it was: ' + [Fmt]::Trunc(($before.Combined() -replace '\s+', ' ').Trim(), 120) + ')')
    }

    hidden [RepairOutcome] Hosts([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        $path = [HostsFile]::Path()
        if (-not [System.IO.File]::Exists($path)) { return $o.Set('clean', 'There is no hosts file.') }
        $bytes = [System.IO.File]::ReadAllBytes($path)
        $enc = [System.Text.Encoding]::Default
        if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) { $enc = [System.Text.UTF8Encoding]::new($true) }
        elseif ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) { $enc = [System.Text.UnicodeEncoding]::new($false, $true) }
        $text = $enc.GetString($bytes)
        if ($text.Length -gt 0 -and $text[0] -eq [char]0xFEFF) { $text = $text.Substring(1) }
        $lines = [regex]::Split($text, '\r?\n')
        $new = [HostsFile]::Unblock($lines, ('turned off by OfficeRescue ' + [datetime]::Now.ToString('yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)))
        $count = 0
        foreach ($l in $lines) { if ([HostsFile]::Kind($l) -eq 'office') { $count++ } }
        if ($count -eq 0) { return $o.Set('clean', 'No line blocks a server Office needs.') }
        $copy = [EnvUtil]::Join([RepairBackup]::Dir($this.Ctx), 'hosts')
        try { [System.IO.File]::Copy($path, $copy, $true) }
        catch { return $o.Set('failed', ('A copy of the hosts file could not be saved first, so it was not changed: ' + $_.Exception.Message)) }
        $fi = [System.IO.FileInfo]::new($path)
        $wasReadOnly = $fi.IsReadOnly
        try {
            if ($wasReadOnly) { $fi.IsReadOnly = $false }
            [System.IO.File]::WriteAllText($path, ($new -join "`r`n"), $enc)
        }
        catch { return $o.Set('failed', ('Windows did not let OfficeRescue change the hosts file (security software often protects it): ' + $_.Exception.Message)) }
        finally { try { if ($wasReadOnly) { $fi.IsReadOnly = $true } } catch { } }
        [void][NativeProc]::Run([NativeProc]::Sys32('ipconfig.exe'), @('/flushdns'), 30)
        return $o.Set('fixed', ('Turned off ' + [string]$count + ' line(s). The old file is saved as ' + $copy + '.'))
    }

    hidden [RepairOutcome] Tls12([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        $key = 'SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.2\Client'
        if ([RegUtil]::GetInt('HKLM', '64', $key, 'Enabled', -99) -ne 0 -and [RegUtil]::GetInt('HKLM', '64', $key, 'DisabledByDefault', 0) -ne 1) {
            return $o.Set('clean', 'TLS 1.2 is already on.')
        }
        $copy = [RepairBackup]::Key($this.Ctx, $key, 'tls12-client')
        if ($copy.Length -eq 0) { return $o.Set('failed', 'A copy of the setting could not be saved first, so it was not changed.') }
        try {
            $base = [RegEdit]::OpenBase('64')
            try {
                $k = $base.OpenSubKey($key, $true)
                if ($null -eq $k) { return $o.Set('failed', 'The setting could not be opened.') }
                try {
                    $k.SetValue('Enabled', 1, [Microsoft.Win32.RegistryValueKind]::DWord)
                    $k.SetValue('DisabledByDefault', 0, [Microsoft.Win32.RegistryValueKind]::DWord)
                }
                finally { $k.Dispose() }
            }
            finally { $base.Dispose() }
        }
        catch { return $o.Set('failed', ('Windows refused the change: ' + $_.Exception.Message)) }
        $o.Restart = $true
        return $o.Set('fixed', ('TLS 1.2 is on again after a restart. The old setting is saved as ' + $copy + '.'))
    }

    hidden [RepairOutcome] MsiPolicy([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        $key = 'SOFTWARE\Policies\Microsoft\Windows\Installer'
        if ([RegUtil]::GetInt('HKLM', '64', $key, 'DisableMSI', 0) -eq 0) { return $o.Set('clean', 'Windows Installer is not blocked.') }
        $copy = [RepairBackup]::Key($this.Ctx, $key, 'installer-policy')
        if ($copy.Length -eq 0) { return $o.Set('failed', 'A copy of the setting could not be saved first, so it was not changed.') }
        try {
            $base = [RegEdit]::OpenBase('64')
            try {
                $k = $base.OpenSubKey($key, $true)
                if ($null -ne $k) { try { $k.DeleteValue('DisableMSI', $false) } finally { $k.Dispose() } }
            }
            finally { $base.Dispose() }
        }
        catch { return $o.Set('failed', ('Windows refused the change: ' + $_.Exception.Message)) }
        return $o.Set('fixed', ('The block is removed. The old setting is saved as ' + $copy + '.'))
    }

    hidden [RepairOutcome] UpdateSource([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        $changed = [System.Collections.Generic.List[string]]::new()
        $cfg = 'SOFTWARE\Microsoft\Office\ClickToRun\Configuration'
        $url = [RegUtil]::GetString('HKLM', '64', $cfg, 'UpdateUrl')
        if ($url -and ($url -match '^[A-Za-z]:\\') -and -not [System.IO.Directory]::Exists($url)) {
            $copy = [RepairBackup]::Key($this.Ctx, $cfg, 'office-update-source')
            if ($copy.Length -eq 0) { return $o.Set('failed', 'A copy of the setting could not be saved first, so it was not changed.') }
            if ([RegEdit]::DeleteValue($cfg, 'UpdateUrl', $this.Ctx)) { $changed.Add('the Click-to-Run update source (copy: ' + $copy + ')') }
        }
        $pol = 'SOFTWARE\Policies\Microsoft\office\16.0\common\officeupdate'
        $path = [RegUtil]::GetString('HKLM', '64', $pol, 'updatepath')
        if ($path -and ($path -match '^[A-Za-z]:\\') -and -not [System.IO.Directory]::Exists($path) -and -not $this.Managed) {
            $copy = [RepairBackup]::Key($this.Ctx, $pol, 'office-update-policy')
            if ($copy.Length -gt 0) {
                try {
                    $base = [RegEdit]::OpenBase('64')
                    try {
                        $k = $base.OpenSubKey($pol, $true)
                        if ($null -ne $k) { try { $k.DeleteValue('updatepath', $false); $changed.Add('the update-path policy (copy: ' + $copy + ')') } finally { $k.Dispose() } }
                    }
                    finally { $base.Dispose() }
                }
                catch { return $o.Set('failed', ('Windows refused the change: ' + $_.Exception.Message)) }
            }
        }
        if ($changed.Count -eq 0) { return $o.Set('clean', 'Office already gets its updates from Microsoft.') }
        return $o.Set('fixed', ('Removed ' + ($changed.ToArray() -join ' and ') + '.'))
    }

    hidden [RepairOutcome] PageFile([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        $cs = [CimUtil]::First('Win32_ComputerSystem')
        if ($null -eq $cs) { return $o.Set('failed', ('Windows did not answer: ' + [CimUtil]::LastError)) }
        if ([bool]$cs.AutomaticManagedPagefile) { return $o.Set('clean', 'Windows already manages the page file.') }
        $copy = [RepairBackup]::Key($this.Ctx, 'SYSTEM\CurrentControlSet\Control\Session Manager\Memory Management', 'page-file-settings')
        if ($copy.Length -eq 0) { return $o.Set('failed', 'A copy of the setting could not be saved first, so it was not changed.') }
        try { Set-CimInstance -InputObject $cs -Property @{ AutomaticManagedPagefile = $true } -ErrorAction Stop }
        catch { return $o.Set('failed', ('Windows refused the change: ' + $_.Exception.Message)) }
        $o.Restart = $true
        return $o.Set('fixed', 'Windows manages the page file again from the next restart.')
    }

    # space

    hidden [RepairOutcome] Space([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        $drive = [EnvUtil]::Get('SystemDrive') + '\'
        $freeBefore = [long]-1
        try { $freeBefore = [long]([System.IO.DriveInfo]::new($drive)).AvailableFreeSpace } catch { }
        $total = [long]0
        $notes = [System.Collections.Generic.List[string]]::new()
        $places = [TempSweep]::Places()
        for ($i = 0; $i -lt $places.Length; $i++) {
            $dir = [string]$places[$i][0]
            $age = [double]$places[$i][1]
            if (-not [System.IO.Directory]::Exists($dir)) { continue }
            [EventBus]::Emit('progress', @{ text = ('Clearing ' + $dir); done = $i; total = $places.Length })
            $isUpdates = $dir -match '(?i)SoftwareDistribution\\Download$'
            $isSharing = $dir -match '(?i)DeliveryOptimization\\Cache$'
            $restartWu = $false
            if ($isUpdates) {
                if (@(Get-Process -Name 'TiWorker' -ErrorAction SilentlyContinue).Count -gt 0) { $notes.Add('Windows Update downloads were left alone: Windows is installing updates right now'); continue }
                $wu = $this.Service('wuauserv')
                if ($null -ne $wu -and [string]$wu.State -eq 'Running') {
                    try { Stop-Service -Name 'wuauserv' -Force -ErrorAction Stop; $restartWu = $true }
                    catch { $notes.Add('Windows Update downloads were left alone: the update service did not stop'); continue }
                }
            }
            if ($isSharing -and (Get-Command -Name Delete-DeliveryOptimizationCache -ErrorAction SilentlyContinue)) {
                $size = [TempSweep]::Walk($dir, 0.0, $false, 500000, 30)
                try { Delete-DeliveryOptimizationCache -Force -ErrorAction Stop; $total += $size.Bytes; continue }
                catch { $this.Ctx.Log.Warn('Delete-DeliveryOptimizationCache: ' + $_.Exception.Message) }
            }
            try {
                $r = [TempSweep]::Walk($dir, $age, $true, 500000, 240)
                $total += $r.Bytes
                $this.Ctx.Log.Info('cleared ' + $dir + ': ' + [string]$r.Files + ' file(s), ' + [Fmt]::Bytes([double]$r.Bytes) + ', ' + [string]$r.Skipped + ' in use')
            }
            finally {
                if ($restartWu) { try { Start-Service -Name 'wuauserv' -ErrorAction Stop } catch { } }
            }
        }
        $freeAfter = [long]-1
        try { $freeAfter = [long]([System.IO.DriveInfo]::new($drive)).AvailableFreeSpace } catch { }
        $msg = 'Freed ' + [Fmt]::Bytes([double]$total) + '.'
        if ($freeAfter -ge 0) { $msg = $msg + ' ' + [Fmt]::Bytes([double]$freeAfter) + ' is free on ' + $drive.TrimEnd([char]'\') + ' now.' }
        if ($notes.Count -gt 0) { $msg = $msg + ' ' + ($notes.ToArray() -join '. ') + '.' }
        if ($total -le 0) { return $o.Set('clean', ('There was nothing old enough to delete. ' + $msg).Trim()) }
        return $o.Set('fixed', $msg)
    }

    hidden [RepairOutcome] Recycle([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        $size = [TempSweep]::RecycleBytes()
        if ($size -eq 0) { return $o.Set('clean', 'The Recycle Bin is already empty.') }
        try { Clear-RecycleBin -Force -ErrorAction Stop }
        catch { return $o.Set('failed', ('Windows did not empty it: ' + $_.Exception.Message)) }
        $msg = 'Emptied.'
        if ($size -gt 0) { $msg = 'Emptied (' + [Fmt]::Bytes([double]$size) + ').' }
        return $o.Set('fixed', $msg)
    }

    # Windows

    static [bool] WmiInconsistent([NativeResult]$r) {
        if ($r.Combined() -match '(?i)\binconsistent\b|not consistent') { return $true }
        return ($r.Started -and -not $r.TimedOut -and $r.ExitCode -ne 0)
    }

    hidden [RepairOutcome] Wmi([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        $tool = [NativeProc]::Sys32('wbem\winmgmt.exe')
        [void]$this.Enable('Winmgmt', 'auto', $true)
        $check = [NativeProc]::Run($tool, @('/verifyrepository'), 300)
        if (-not [Repairer]::WmiInconsistent($check)) {
            if ([CimUtil]::Query('Win32_Service').Count -gt 0) { return $o.Set('clean', 'The WMI database is consistent and answers again.') }
        }
        [EventBus]::Emit('progress', @{ text = 'Rebuilding the WMI database'; done = 0; total = 0 })
        $salvage = [NativeProc]::Run($tool, @('/salvagerepository'), 600)
        $again = [NativeProc]::Run($tool, @('/verifyrepository'), 300)
        if ([Repairer]::WmiInconsistent($again)) {
            return $o.Set('failed', ('winmgmt could not rebuild it: ' + [Fmt]::Trunc($salvage.Combined(), 160) + ' Repairing Windows system files may help; if not, Windows needs a repair install.'))
        }
        $o.Restart = $true
        return $o.Set('fixed', 'The WMI database was rebuilt. Restart Windows to finish.')
    }

    # chkdsk's exit codes: 0 no errors, 1 errors found and fixed, 2 clean-up done or needed, 3 errors that
    # need the drive offline. What to do next for each.
    static [string] DriveVerdict([int]$code) {
        switch ($code) {
            0 { return 'clean' }
            1 { return 'fixed' }
            2 { return 'schedule' }
            3 { return 'schedule' }
        }
        return 'failed'
    }

    hidden [RepairOutcome] Drive([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        $drive = [EnvUtil]::Get('SystemDrive')
        $vol = [CimUtil]::First('Win32_Volume', '', ("DriveLetter='" + $drive + "'"))
        if ($null -ne $vol -and [bool]$vol.DirtyBitSet) {
            $o.Restart = $true
            return $o.Set('scheduled', 'Windows has already marked the drive for a check: it runs during the next restart. Let it finish.')
        }
        $run = [LiveRun]::new()
        $run.Run($this.Ctx, [NativeProc]::Sys32('chkdsk.exe'), @($drive, '/scan'), 90, 'Disk check', $null, $false)
        if (-not $run.Started) { return $o.Set('failed', ('chkdsk could not be started: ' + $run.Error)) }
        if ($run.TimedOut) { return $o.Set('failed', 'chkdsk did not finish within 90 minutes, so it was stopped. Restart Windows and try again.') }
        $this.Ctx.Log.Info('chkdsk /scan exit ' + [string]$run.ExitCode + ': ' + [Fmt]::Trunc($run.Text(), 400))
        switch ([Repairer]::DriveVerdict($run.ExitCode)) {
            'clean' { return $o.Set('clean', 'No errors were found on the drive.') }
            'fixed' { return $o.Set('fixed', 'Errors were found and fixed while Windows was running.') }
            'schedule' {
                $set = [NativeProc]::Run([NativeProc]::Sys32('fsutil.exe'), @('dirty', 'set', $drive), 30)
                if (-not $set.Ok()) { return $o.Set('failed', ('chkdsk found errors it can only fix at start-up, but the repair could not be booked: ' + [Fmt]::Trunc($set.Combined(), 120))) }
                $o.Restart = $true
                return $o.Set('scheduled', 'chkdsk found errors it can only fix while Windows starts. They are fixed during the next restart, which takes longer than usual. Do not turn the PC off while it runs.')
            }
        }
        return $o.Set('failed', ('chkdsk stopped with code ' + [string]$run.ExitCode + ': ' + [Fmt]::Trunc($run.Text(), 160)))
    }

    # DISM's way of saying it could not get repair files (from Windows Update or elsewhere).
    static [bool] DismNoSource([int]$code) {
        $hex = '0x{0:X8}' -f $code
        return (@('0x800F081F', '0x800F0906', '0x800F0907', '0x800F0950', '0x800F0954') -contains $hex)
    }

    # What System File Checker did, read from the lines it wrote to CBS.log during this run.
    # 'unknown' when it left no [SR] line at all: it did not get as far as checking.
    static [string] SfcVerdict([string[]]$lines) {
        $cannot = 0
        $repaired = 0
        $checked = 0
        foreach ($l in $lines) {
            if ($l -notmatch '\[SR\]') { continue }
            $checked++
            if ($l -match '(?i)cannot repair') { $cannot++; continue }
            if ($l -match '(?i)repairing (corrupted )?file|repaired file') { $repaired++; continue }
            $m = [regex]::Match($l, '(?i)\[SR\] Repairing (\d+) ')
            if ($m.Success -and [int]$m.Groups[1].Value -gt 0) { $repaired++ }
        }
        if ($cannot -gt 0) { return 'partial' }
        if ($repaired -gt 0) { return 'fixed' }
        if ($checked -gt 0) { return 'clean' }
        return 'unknown'
    }

    hidden [string[]] CbsLinesSince([long]$offset) {
        $path = [EnvUtil]::Join([EnvUtil]::Get('SystemRoot'), 'Logs\CBS\CBS.log')
        $out = [System.Collections.Generic.List[string]]::new()
        try {
            $fs = [System.IO.FileStream]::new($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, ([System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete))
            try {
                if ($offset -lt 0 -or $offset -gt $fs.Length) { $offset = 0 }
                $max = [long]16777216
                if ($fs.Length - $offset -gt $max) { $offset = $fs.Length - $max }
                [void]$fs.Seek($offset, [System.IO.SeekOrigin]::Begin)
                $sr = [System.IO.StreamReader]::new($fs)
                while ($true) {
                    $line = $sr.ReadLine()
                    if ($null -eq $line) { break }
                    if ($line.Contains('[SR]')) { $out.Add($line) }
                }
            }
            finally { $fs.Dispose() }
        }
        catch { $this.Ctx.Log.Warn('CBS.log: ' + $_.Exception.Message) }
        return $out.ToArray()
    }

    hidden [long] CbsSize() {
        try { return [long]([System.IO.FileInfo]::new([EnvUtil]::Join([EnvUtil]::Get('SystemRoot'), 'Logs\CBS\CBS.log'))).Length } catch { return [long]-1 }
        return [long]-1   # not reached; keeps every code path returning
    }

    hidden [RepairOutcome] WinHealth([RepairInfo]$info) {
        $o = [RepairOutcome]::new($info)
        # DISM gets its repair files through Windows Update; switch the service on for the repair if it is off
        $wu = $this.Service('wuauserv')
        $wuWasOff = ($null -ne $wu -and [string]$wu.StartMode -eq 'Disabled')
        if ($wuWasOff) { [void]$this.Enable('wuauserv', 'demand', $false) }
        $dism = [LiveRun]::new()
        try {
            [EventBus]::Phase(('fix-' + $info.Id.ToLowerInvariant()), 'note', 'Part 1 of 2: DISM repairs the store of Windows files')
            $dism.Run($this.Ctx, [NativeProc]::Sys32('dism.exe'), @('/Online', '/Cleanup-Image', '/RestoreHealth'), 180, 'Windows repair (DISM)', $null, $false)
        }
        finally {
            if ($wuWasOff) { [void][NativeProc]::Run([NativeProc]::Sys32('sc.exe'), @('config', 'wuauserv', 'start=', 'disabled'), 30) }
        }
        $this.Ctx.Log.Info('DISM /RestoreHealth exit ' + [string]$dism.ExitCode + ': ' + [Fmt]::Trunc($dism.Text(), 400))
        $dismOk = ($dism.ExitCode -eq 0 -or $dism.ExitCode -eq 3010)
        $note = ''
        if (-not $dism.Started) { return $o.Set('failed', ('DISM could not be started: ' + $dism.Error)) }
        if ($dism.TimedOut) { $note = 'DISM did not finish within three hours and was stopped. ' }
        elseif ([Repairer]::DismNoSource($dism.ExitCode)) { $note = 'DISM could not download repair files from Microsoft (check the internet connection, or that Windows Update is not blocked). ' }
        elseif (-not $dismOk) { $note = 'DISM stopped with code ' + ('0x{0:X8}' -f $dism.ExitCode) + '. ' }

        [EventBus]::Phase(('fix-' + $info.Id.ToLowerInvariant()), 'note', 'Part 2 of 2: System File Checker checks every system file')
        $mark = $this.CbsSize()
        $sfc = [LiveRun]::new()
        $sfc.Run($this.Ctx, [NativeProc]::Sys32('sfc.exe'), @('/scannow'), 120, 'System File Checker (sfc)', [System.Text.Encoding]::Unicode, $false)
        $this.Ctx.Log.Info('sfc /scannow exit ' + [string]$sfc.ExitCode + ': ' + [Fmt]::Trunc($sfc.Text(), 400))
        if (-not $sfc.Started) { return $o.Set('failed', ($note + 'System File Checker could not be started: ' + $sfc.Error)) }
        $verdict = [Repairer]::SfcVerdict($this.CbsLinesSince($mark))
        $o.Restart = ($dism.ExitCode -eq 3010 -or $verdict -eq 'fixed' -or $verdict -eq 'partial')
        if ($verdict -eq 'unknown') {
            $last = ''
            if ($sfc.Lines.Count -gt 0) { $last = ' It said: ' + [Fmt]::Trunc($sfc.Lines[$sfc.Lines.Count - 1], 160) }
            $o.Restart = $true
            return $o.Set('partial', ($note + 'System File Checker did not get to check the files.' + $last + ' Restart Windows and run this repair again.'))
        }
        if ($verdict -eq 'partial') {
            return $o.Set('partial', ($note + 'Some system files could not be repaired. Restart Windows and run this repair once more; if it still fails, use Settings > System > Recovery > "Fix problems using Windows Update" (Windows 11).'))
        }
        if (-not $dismOk) {
            return $o.Set('partial', ($note + 'System File Checker finished. If problems remain, use Settings > System > Recovery > "Fix problems using Windows Update" (Windows 11).'))
        }
        if ($verdict -eq 'fixed') { return $o.Set('fixed', 'Damaged Windows files were repaired. Restart Windows to finish.') }
        if ($dism.ExitCode -eq 3010) { return $o.Set('fixed', 'The store of Windows files was repaired. Restart Windows to finish.') }
        return $o.Set('fixed', 'Windows files are checked and repaired where needed.')
    }

    # Office

    hidden [bool] OfficeBusy([datetime]$since) {
        foreach ($p in [CimUtil]::Query('Win32_Process', '', "Name='OfficeClickToRun.exe' OR Name='OfficeC2RClient.exe'")) {
            $cmd = [string]$p.CommandLine
            if ([string]$p.Name -ieq 'OfficeC2RClient.exe') { return $true }
            if ($cmd -match '(?i)scenario=') { return $true }
        }
        $log = [SetupLog]::Newest([SetupLog]::Dirs(''), $since, '')
        if ($log) {
            try { if (([datetime]::Now - [System.IO.File]::GetLastWriteTime($log)).TotalSeconds -lt 60) { return $true } } catch { }
        }
        return $false
    }

    hidden [RepairOutcome] OfficeRepair([RepairInfo]$info, [string]$kind, [int]$maxMinutes) {
        $o = [RepairOutcome]::new($info)
        $state = [OfficeState]::new($this.Ctx)
        $state.Refresh()
        $exe = [EnvUtil]::Join([EnvUtil]::Get('CommonProgramFiles'), 'Microsoft Shared\ClickToRun\OfficeClickToRun.exe')
        if ($state.C2RProducts.Count -eq 0 -or -not [System.IO.File]::Exists($exe)) {
            return $o.Set('failed', 'Office''s own repair tool is not on this PC (Office is missing or badly damaged). Use "Fix Office for me" instead.')
        }
        $platform = [string]$state.C2RPlatform
        if ($platform -notmatch '^(?i)(x64|x86|arm64)$') { $platform = 'x64'; if (-not [Environment]::Is64BitOperatingSystem) { $platform = 'x86' } }
        $culture = [string]$state.C2RCulture
        if ($culture -notmatch '^[A-Za-z]{2,3}(-[A-Za-z0-9]{2,8}){0,2}$') { $culture = 'en-us' }
        $open = [ProcUtil]::Friendly([ProcUtil]::Running([ProcUtil]::AppNames()))
        if ($open.Length -gt 0) { $this.Say('Closing the open Office apps first: ' + ($open -join ', ')) }
        $argv = @('scenario=Repair', ('platform=' + $platform.ToLowerInvariant()), ('culture=' + $culture.ToLowerInvariant()), ('RepairType=' + $kind), 'forceappshutdown=True', 'DisplayLevel=False')
        $start = [datetime]::Now
        $p = $null
        try {
            $psi = New-Object System.Diagnostics.ProcessStartInfo
            $psi.FileName = $exe
            $psi.Arguments = ($argv -join ' ')
            $psi.UseShellExecute = $false
            $psi.CreateNoWindow = $true
            $p = [System.Diagnostics.Process]::Start($psi)
        }
        catch { return $o.Set('failed', ('Office''s repair tool could not be started: ' + $_.Exception.Message)) }
        $label = 'Office Quick Repair'
        if ($kind -eq 'FullRepair') { $label = 'Office Online Repair' }
        $quietSince = [datetime]::MinValue
        $stopNoted = $false
        while ($true) {
            $secs = ([datetime]::Now - $start).TotalSeconds
            if ($secs -gt $maxMinutes * 60) {
                if ($null -ne $p) { $p.Dispose() }
                return $o.Set('failed', ($label + ' was still not finished after ' + [string]$maxMinutes + ' minutes. Restart Windows and check Office; run the repair again if needed.'))
            }
            if ($this.Ctx.Cancelled() -and -not $stopNoted) {
                $stopNoted = $true
                [Ui]::Warn('Stop was pressed: Microsoft''s repair is left to finish (stopping it half way would damage Office).')
            }
            $busy = ($null -ne $p -and -not $p.HasExited) -or $this.OfficeBusy($start.AddMinutes(-1))
            if ($busy) { $quietSince = [datetime]::MinValue }
            else {
                if ($quietSince -eq [datetime]::MinValue) { $quietSince = [datetime]::Now }
                if (([datetime]::Now - $quietSince).TotalSeconds -ge 45) { break }
            }
            $text = $label + ': working, ' + [Fmt]::Dur($secs)
            [EventBus]::Emit('pulse', @{ label = $label; state = 'Busy'; text = 'Microsoft''s repair is working'; why = 'Office''s repair tool is running'; elapsed = [Math]::Round($secs, 0); bytes = 0; files = 0; rate = 0; io = 0; idle = 0; procs = 1 })
            [Ui]::Progress($text)
            Start-Sleep -Seconds 3
        }
        [Ui]::EndProgress()
        if ($null -ne $p) { $p.Dispose() }
        $state.Refresh()
        $this.Ctx.Log.Info('after ' + $label + ': last scenario ' + $state.LastScenario + ' / ' + $state.LastScenarioResult)
        if ($state.LastScenario -match '(?i)repair' -and $state.LastScenarioResult -match '(?i)fail|error|cancel') {
            return $o.Set('failed', ($label + ' reported: ' + $state.LastScenarioResult + '. Restart Windows and try once more; if it fails again, use "Fix Office for me".'))
        }
        if (-not $state.IsInstalled()) { return $o.Set('failed', ($label + ' finished, but the Office apps are not there now. Use "Fix Office for me" to install them again.')) }
        if ($kind -eq 'FullRepair') { return $o.Set('fixed', 'Office was reinstalled by Microsoft''s repair. Open Word or Excel; sign in again if it asks.') }
        return $o.Set('fixed', 'Office''s files were checked and repaired. Open Word or Excel to try it.')
    }
}
