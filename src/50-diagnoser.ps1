class Hypothesis {
    [string] $Id = ''
    [string] $Title = ''
    [int] $Score = 0
    [string[]] $Evidence = @()
    [string] $Plan = ''

    # The score only orders the list. People get words, because a sum of weights is not a probability.
    [string] Strength() {
        if ($this.Score -ge 60) { return 'strong evidence' }
        if ($this.Score -ge 40) { return 'likely' }
        return 'possible'
    }
}

# A hypothesis is a named bundle of "finding-id prefix = weight" rules.
class HypothesisRule {
    [string] $Id
    [string] $Title
    [string] $Plan
    [string[]] $Rules

    HypothesisRule([string]$id, [string]$title, [string]$plan, [string[]]$rules) {
        $this.Id = $id
        $this.Title = $title
        $this.Plan = $plan
        $this.Rules = $rules
    }
}

class Diagnoser {
    [Ctx] $Ctx
    [OfficeState] $State

    Diagnoser([Ctx]$ctx, [OfficeState]$state) {
        $this.Ctx = $ctx
        $this.State = $state
    }

    # Order matters: cheap and decisive checks first, slow ones last.
    [object[]] Build([bool]$quickOnly) {
        $c = $this.Ctx
        $all = [System.Collections.Generic.List[object]]::new()
        $all.Add([EnvCheck]::new($c))
        $all.Add([OsCheck]::new($c))
        $all.Add([HardwareCheck]::new($c))
        $all.Add([PendingCheck]::new($c))
        $all.Add([ServicesCheck]::new($c))
        $all.Add([SecurityCheck]::new($c))
        $all.Add([PowerCheck]::new($c))
        $all.Add([TempCheck]::new($c))
        $all.Add([NetCheck]::new($c))
        $all.Add([OfficeCheck]::new($c, $this.State))
        $all.Add([OfficeLogCheck]::new($c))
        $all.Add([EventCheck]::new($c))
        $all.Add([PerfCheck]::new($c))
        $all.Add([IntegrityCheck]::new($c))
        $all.Add([DiskSpeedCheck]::new($c))
        $picked = [System.Collections.Generic.List[object]]::new()
        foreach ($k in $all) {
            if ((-not $quickOnly) -or $k.Quick) { $picked.Add($k) }
        }
        return $picked.ToArray()
    }

    [void] Run([bool]$quickOnly) {
        $list = $this.Build($quickOnly)
        $i = 0
        foreach ($k in $list) {
            [EventBus]::Emit('progress', @{ text = ('Checking: ' + $k.Title); done = $i; total = $list.Length })
            $i++
            $k.Execute()
        }
        [EventBus]::Emit('progress', @{ text = 'All checks are done'; done = $list.Length; total = $list.Length })
    }

    hidden [object[]] Rules() {
        $r = [System.Collections.Generic.List[object]]::new()
        $r.Add([HypothesisRule]::new('H-REMNANTS',
                'Broken or leftover Office registrations (explains a dead uninstall and many 30015-xx failures)',
                'Run -Mode Clean (official Office Deployment Tool removal, then Microsoft''s Support and Recovery Assistant scrubber if anything is left), restart, then -Mode Install.',
                [string[]]@('OFFICE.ARP.BROKEN=40', 'OFFICE.C2R.CLIENT.MISSING=40', 'OFFICE.C2R.SVC=35', 'OFFICE.MIXED=30', 'OFFICE.MSI.ORPHAN=25', 'OFFICE.C2R.LASTFAIL=20', 'EVT.C2RSVC=15', 'OFFICE.UPDATEURL=15', 'OFFICE.APPX=10')))
        $r.Add([HypothesisRule]::new('H-HARDWARE',
                'Possible hardware or resource trouble (disk, memory, heat, a slow drive). Old events in the log are only a hint, not proof that this is why the install fails.',
                'Back up important files first if any disk, SMART, WHEA or blue-screen finding is present. Software cannot fix hardware faults: test RAM, check the drive, clean the fans. For a merely slow PC run the install with -Silent, close everything else and allow a few hours.',
                [string[]]@('HW.DISK.HEALTH=50', 'HW.DISK.SMART=50', 'HW.DISK.SPEED=40', 'EVT.WHEA=30', 'EVT.DISKIO=25', 'EVT.DISKRETRY=10', 'EVT.BUGCHECK=20', 'PERF.DISK=20', 'PERF.MEM=20', 'HW.RAM.LOW=25', 'HW.DISK.HDD=15', 'HW.TEMP.HIGH=15', 'HW.VOLUME.DIRTY=20', 'EVT.NTFS=20', 'EVT.KERNELPOWER=8', 'PERF.CPU=10')))
        $r.Add([HypothesisRule]::new('H-BUSY',
                'Windows Installer or Windows Update is busy, or a restart is pending',
                'Do a real restart (not Shut down with Fast Startup), let Windows Update finish, then re-run.',
                [string[]]@('PEND.REBOOT=50', 'PEND.MSIEXEC=45', 'PEND.FILERENAME=30', 'PEND.SERVICING=35', 'SVC.MSI=40', 'LOG.HR.80070652=35')))
        $r.Add([HypothesisRule]::new('H-NETWORK',
                'Network, proxy, DNS, TLS or clock problem while Office downloads its files',
                'Use -Mode Install: it downloads with the Office Deployment Tool first and installs from disk, so a weak connection or proxy cannot stall the configuring phase. Fix the clock, proxy, hosts file or VPN first if they are flagged.',
                [string[]]@('NET.NOINTERNET=50', 'NET.HOSTS.BLOCK=45', 'NET.TLS12=45', 'NET.CLOCK=40', 'NET.DNS=40', 'NET.TCP=40', 'NET.TLS=35', 'NET.PROXY.DEAD=35', 'LOG.HR.80072E=30', 'LOG.HR.800B01=30', 'NET.VPN=15', 'NET.HOSTS.MAP=15')))
        $r.Add([HypothesisRule]::new('H-SECURITY',
                'Security software or policy is interfering with setup',
                'Remove unwanted security software with its own uninstaller; pause a real antivirus (or exclude the work folder and the Office folders) for the duration of the install, then turn it back on. Remove or relax any Windows Installer or AppLocker policy that blocks setup.',
                [string[]]@('SEC.AV.UNWANTED=70', 'SEC.POLICY.DISABLEMSI=55', 'SEC.AV.SELFPROTECT=45', 'SEC.AV.UNREGISTERED=40', 'SEC.AV.THIRDPARTY=30', 'LOG.HR.80070005=25', 'LOG.HR.80070020=20', 'SEC.APPLOCKER=15', 'SEC.SAC=15')))
        $r.Add([HypothesisRule]::new('H-SPACE',
                'Not enough free disk space',
                'Free at least 10 GB on the system drive (or use -WorkDir on a roomier drive) and remove NTFS compression from the volume.',
                [string[]]@('HW.DISK.LOW=60', 'LOG.HR.80070070=40', 'HW.VOLUME.COMPRESSED=25', 'FS.TEMP.SPACE=20')))
        $r.Add([HypothesisRule]::new('H-PLATFORM',
                'Windows itself is unsuitable or damaged',
                'Fix the Windows side first: leave S mode, update Windows, repair WMI or the component store (the findings name the exact commands).',
                [string[]]@('OS.TOOOLD=60', 'OS.SMODE=60', 'INT.DISM=35', 'INT.WMI=30', 'INT.SFC=30', 'SVC.WMI=20', 'FS.TEMP=40', 'ENV.ZIPPATH=60')))
        return $r.ToArray()
    }

    [object[]] Hypotheses() {
        $out = [System.Collections.Generic.List[object]]::new()
        $findings = $this.Ctx.Report.Findings
        foreach ($rule in $this.Rules()) {
            $score = 0
            $ev = [System.Collections.Generic.List[string]]::new()
            foreach ($spec in $rule.Rules) {
                $eq = $spec.LastIndexOf('=')
                $prefix = $spec.Substring(0, $eq)
                $pts = [int]$spec.Substring($eq + 1)
                foreach ($f in $findings) {
                    if ([int]$f.Severity -ge 2 -and $f.Id.StartsWith($prefix, [System.StringComparison]::Ordinal)) {
                        $score += $pts
                        $ev.Add($f.Id + ': ' + $f.Title)
                        break
                    }
                }
            }
            if ($score -ge 15) {
                if ($score -gt 95) { $score = 95 }
                $h = [Hypothesis]::new()
                $h.Id = $rule.Id
                $h.Title = $rule.Title
                $h.Score = $score
                $h.Evidence = $ev.ToArray()
                $h.Plan = $rule.Plan
                $out.Add($h)
            }
        }
        $sorted = @($out | Sort-Object -Property Score -Descending)
        return $sorted
    }

    # 'healthy' (installed and nothing wrong with it that needs a reinstall), 'broken' (damaged or half
    # removed) or 'none' (no trace of Office at all). Problems a repair can fix without a reinstall, such as a
    # disabled service or an old update source, do not make an Office broken.
    static [string] Health([OfficeState]$s, [Report]$rep) {
        if (-not $s.HasOffice()) { return 'none' }
        $fatal = @('OFFICE.ARP.BROKEN', 'OFFICE.C2R.CLIENT.MISSING', 'OFFICE.C2R.SVC.MISSING', 'OFFICE.MSI.ORPHAN', 'OFFICE.MIXED')
        foreach ($f in $rep.Findings) {
            if ([int]$f.Severity -ge 2 -and ($fatal -contains $f.Id)) { return 'broken' }
        }
        if (-not $s.IsInstalled()) { return 'broken' }
        if ($s.C2RProducts.Count -gt 0 -and ((-not $s.ClientExeExists) -or (-not $s.SvcExists))) { return 'broken' }
        if ($s.C2RProducts.Count -eq 0 -and (-not $s.HasMsiOffice())) { return 'broken' }
        return 'healthy'
    }

    [string] OfficeHealth() { return [Diagnoser]::Health($this.State, $this.Ctx.Report) }

    # One plain sentence telling the person what to do next. $fixable: how many repairs OfficeRescue offers.
    [string] Recommend([object[]]$hyps, [int]$fixable) { return $this.Recommend($hyps, $fixable, 0) }

    # $fixable: repairs ticked because a problem asks for them; $optional: the unticked, optional ones.
    [string] Recommend([object[]]$hyps, [int]$fixable, [int]$optional) {
        $hw = 0
        foreach ($h in $hyps) { if ($h.Id -eq 'H-HARDWARE') { $hw = [int]$h.Score } }
        $tail = ''
        if ($hw -ge 40) { $tail = ' Disk or hardware warnings are present: back up important files before doing anything heavy.' }
        $offer = ''
        if ($fixable -gt 0) { $offer = ' OfficeRescue can fix ' + [string]$fixable + ' problem(s) for you: see "What OfficeRescue can fix" (in the window: tick them and press "Fix the ticked problems").' }
        elseif ($optional -gt 0) { $offer = ' Nothing needs fixing, but "What OfficeRescue can fix" lists ' + [string]$optional + ' optional fix(es), such as freeing disk space.' }
        $blockers = $this.Ctx.Report.Blockers()
        if ($blockers.Count -gt 0) {
            return ('Fix the ' + [string]$blockers.Count + ' problem(s) marked [blocks install] first, then check this PC again. Installing now would most likely fail the same way.' + $offer + $tail)
        }
        switch ($this.OfficeHealth()) {
            'healthy' {
                return ('Office is installed and looks healthy, so there is nothing to reinstall. If an Office app crashes or will not open, choose "Check and repair my Office" (or -Mode Verify).' + $offer + $tail)
            }
            'broken' {
                return ('Office on this PC is damaged or half removed. Choose "Fix Office for me" (or -Mode Auto): it removes it the official way, then installs the apps you choose.' + $offer + $tail)
            }
        }
        return ('No Office is installed. Choose "Fix Office for me" (or -Mode Auto) to install it.' + $offer + $tail)
    }

    [string] Recommend([object[]]$hyps) { return $this.Recommend($hyps, 0) }
}
