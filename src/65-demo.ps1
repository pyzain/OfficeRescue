# Plays a scripted run without touching the system. It speaks exactly the same events as the real engine,
# so the window (and the tests) can show what every situation looks like before it ever happens to someone.
class DemoEngine {
    [Ctx] $Ctx
    [double] $Elapsed = 0
    [long] $Bytes = 0
    [double] $LastSign = 0
    [double] $LastData = 0
    [string] $Label = ''

    DemoEngine([Ctx]$ctx) { $this.Ctx = $ctx }

    hidden [void] Nap([int]$ms) {
        if (-not $this.Ctx.DemoFast) { Start-Sleep -Milliseconds $ms }
    }

    hidden [void] Tick([string]$why, [double]$rate, [double]$io, [double]$dt) {
        if ($this.Ctx.Cancelled()) { throw [System.OperationCanceledException]::new('The demo was stopped.') }
        $this.Elapsed += $dt
        $this.Bytes += [long]($rate * $dt)
        if ($rate -gt 0) { $this.LastData = $this.Elapsed; $this.LastSign = $this.Elapsed }
        elseif ($io -ge 65536) { $this.LastSign = $this.Elapsed }
        $idle = $this.Elapsed - $this.LastSign
        $state = 'Waiting'
        if ($idle -le 30) { $state = 'Busy' }
        if (($this.Elapsed - $this.LastData) -le 30) { $state = 'Active' }
        if ($idle -gt 120) { $state = 'Quiet' }
        $text = [Pulse]::Label([PulseState]$state)
        [EventBus]::Emit('pulse', @{
                label = $this.Label
                state = $state
                text = $text
                why = $why
                elapsed = [int]$this.Elapsed
                bytes = $this.Bytes
                files = [int]($this.Bytes / 150000000)
                rate = [int]$rate
                io = [int]$io
                idle = [int]$idle
                procs = 2
            })
        $line = $this.Label + ': ' + [Fmt]::Dur($this.Elapsed) + ' | ' + $text
        if ($this.Bytes -gt 0) { $line = $line + ' | ' + [Fmt]::Bytes([double]$this.Bytes) }
        $line = $line + ' | last sign ' + [Fmt]::Dur($idle) + ' ago'
        [Ui]::Progress($line)
        $this.Nap(300)
    }

    hidden [void] Section([string]$label) {
        [Ui]::EndProgress()
        $this.Label = $label
        $this.Elapsed = 0
        $this.Bytes = 0
        $this.LastSign = 0
        $this.LastData = 0
    }

    hidden [void] Finding([string]$id, [string]$sev, [string]$title, [string]$detail, [string]$fix, [bool]$blocking) {
        [EventBus]::Emit('finding', @{ id = $id; severity = $sev; title = $title; detail = $detail; fix = $fix; blocking = $blocking })
        if ($sev -eq 'Fail' -or $sev -eq 'Critical') { [Ui]::Fail($id + '  ' + $title) } else { [Ui]::Warn($id + '  ' + $title) }
    }

    hidden [void] Preflight([bool]$oldOffice) {
        [EventBus]::Phase('preflight', 'start', 'Checking this PC before changing anything')
        [Ui]::Step('Preflight checks (demo)')
        $this.Nap(700)
        if ($oldOffice) { $this.Finding('OFFICE.PRESENT', 'Warn', 'An older Office is installed', 'Click-to-Run 16.0 is registered.', 'It will be removed first.', $false) }
        $this.Nap(500)
    }

    hidden [void] Clean() {
        [EventBus]::Phase('preflight', 'ok', 'Nothing in the way')
        [EventBus]::Phase('clean', 'start', 'Step 1 of 3: official removal (Office Deployment Tool)')
        [Ui]::Choice('Restore point: made before Office was removed ("OfficeRescue: before Office removal").')
        [Ui]::Step('Step 1 of 3: official removal with the Office Deployment Tool')
        $this.Section('Office removal (ODT)')
        for ($i = 0; $i -lt 8; $i++) { $this.Tick('files are being written', 400000, 800000, 5) }
        [Ui]::Ok('Office Deployment Tool finished the removal.')
        [Ui]::Ok('Clean slate: no Office traces left.')
        [Ui]::Choice('Leftovers: none. Microsoft''s own tools removed everything.')
        [EventBus]::Phase('clean', 'ok', 'Done')
    }

    hidden [void] Download([double]$stopAtBytes, [bool]$quietAfter) {
        [EventBus]::Phase('download', 'start', 'Downloading from Microsoft')
        [Ui]::Step('Downloading Office from Microsoft (setup.exe /download)')
        $this.Section('Download')
        $guard = 0
        while ($this.Bytes -lt $stopAtBytes -and $guard -lt 400) {
            $guard++
            $this.Tick('files are being written', 22000000, 400000, 5)
        }
        if ($quietAfter) { return }
        [Ui]::EndProgress()
        [Ui]::Ok('Downloaded ' + [Fmt]::Bytes([double]$this.Bytes))
        [EventBus]::Phase('download', 'ok', ('Downloaded ' + [Fmt]::Bytes([double]$this.Bytes)))
    }

    hidden [void] Install() {
        [EventBus]::Phase('install', 'start', 'Installing')
        [Ui]::Step('Installing from the downloaded files (setup.exe /configure)')
        $this.Section('Install')
        for ($i = 0; $i -lt 14; $i++) { $this.Tick('setup is reading and checking files', 0, 6000000, 10) }
        for ($i = 0; $i -lt 24; $i++) { $this.Tick('files are being written', 9000000, 3000000, 10) }
        [Ui]::EndProgress()
        [EventBus]::Phase('install', 'ok', 'Installed')
    }

    hidden [int] Success() {
        $this.Preflight($true)
        $this.Clean()
        $this.Download(3600000000, $false)
        $this.Install()
        [EventBus]::Phase('verify', 'start', 'Checking the installed apps')
        [Ui]::Ok('Word: installed, version 16.0.18000.20000')
        [Ui]::Ok('Excel: installed, version 16.0.18000.20000')
        [Ui]::Ok('PowerPoint: installed, version 16.0.18000.20000')
        [EventBus]::Phase('verify', 'ok', 'Everything expected is installed')
        $this.Ctx.ResultMessage = 'Office is installed (this was a demo: nothing on your PC was changed).'
        return [int][ExitCode]::Success
    }

    # No sign of life at all: the monitor probes and names the cause.
    hidden [void] GoQuiet([Cause[]]$causes, [string]$phaseId) {
        $guard = 0
        while (($this.Elapsed - $this.LastSign) -le 125 -and $guard -lt 80) {
            $guard++
            $this.Tick('no sign of activity', 0, 0, 5)
        }
        [Ui]::EndProgress()
        [Ui]::Warn('Nothing has changed for a while. Looking for the reason...')
        $this.Nap(900)
        [FailureAnalyzer]::Publish($causes)
        for ($i = 0; $i -lt 4; $i++) { $this.Tick('no sign of activity', 0, 0, 5) }
        [Ui]::EndProgress()
        $top = $causes[0]
        $msg = $top.Title + '. ' + $top.Detail + ' ' + $top.Fix
        [Ui]::Fail('Download failed: no sign of activity, stopped by the tool')
        [EventBus]::Phase($phaseId, 'fail', 'Stopped: no sign of activity')
        $this.Ctx.ResultMessage = $msg
    }

    hidden [int] Quiet() {
        $this.Preflight($false)
        [EventBus]::Phase('preflight', 'ok', 'Nothing in the way')
        [EventBus]::Phase('clean', 'skip', 'No old Office found')
        $this.Download(2100000000, $true)
        $c = [Cause]::new('SECURITY.BLOCK', 3, 'Segurazo is blocking the installer', 'Segurazo is running and Windows does not list it as an antivirus, so most tools cannot see it. It protects itself from being stopped, even by an administrator. It holds Office installer files open right now.', 'Uninstall Segurazo with its own uninstaller or from Settings > Apps, restart Windows, then run OfficeRescue again. Stopping it from Task Manager does not work for self-protected software.')
        $c.NoRetry = $true
        $this.GoQuiet([Cause[]]@($c), 'download')
        return [int][ExitCode]::Failed
    }

    hidden [int] DiskErrors() {
        $this.Preflight($false)
        [EventBus]::Phase('preflight', 'ok', 'Nothing in the way')
        [EventBus]::Phase('clean', 'skip', 'No old Office found')
        $this.Download(1200000000, $true)
        [Ui]::Warn('Windows logged new disk errors while this was running.')
        $c = [Cause]::new('DISK.ERRORS', 3, 'Windows logged disk errors while this was running', '4 disk or file-system error event(s) appeared since the run started, for example: 14:52:08  disk 153: The IO operation at logical block address 0x1a2b3c4 for Disk 0 was retried. This points at the drive, its cable or its controller, not at the network or at Office.', 'Back up your important files now. Run "chkdsk C: /scan" and check the drive health in the report (SMART). If the system drive is the faulty one, replace it; if only the work folder drive is faulty, choose another drive for the work folder.')
        $c.NoRetry = $true
        $this.GoQuiet([Cause[]]@($c), 'download')
        return [int][ExitCode]::Failed
    }

    hidden [int] Locked() {
        [EventBus]::Phase('preflight', 'start', 'Checking this PC before changing anything')
        [Ui]::Step('Preflight checks (demo)')
        $this.Nap(800)
        $this.Finding('SEC.AV.UNWANTED', 'Fail', 'Segurazo is installed and will most likely block the install', 'Segurazo is running and Windows does not list it as an antivirus. It protects itself from being stopped, even by an administrator.', 'Uninstall it with its own uninstaller (tick both boxes), restart Windows, then run OfficeRescue again.', $true)
        $this.Finding('SVC.MSI.DISABLED', 'Critical', 'Windows Installer service is disabled', 'Office setup needs it.', 'Set the "Windows Installer" service start type to Manual.', $true)
        $this.Nap(500)
        [EventBus]::Phase('preflight', 'fail', '2 problems block the install')
        $found = [Finding]::new('SVC.MSI.DISABLED', 'Services', [Severity]::Critical, 'Windows Installer service is disabled', '', '', $true)
        [RepairCatalog]::Publish($this.Ctx, [RepairCatalog]::Offers([object[]]@($found), '', 'Auto', $false, -1, -1))
        [EventBus]::Emit('health', @{ office = 'none'; blockers = 2 })
        $this.Ctx.ResultMessage = 'Nothing was changed. 2 problems would stop the install: Segurazo is installed and will most likely block the install, and the Windows Installer service is disabled. OfficeRescue can fix the second one for you; Segurazo must be uninstalled with its own uninstaller.'
        return [int][ExitCode]::Failed
    }

    # A repair run: what "Fix the ticked problems" looks like.
    hidden [void] DemoFix([string]$id, [string]$state, [string]$message, [bool]$restart, [int]$steps) {
        $info = [RepairCatalog]::Find($id)
        $phase = 'fix-' + $id.ToLowerInvariant()
        [EventBus]::Phase($phase, 'start', $info.Time)
        [Ui]::Step($info.Title + ' (demo)')
        for ($i = 1; $i -le $steps; $i++) {
            if ($this.Ctx.Cancelled()) { throw [System.OperationCanceledException]::new('The demo was stopped.') }
            $pct = [int](100 * $i / $steps)
            [EventBus]::Emit('progress', @{ text = ($info.Title + ': ' + [string]$pct + '%'); done = $pct; total = 100 })
            [Ui]::Progress($info.Title + ': ' + [string]$pct + '%')
            $this.Nap(400)
        }
        [Ui]::EndProgress()
        [EventBus]::Phase($phase, 'ok', $message)
        [EventBus]::Emit('fixed', @{ id = $id; title = $info.Title; state = $state; message = $message; restart = $restart })
        [Ui]::Ok($info.Title + ': ' + $message)
    }

    hidden [int] Fixes() {
        $plan = [System.Collections.Generic.List[string]]::new()
        foreach ($id in @('SERVICES', 'SPACE', 'WINHEALTH')) { $plan.Add('fix-' + $id.ToLowerInvariant() + '|' + ([RepairCatalog]::Find($id)).Title) }
        [EventBus]::Plan($plan.ToArray())
        $this.DemoFix('SERVICES', 'fixed', 'Turned back on: Windows Installer.', $false, 3)
        $this.DemoFix('SPACE', 'fixed', 'Freed 3.4 GB. 41.2 GB is free on C: now.', $false, 8)
        $this.DemoFix('WINHEALTH', 'fixed', 'Damaged Windows files were repaired. Restart Windows to finish.', $true, 30)
        [EventBus]::Emit('health', @{ office = 'none'; blockers = 0 })
        $this.Ctx.ResultMessage = 'All done: 3 repair(s) finished. Restart Windows to finish. (This was a demo: nothing on your PC was changed.)'
        return [int][ExitCode]::RestartNeeded
    }

    [int] Run() {
        [Ui]::Line('  DEMO: this is a scripted run. Nothing on this PC is changed.', 'Yellow')
        $code = [int][ExitCode]::Failed
        try {
            switch ($this.Ctx.Demo) {
                'Success' { $code = $this.Success() }
                'Quiet' { $code = $this.Quiet() }
                'DiskErrors' { $code = $this.DiskErrors() }
                'Locked' { $code = $this.Locked() }
                'Fixes' { $code = $this.Fixes() }
            }
        }
        catch [System.OperationCanceledException] {
            [Ui]::EndProgress()
            [Ui]::Warn('Stopped.')
            $this.Ctx.ResultMessage = 'Stopped. Nothing was changed.'
            $code = [int][ExitCode]::Cancelled
        }
        return $code
    }
}
