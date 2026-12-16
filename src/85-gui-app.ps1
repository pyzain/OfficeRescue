# Opens the window and keeps it alive: one window per user session, a timer that drives the controller,
# and a safety net so a mistake in drawing can never take the running work down with it.
class GuiApp {
    [Ctx] $Ctx
    [WpfView] $View = $null
    [GuiController] $Controller = $null
    [object] $Timer = $null
    [object] $Lock = $null
    [int] $TickFaults = 0

    GuiApp([Ctx]$ctx) {
        $this.Ctx = $ctx
    }

    # Only one window per Windows session. A second copy started by "Restart as administrator" waits a few
    # seconds for the first one to close before it gives up.
    hidden [object] TakeWindowLock() {
        try {
            $m = New-Object System.Threading.Mutex($false, 'Local\OfficeRescue.Window')
            $got = $false
            try { $got = $m.WaitOne(8000) }
            catch [System.Threading.AbandonedMutexException] { $got = $true }
            if ($got) { return $m }
            $m.Dispose()
            return $null
        }
        catch { return [object]'none' }
        return [object]'none'   # not reached; keeps every code path returning
    }

    hidden [void] ReleaseWindowLock() {
        if ($this.Lock -is [System.Threading.Mutex]) {
            try { $this.Lock.ReleaseMutex() } catch { }
            try { $this.Lock.Dispose() } catch { }
        }
        $this.Lock = $null
    }

    [void] OnTick() {
        try {
            $this.Controller.Tick([datetime]::Now)
            $this.TickFaults = 0
        }
        catch {
            $this.TickFaults = $this.TickFaults + 1
            try { $this.View.Fault('Updating the window failed: ' + $_.Exception.Message) } catch { }
            if ($this.TickFaults -ge 30 -and $null -ne $this.Timer) {
                try { $this.Timer.Stop() } catch { }
                try { $this.View.Notify('The window stopped updating', 'The work itself is still running. Close this window and start OfficeRescue again to see it.') } catch { }
            }
        }
    }

    [int] Run() {
        $script = [string]$this.Ctx.ScriptPath
        if ([string]::IsNullOrEmpty($script) -or -not [System.IO.File]::Exists($script)) {
            throw 'OfficeRescue must be started from its .ps1 file: the window runs a second copy of the file as its engine.'
        }
        if (-not [WpfKit]::Load()) { throw ('The window toolkit (WPF) could not be loaded: ' + [WpfKit]::LoadError) }
        # before any window exists, so every window of this process gets OfficeRescue's own taskbar button
        if (-not [TaskbarIdentity]::ForProcess()) { $this.Ctx.Log.Warn('taskbar identity (process): ' + [TaskbarIdentity]::LastError) }
        $this.Lock = $this.TakeWindowLock()
        if ($null -eq $this.Lock) {
            $mb = [WpfKit]::TypeOf('System.Windows.MessageBox')
            [void]$mb::Show('OfficeRescue is already open. Look for its window in the taskbar.', 'OfficeRescue', 'OK', 'Information')
            return [int][ExitCode]::Success
        }
        try {
            $win = [WpfView]::new($this.Ctx)
            $win.Build()
            if (-not [TaskbarIdentity]::ForWindow($win.Win, $script)) { $this.Ctx.Log.Warn('taskbar identity (window): ' + [TaskbarIdentity]::LastError) }
            $ctl = [GuiController]::new($this.Ctx, $win, $script)
            $win.Attach($ctl)
            $this.View = $win
            $this.Controller = $ctl

            $self = $this
            $clock = New-Object System.Windows.Threading.DispatcherTimer
            $clock.Interval = [TimeSpan]::FromMilliseconds(100)
            $tick = { param($sender, $e) $self.OnTick() }.GetNewClosure()
            $clock.Add_Tick($tick)
            $this.Timer = $clock

            $unhandled = {
                param($sender, $e)
                try { $self.View.Fault([string]$e.Exception.Message) } catch { }
                $e.Handled = $true
            }.GetNewClosure()
            $win.Win.Dispatcher.Add_UnhandledException($unhandled)

            $win.ShowHome()
            $clock.Start()
            # the console only exists to catch a start-up failure: once the window is built it is no longer needed
            if ($this.Ctx.HideConsole) { [void][NativeProbe]::ShowConsole($false) }
            [void]$win.Win.ShowDialog()
            return [int][ExitCode]::Success
        }
        finally {
            try { if ($null -ne $this.Timer) { $this.Timer.Stop() } } catch { }
            try { if ($null -ne $this.Controller) { $this.Controller.Dispose() } } catch { }
            $this.ReleaseWindowLock()
        }
        return [int][ExitCode]::Success   # not reached; keeps every code path returning
    }
}

# A window that never asks and never blocks: used by GuiCheck, which plays scripted runs through it.
class CheckView : WpfView {
    [System.Collections.Generic.List[string]] $Notes

    CheckView([Ctx]$ctx) : base($ctx) {
        $this.Notes = [System.Collections.Generic.List[string]]::new()
    }

    [bool] Confirm([string]$title, [string]$text, [string]$yes, [string]$no) {
        $this.Notes.Add('asked: ' + $title)
        return $true
    }

    [void] Notify([string]$title, [string]$text) {
        $this.Notes.Add('told: ' + $title + ' - ' + $text)
    }
}

# -Mode GuiCheck: builds the window without showing it, plays scripted runs through the real engine and
# window code, saves a picture of every page and says what worked. Nothing on the PC is changed.
class GuiCheck {
    [Ctx] $Ctx
    [System.Collections.Generic.List[string]] $Lines
    [int] $Passed = 0
    [int] $Failed = 0
    [string] $Folder = ''

    GuiCheck([Ctx]$ctx) {
        $this.Ctx = $ctx
        $this.Lines = [System.Collections.Generic.List[string]]::new()
    }

    hidden [void] Say([string]$line) {
        $this.Lines.Add($line)
        [Ui]::Line($line, 'Gray')
    }

    hidden [void] Expect([bool]$cond, [string]$what, [string]$why) {
        if ($cond) { $this.Passed = $this.Passed + 1; $this.Say('  ok    ' + $what) }
        else { $this.Failed = $this.Failed + 1; $this.Say('  FAIL  ' + $what + '  -  ' + $why) }
    }

    hidden [void] Picture([CheckView]$view, [string]$name) {
        $path = [EnvUtil]::Join($this.Folder, $name + '.png')
        $err = $view.Snapshot($path, 1020.0, 720.0)
        $this.Expect(($err.Length -eq 0 -and [System.IO.File]::Exists($path)), ('picture ' + $name + '.png'), $err)
    }

    hidden [bool] Play([CheckView]$view, [GuiController]$ctl, [string]$scenario, [bool]$fast, [int]$seconds) {
        $o = [LaunchOptions]::new()
        $o.Action = 'Auto'
        if ($scenario -eq 'Fixes') { $o.Action = 'Repair' }
        $o.Demo = $scenario
        $o.DemoFast = $fast
        $started = $ctl.Launch($o, [datetime]::Now)
        $this.Expect($started, ('demo "' + $scenario + '" starts'), 'the engine could not be started')
        if (-not $started) { return $false }
        $until = [datetime]::Now.AddSeconds($seconds)
        while ($ctl.Running() -and [datetime]::Now -lt $until) {
            $ctl.Tick([datetime]::Now)
            Start-Sleep -Milliseconds 100
        }
        return $true
    }

    hidden [void] RunScenario([CheckView]$view, [GuiController]$ctl, [string]$scenario) {
        $this.Say('')
        $this.Say('Scenario: ' + $scenario)
        if (-not $this.Play($view, $ctl, $scenario, $true, 90)) { return }
        $m = $ctl.Model
        $this.Expect($m.Finished, 'the run ends by itself', 'it was still running after 90 seconds')
        $this.Expect($m.Steps.Count -gt 0, 'the step list is filled', 'no plan event arrived')
        $this.Expect($view.N['StepsPanel'].Children.Count -eq $m.Steps.Count, 'one row is drawn per step', ([string]$view.N['StepsPanel'].Children.Count + ' rows for ' + [string]$m.Steps.Count + ' steps'))
        switch ($scenario) {
            'Success' {
                $this.Expect($m.Outcome -eq 'ok', 'outcome is "ok"', ('outcome was ' + $m.Outcome))
                $this.Expect($view.N['BackBtn'].Visibility -eq 'Visible', 'the Back button is shown', 'not visible')
                $this.Expect($view.N['AgainBtn'].Visibility -ne 'Visible', 'no "Try again" after success', 'it is visible')
                $this.Expect($view.N['ChoiceCard'].Visibility -eq 'Visible', 'what the options did is shown under "Your options"', 'not visible')
                $this.Expect(([string]$view.N['ChoiceText'].Text) -like '*Restore point*', '...including the restore point', ([string]$view.N['ChoiceText'].Text))
            }
            'Quiet' {
                $this.Expect($m.Outcome -eq 'failed', 'outcome is "failed"', ('outcome was ' + $m.Outcome))
                $this.Expect($m.Causes.Count -gt 0, 'the cause is named', 'no cause event arrived')
                $this.Expect($view.N['CausesPanel'].Children.Count -eq $m.Causes.Count, 'the cause card is drawn', 'no card')
                $this.Expect($view.N['AgainBtn'].Visibility -ne 'Visible', '"Try again" is hidden while the cause says retrying will not help', 'it is visible')
            }
            'DiskErrors' {
                $this.Expect($m.Outcome -eq 'failed', 'outcome is "failed"', ('outcome was ' + $m.Outcome))
                $named = $false
                foreach ($c in $m.Causes) { if ($c.Id -eq 'DISK.ERRORS') { $named = $true } }
                $this.Expect($named, 'the disk is named as the cause', 'DISK.ERRORS was not reported')
            }
            'Locked' {
                $this.Expect($m.Outcome -eq 'failed', 'outcome is "failed"', ('outcome was ' + $m.Outcome))
                $this.Expect($m.HasBlockingFinding(), 'a blocking finding arrived', 'none')
                $this.Expect($view.N['ForceBtn'].Visibility -eq 'Visible', 'the "Try anyway" button is shown', 'not visible')
                $this.Expect($view.N['FixCard'].Visibility -eq 'Visible', 'the "can fix" list is shown', 'not visible')
                $this.Expect($view.N['FixList'].Children.Count -eq $m.Offers.Count, 'one tick box per repair offered', ([string]$view.N['FixList'].Children.Count + ' boxes for ' + [string]$m.Offers.Count + ' offers'))
                $this.Expect($view.N['FixBtn'].IsEnabled, 'the fix button can be pressed', 'it is disabled')
            }
            'Fixes' {
                $this.Expect($m.Outcome -eq 'restart', 'outcome is "restart"', ('outcome was ' + $m.Outcome))
                $this.Expect($m.Fixes.Count -eq 3, 'one result per repair', ([string]$m.Fixes.Count + ' results'))
                $this.Expect($view.N['FindingsPanel'].Children.Count -eq ($m.Fixes.Count + 1), 'the results are drawn', ([string]$view.N['FindingsPanel'].Children.Count + ' items'))
                $this.Expect($view.N['RestartBtn'].Visibility -ne 'Visible', 'a demo never offers to restart Windows', 'the restart button is visible')
                $this.Expect($view.N['FixCard'].Visibility -ne 'Visible', 'no "can fix" list after the repairs', 'it is visible')
            }
        }
        $this.Picture($view, ('run-' + $scenario.ToLower()))
        $view.ShowHome()
    }

    [int] Run() {
        $this.Say('OfficeRescue window check (nothing on this PC is changed)')
        $root = [string]$this.Ctx.OutDir
        if ([string]::IsNullOrEmpty($root)) { $root = [System.IO.Path]::GetTempPath() }
        $this.Folder = [EnvUtil]::Join($root, 'gui-check')
        try { [void][System.IO.Directory]::CreateDirectory($this.Folder) } catch { }

        $this.Expect([WpfKit]::Load(), 'the window toolkit (WPF) loads', [WpfKit]::LoadError)
        if (-not [WpfKit]::Loaded) { return $this.Finish() }
        $this.Expect([WpfKit]::IsSta(), 'this PowerShell is single-threaded (STA)', 'start it with -STA')
        if (-not [WpfKit]::IsSta()) { return $this.Finish() }

        # the small pieces of markup
        foreach ($st in @('pending', 'start', 'ok', 'warn', 'fail', 'skip')) {
            $what = 'step row "' + $st + '" parses'
            try { [void][WpfKit]::Parse([GuiXaml]::StepRow($st)); $this.Expect($true, $what, '') }
            catch { $this.Expect($false, $what, $_.Exception.Message) }
        }
        try { [void][WpfKit]::Parse([GuiXaml]::FixRow()); $this.Expect($true, 'the "can fix" row parses', '') }
        catch { $this.Expect($false, 'the "can fix" row parses', $_.Exception.Message) }
        foreach ($tone in @('info', 'warn', 'bad', 'good')) {
            $what = 'finding card "' + $tone + '" parses'
            try { [void][WpfKit]::Parse([GuiXaml]::FindingCard($tone)); $this.Expect($true, $what, '') }
            catch { $this.Expect($false, $what, $_.Exception.Message) }
        }
        try { [void][WpfKit]::Parse([GuiXaml]::CauseCard()); $this.Expect($true, 'cause card parses', '') }
        catch { $this.Expect($false, 'cause card parses', $_.Exception.Message) }

        # the window
        $view = [CheckView]::new($this.Ctx)
        $built = $false
        try { $view.Build(); $built = $true; $this.Expect($true, 'the window builds', '') }
        catch { $this.Expect($false, 'the window builds', $_.Exception.Message) }
        if (-not $built) { return $this.Finish() }

        $ctl = [GuiController]::new($this.Ctx, $view, [string]$this.Ctx.ScriptPath)
        $view.Attach($ctl)
        try {
            $view.ShowHome()
            $o = $view.ReadOptions()
            $this.Expect($o.Problems().Length -eq 0, 'the default choices are valid', ($o.Problems() -join ' '))
            $this.Expect($view.N['AppsPanel'].Children.Count -eq [AppCatalog]::All().Length, 'one tick box per Office app', 'wrong number of boxes')
            $this.Expect($view.N['ProductBox'].Items.Count -gt [Catalog]::All().Length, 'the product list is filled', 'too few items')
            $this.Picture($view, 'home')

            # "More options" shows only what applies to the chosen action
            $view.N['ActDiagnose'].IsChecked = $true
            $view.SyncHome()
            $onlyDeep = ($view.N['OptDeep'].Visibility -eq 'Visible') -and ($view.N['OptPreview'].Visibility -ne 'Visible') -and ($view.N['TemplatePanel'].Visibility -ne 'Visible')
            $this.Expect($onlyDeep, 'the check shows only "Deeper checks" under More options', 'other options are visible')
            $view.N['ActVerify'].IsChecked = $true
            $view.SyncHome()
            $this.Expect($view.N['OptionsCard'].Visibility -ne 'Visible', '"Check and repair my Office" has no More options', 'the card is visible')
            $view.N['ActClean'].IsChecked = $true
            $view.SyncHome()
            $cleanOpts = ($view.N['OptNoEscalate'].Visibility -eq 'Visible') -and ($view.N['OptNoRestore'].Visibility -eq 'Visible') -and ($view.N['OptKeep'].Visibility -ne 'Visible') -and ($view.N['TemplatePanel'].Visibility -ne 'Visible')
            $this.Expect($cleanOpts, 'Remove Office shows only its own options', 'wrong options are visible')

            # the start page reacts to whether Office is on this PC
            $view.OfficeHere = $false
            $view.N['ActVerify'].IsChecked = $true
            $view.SyncHome()
            $this.Expect(($view.N['InstallCard'].Visibility -ne 'Visible') -and (-not $view.N['StartBtn'].IsEnabled), 'no Office: "Check and repair my Office" cannot start', 'it can')
            $this.Expect(([string]$view.N['HomeStatus'].Text) -like '*No Office was found*', '...and says to install it first', ([string]$view.N['HomeStatus'].Text))
            $view.N['ActAuto'].IsChecked = $true
            $view.SyncHome()
            $this.Expect(([string]$view.N['HomeStatus'].Text) -like '*simply installs it*', 'no Office: Fix Office for me says it simply installs it', ([string]$view.N['HomeStatus'].Text))
            $view.OfficeHere = $true
            $view.N['ActVerify'].IsChecked = $true
            $view.SyncHome()
            $appsOnly = ($view.N['InstallCard'].Visibility -eq 'Visible') -and ([string]$view.N['InstallHead'].Text -eq 'Apps to check') -and ($view.N['ProductRow'].Visibility -ne 'Visible') -and ($view.N['LangRow'].Visibility -ne 'Visible')
            $this.Expect($appsOnly, 'with Office: "Check and repair my Office" shows only the apps to check', 'other rows are visible')
            $view.N['ActInstall'].IsChecked = $true
            $view.SyncHome()
            $this.Expect(([string]$view.N['InstallHead'].Text -eq 'What to install') -and ($view.N['ProductRow'].Visibility -eq 'Visible'), '...and Install Office shows the whole card again', 'rows are missing')
            $view.N['ActDiagnose'].IsChecked = $true
            $view.SenseOffice()
            $view.SyncHome()

            $ico = [ShortcutMaker]::EnsureIcon()
            $this.Expect(($ico.Length -gt 0 -and [System.IO.File]::Exists($ico)), 'the shortcut icon can be written', [ShortcutMaker]::LastError)

            $this.Expect([TaskbarIdentity]::Load(), 'the taskbar code compiles', [TaskbarIdentity]::LastError)
            # needs a real desktop session; a build server may not have one, so the answer is reported, not judged
            if ([TaskbarIdentity]::ForWindow($view.Win, [string]$this.Ctx.ScriptPath)) { $this.Say('  info  the window got OfficeRescue''s own taskbar id') }
            else { $this.Say('  info  the taskbar id was not set here: ' + [TaskbarIdentity]::LastError) }

            foreach ($s in @('Success', 'Quiet', 'DiskErrors', 'Locked', 'Fixes')) { $this.RunScenario($view, $ctl, $s) }

            # a live run, stopped half way
            $this.Say('')
            $this.Say('Scenario: a live run that is stopped')
            if ($this.Play($view, $ctl, 'Success', $false, 12)) {
                $this.Expect($ctl.Running(), 'it is still running after 12 seconds', 'it ended early')
                $this.Expect($ctl.Model.HasPulse -or $ctl.Model.ProgressText.Length -gt 0 -or $ctl.Model.PhaseTitle.Length -gt 0, 'live information arrived', 'nothing arrived')
                $live = $ctl.Model.Live([datetime]::Now)
                $this.Say('        status shown: ' + $live.Headline + ' (' + $live.Detail + ')')
                $this.Picture($view, 'run-live')
                $ctl.Stop([datetime]::Now)
                $until = [datetime]::Now.AddSeconds(20)
                while ($ctl.Running() -and [datetime]::Now -lt $until) { $ctl.Tick([datetime]::Now); Start-Sleep -Milliseconds 100 }
                $this.Expect((-not $ctl.Running()), 'the Stop button ends the run', 'it kept running for 20 seconds')
                $this.Expect($ctl.Model.Outcome -eq 'cancelled', 'outcome is "cancelled"', ('outcome was ' + $ctl.Model.Outcome))
                $this.Picture($view, 'run-stopped')
            }
        }
        finally { $ctl.Dispose() }
        foreach ($n in $view.Notes) { $this.Say('  note: ' + $n) }
        return $this.Finish()
    }

    hidden [int] Finish() {
        $this.Say('')
        $this.Say('Window check: ' + [string]$this.Passed + ' passed, ' + [string]$this.Failed + ' failed.')
        $this.Say('Pictures and this text are in: ' + $this.Folder)
        try { [System.IO.File]::WriteAllText([EnvUtil]::Join($this.Folder, 'gui-check.txt'), ($this.Lines.ToArray() -join [Environment]::NewLine), [System.Text.UTF8Encoding]::new($false)) } catch { }
        if ($this.Failed -gt 0) {
            $this.Say('If something failed, send the file gui-check.txt (and the pictures, if you can) to the author.')
            $this.Ctx.ResultMessage = 'The window check found ' + [string]$this.Failed + ' problem(s). See gui-check.txt.'
            return [int][ExitCode]::Failed
        }
        $this.Ctx.ResultMessage = 'The window check passed.'
        return [int][ExitCode]::Success
    }
}
