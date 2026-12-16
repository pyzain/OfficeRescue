class LaunchOptions {
    [string] $Action = 'Auto'
    [string] $Product = 'Auto'
    [string[]] $Apps = @('Word', 'Excel', 'PowerPoint')
    [string[]] $AddOns = @()
    [string] $Language = 'MatchOS'
    [string] $Architecture = 'Auto'
    [string] $TemplatePath = ''
    [bool] $DryRun = $false
    [bool] $KeepSource = $false
    [bool] $Deep = $false
    [bool] $NoRestorePoint = $false
    [bool] $NoEscalate = $false
    [bool] $Silent = $false
    [bool] $Force = $false
    [string] $Demo = ''
    [bool] $DemoFast = $false
    # Repair: the repair ids that were ticked
    [string[]] $Fix = @()
    # what "Choose for me" means on this PC (see OwnedOffice), and what is there now
    [string] $AutoProduct = 'M365-Home'
    [string] $AutoSource = ''
    [string[]] $Installed = @()
    # whether Office is on this PC (the window looks before each choice; assumed when unknown)
    [bool] $OfficeHere = $true
    [string[]] $OpenApps = @()

    [string] Headline() {
        switch ($this.Action) {
            'Auto' { return 'Fix Office' }
            'Diagnose' { return 'Check this PC' }
            'Repair' { return 'Fix this PC' }
            'Clean' { return 'Remove Office' }
            'Install' { return 'Install Office' }
            'Verify' { return 'Check my Office' }
            'ScanTemplate' { return 'Check an Excel file' }
        }
        return 'Run'
    }

    [bool] IsDemo() { return (-not [string]::IsNullOrEmpty($this.Demo)) }

    [bool] ChangesSystem() {
        if ($this.IsDemo() -or $this.DryRun) { return $false }
        return (@('Auto', 'Clean', 'Install', 'Repair') -contains $this.Action)
    }

    # One plain line on what the chosen action means for the Office on this PC ('' when there is nothing to say).
    [string] OfficeNote() {
        if ($this.IsDemo()) { return '' }
        switch ($this.Action) {
            'Auto' {
                if ($this.OfficeHere) { return 'Office is installed on this PC. Fix Office for me removes it and installs it again, so use it when Office is broken.' }
                return 'No Office was found on this PC, so Fix Office for me simply installs it.'
            }
            'Install' {
                if ($this.OfficeHere) { return 'Office is already installed on this PC. Install Office adds the apps you choose. If Office is broken, choose Step 2: Fix Office for me instead.' }
            }
            'Verify' {
                if (-not $this.OfficeHere) { return 'No Office was found on this PC, so there is nothing to check. Choose Step 2: Fix Office for me to install it.' }
            }
            'Clean' {
                if (-not $this.OfficeHere) { return 'No installed Office was found. Remove Office still clears what is left of an old Office, if anything is.' }
            }
        }
        return ''
    }

    # Whether the action can do anything on this PC: checking an Office that is not there cannot.
    [bool] Possible() { return -not ($this.Action -eq 'Verify' -and -not $this.OfficeHere -and -not $this.IsDemo()) }

    # Whether that line deserves a second look (an installed Office would be replaced or added to, or
    # nothing can be done) rather than being plain information.
    [bool] OfficeCaution() { return ((@('Auto', 'Install') -contains $this.Action) -and $this.OfficeHere) -or (-not $this.Possible()) }

    # The "More options" that do something for an action. The window shows only these.
    #   Preview: -DryRun                 Keep: -KeepSource (the download is removed after the install)
    #   Deep: -Deep (only the full check reads 90 days of events and runs sfc /verifyonly)
    #   NoRestore: -NoRestorePoint (made before Office is removed)
    #   NoEscalate: no removal of leftovers by hand    Silent: -Silent (Microsoft's setup window)
    #   Template: -TemplatePath (decides which Office is installed)
    static [string[]] OptionsFor([string]$action) {
        switch ($action) {
            'Diagnose' { return [string[]]@('Deep') }
            'Auto' { return [string[]]@('Preview', 'Keep', 'NoRestore', 'NoEscalate', 'Silent', 'Template') }
            'Install' { return [string[]]@('Preview', 'Keep', 'Silent', 'Template') }
            'Clean' { return [string[]]@('Preview', 'NoRestore', 'NoEscalate') }
            'ScanTemplate' { return [string[]]@('Template') }
        }
        return [string[]]@()
    }

    # Clears what does nothing for the chosen action: a box ticked under another action stays hidden and off.
    [void] DropUnused() {
        $use = [LaunchOptions]::OptionsFor($this.Action)
        if ($use -notcontains 'Preview') { $this.DryRun = $false }
        if ($use -notcontains 'Keep') { $this.KeepSource = $false }
        if ($use -notcontains 'Deep') { $this.Deep = $false }
        if ($use -notcontains 'NoRestore') { $this.NoRestorePoint = $false }
        if ($use -notcontains 'NoEscalate') { $this.NoEscalate = $false }
        if ($use -notcontains 'Silent') { $this.Silent = $false }
        if ($use -notcontains 'Template') { $this.TemplatePath = '' }
    }

    # The ticked repairs, in the order they run.
    [RepairInfo[]] FixList() {
        $out = [System.Collections.Generic.List[RepairInfo]]::new()
        foreach ($id in [RepairCatalog]::Parse(($this.Fix -join ','), $null)) { $out.Add([RepairCatalog]::Find($id)) }
        return $out.ToArray()
    }

    [bool] FixesOffice() {
        foreach ($r in $this.FixList()) { if ($r.Id -like 'OFFICE*') { return $true } }
        return $false
    }

    [bool] NeedsApps() { return (@('Auto', 'Install', 'Verify') -contains $this.Action) }

    [string] ProductKey() {
        $key = $this.Product
        if ([string]::IsNullOrWhiteSpace($key) -or $key -ieq 'Auto') {
            $key = $this.AutoProduct
            if ([string]::IsNullOrWhiteSpace($key)) { $key = 'M365-Home' }
        }
        return $key
    }

    [string] ProductLabel() {
        $key = $this.ProductKey()
        $p = [Catalog]::Find($key)
        if ($null -eq $p) { return $this.Product }
        return $p.Label
    }

    [string] AppsLabel() {
        $names = [System.Collections.Generic.List[string]]::new()
        foreach ($k in $this.Apps) {
            $a = [AppCatalog]::Find($k)
            if ($null -ne $a) { $names.Add($a.Label) } else { $names.Add($k) }
        }
        foreach ($k in $this.AddOns) { $names.Add($k) }
        if ($names.Count -eq 0) { return 'no apps chosen' }
        return ($names.ToArray() -join ', ')
    }

    # One line describing what will happen with the current choices.
    [string] Summary() {
        if ($this.IsDemo()) { return 'Plays a scripted demo. Nothing on this PC is changed.' }
        $what = ''
        switch ($this.Action) {
            'Auto' { $what = 'Check this PC (and fix small problems), remove the old Office if there is one, install ' + $this.AppsLabel() + ' from ' + $this.ProductLabel() + ', then check the result.' }
            'Diagnose' { $what = 'Check Windows, the disk, the network, security software and Office, and list what OfficeRescue can fix. Nothing is changed until you say yes.' }
            'Repair' {
                $names = [System.Collections.Generic.List[string]]::new()
                foreach ($r in $this.FixList()) { $names.Add($r.Title) }
                $what = 'Fix: ' + ($names.ToArray() -join ', ') + '.'
            }
            'Clean' {
                $what = 'Remove Microsoft Office and its leftovers. Nothing is installed.'
                if ($this.NoEscalate) { $what = 'Remove Microsoft Office with Microsoft''s own tools only. Nothing is installed.' }
            }
            'Install' { $what = 'Install ' + $this.AppsLabel() + ' from ' + $this.ProductLabel() + ', without removing anything first.' }
            'Verify' { $what = 'Check that ' + $this.AppsLabel() + ' are installed, and offer Microsoft''s own repair for Office.' }
            'ScanTemplate' { $what = 'Read the Excel file and report the Office version it needs.' }
        }
        if ($this.DryRun -and $this.ChangesSystemIgnoringPreview()) { $what = 'Preview only: ' + $what + ' (nothing will really be changed)' }
        return $what
    }

    hidden [bool] ChangesSystemIgnoringPreview() { return (@('Auto', 'Clean', 'Install', 'Repair') -contains $this.Action) }

    [string[]] Problems() {
        $p = [System.Collections.Generic.List[string]]::new()
        $prod = $null
        if (-not [string]::IsNullOrWhiteSpace($this.Product) -and $this.Product -ine 'Auto') {
            $prod = [Catalog]::Find($this.Product)
            if ($null -eq $prod) { $p.Add('The product "' + $this.Product + '" is not recognised.') }
        }
        if ($this.NeedsApps() -and $this.Apps.Length -eq 0) {
            if ($null -eq $prod -or -not $prod.Standalone) { $p.Add('Pick at least one app.') }
        }
        $lang = ([string]$this.Language -replace '\s', '')
        if ($lang.Length -eq 0) { $p.Add('Type a language such as en-us, or choose "Same as Windows".') }
        elseif ($lang -notmatch '^(?i)(MatchOS|[a-z]{2,3}(-[a-z0-9]{2,8}){0,2})(,(MatchOS|[a-z]{2,3}(-[a-z0-9]{2,8}){0,2}))*$') {
            $p.Add('"' + $this.Language + '" does not look like a language id. Examples: en-us, fr-fr, de-de, or several separated by commas.')
        }
        if (-not [string]::IsNullOrWhiteSpace($this.TemplatePath)) {
            if (-not [System.IO.File]::Exists($this.TemplatePath)) { $p.Add('The Excel file was not found: ' + $this.TemplatePath) }
        }
        if ($this.Action -eq 'ScanTemplate' -and [string]::IsNullOrWhiteSpace($this.TemplatePath)) { $p.Add('Choose the Excel file to check.') }
        if ($this.Action -eq 'Repair' -and $this.FixList().Length -eq 0 -and -not $this.IsDemo()) { $p.Add('Tick at least one problem to fix.') }
        return $p.ToArray()
    }

    # The plain-language question shown before anything is changed. Empty when nothing is changed.
    [string] Confirmation() {
        if (-not $this.ChangesSystem()) { return '' }
        $lines = [System.Collections.Generic.List[string]]::new()
        $lines.Add('OfficeRescue is about to:')
        if ($this.Action -eq 'Repair') {
            foreach ($l in [RepairCatalog]::Describe($this.FixList())) { $lines.Add($l) }
            foreach ($w in $this.Warnings()) { $lines.Add(''); $lines.Add($w) }
            $lines.Add('')
            $lines.Add('Save your work and close your programs first. Keep the PC plugged in and do not turn it off while it works.')
            $lines.Add('Copies are kept of every setting that is changed.')
            return ($lines.ToArray() -join [Environment]::NewLine)
        }
        $n = 1
        if ($this.Action -eq 'Auto') { $lines.Add('  ' + [string]$n + '. Check this PC, and fix small problems that would stop an install (switched-off services, the clock, network settings)'); $n++ }
        if ($this.Action -eq 'Auto' -or $this.Action -eq 'Clean') {
            if ($this.OfficeHere) { $lines.Add('  ' + [string]$n + '. Remove the Microsoft Office that is on this PC (your documents are not touched)') }
            else { $lines.Add('  ' + [string]$n + '. Clear what is left of an old Office, if anything is (no installed Office was found)') }
            $n++
        }
        if ($this.Action -eq 'Auto' -or $this.Action -eq 'Install') {
            $lines.Add('  ' + [string]$n + '. Download and install ' + $this.ProductLabel() + ': ' + $this.AppsLabel()); $n++
            $lines.Add('  ' + [string]$n + '. Check that the apps are really there'); $n++
        }
        foreach ($n in $this.Warnings()) { $lines.Add(''); $lines.Add($n) }
        $lines.Add('')
        if ($this.Action -eq 'Clean') { $lines.Add('This usually takes 10 to 30 minutes.') }
        else {
            $lines.Add('This usually takes 30 to 90 minutes, longer on a slow PC or connection.')
            $lines.Add('It downloads about 3 GB from Microsoft. If you pay for mobile data by the GB, use Wi-Fi.')
        }
        $lines.Add('Save and close your Office files first. Keep the PC plugged in and do not close the lid.')
        $lines.Add('OfficeRescue never activates or licenses Office; you do that yourself afterwards.')
        if ($this.Force) { $lines.Add(''); $lines.Add('"Try anyway" is on: safety checks that would normally stop the run are skipped.') }
        return ($lines.ToArray() -join [Environment]::NewLine)
    }

    # Things the person should know before saying yes, from what is on this PC right now.
    [string[]] Warnings() {
        $w = [System.Collections.Generic.List[string]]::new()
        if (-not $this.ChangesSystem()) { return $w.ToArray() }
        if ($this.Action -eq 'Repair') {
            if ($this.FixesOffice() -and $this.OpenApps.Length -gt 0) {
                $w.Add('Open now: ' + ($this.OpenApps -join ', ') + '. Office''s repair closes them, and anything not saved in them is lost. Save your work first.')
            }
            return $w.ToArray()
        }
        $removes = (@('Auto', 'Clean') -contains $this.Action)
        if ($removes -and $this.OpenApps.Length -gt 0) {
            $w.Add('Open now: ' + ($this.OpenApps -join ', ') + '. OfficeRescue closes them, and anything not saved in them is lost. Save your work first.')
        }
        $have = [Catalog]::Owned($this.Installed)
        if ($this.Action -eq 'Auto' -and $have -and ($have -ine $this.ProductKey())) {
            $old = [string]([Catalog]::Find($have)).Label
            $w.Add('This PC has ' + $old + ' now, and it is replaced by ' + $this.ProductLabel() + '. If ' + $old + ' was bought once (not a subscription), choose it under Product instead, or the new one may not activate.')
        }
        if ($removes) {
            foreach ($a in @('Visio', 'Project')) {
                $there = $false
                foreach ($id in $this.Installed) { if ($id -match ('^(?i)' + $a)) { $there = $true } }
                if (-not $there) { continue }
                if ($this.Action -eq 'Clean') { $w.Add($a + ' is on this PC and is removed too.') }
                elseif ($this.AddOns -notcontains $a) { $w.Add($a + ' is on this PC and is removed too. Tick ' + $a + ' under Extra products to install it again.') }
            }
        }
        return $w.ToArray()
    }

    [string[]] ToArgs([string]$scriptPath, [string]$cancelFile, [string]$workDir, [string]$outDir, [int]$parentPid) {
        $a = [System.Collections.Generic.List[string]]::new()
        foreach ($t in @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File')) { $a.Add($t) }
        $a.Add($scriptPath)
        $a.Add('-Mode'); $a.Add($this.Action)
        $a.Add('-EventStream'); $a.Add('-NoElevate'); $a.Add('-Yes')
        if ($cancelFile) { $a.Add('-CancelFile'); $a.Add($cancelFile) }
        if ($parentPid -gt 0) { $a.Add('-ParentPid'); $a.Add([string]$parentPid) }
        if ($workDir) { $a.Add('-WorkDir'); $a.Add($workDir) }
        if ($outDir) { $a.Add('-OutDir'); $a.Add($outDir) }
        if (-not [string]::IsNullOrWhiteSpace($this.Product)) { $a.Add('-Product'); $a.Add($this.Product) }
        if ($this.Apps.Length -gt 0) { $a.Add('-Apps'); $a.Add(($this.Apps -join ',')) }
        if ($this.AddOns.Length -gt 0) { $a.Add('-AddOns'); $a.Add(($this.AddOns -join ',')) }
        if (-not [string]::IsNullOrWhiteSpace($this.Language)) { $a.Add('-Language'); $a.Add(([string]$this.Language -replace '\s', '')) }
        if (-not [string]::IsNullOrWhiteSpace($this.Architecture)) { $a.Add('-Architecture'); $a.Add($this.Architecture) }
        if (-not [string]::IsNullOrWhiteSpace($this.TemplatePath)) { $a.Add('-TemplatePath'); $a.Add($this.TemplatePath) }
        if ($this.Fix.Length -gt 0) { $a.Add('-Fix'); $a.Add(($this.Fix -join ',')) }
        if ($this.DryRun) { $a.Add('-DryRun') }
        if ($this.KeepSource) { $a.Add('-KeepSource') }
        if ($this.Deep) { $a.Add('-Deep') }
        if ($this.NoRestorePoint) { $a.Add('-NoRestorePoint') }
        if ($this.NoEscalate) { $a.Add('-NoEscalate') }
        elseif ($this.Action -eq 'Clean' -and -not $this.IsDemo()) { $a.Add('-Aggressive') }
        if ($this.Silent) { $a.Add('-Silent') }
        if ($this.Force) { $a.Add('-Force') }
        if ($this.IsDemo()) {
            $a.Add('-Demo'); $a.Add($this.Demo)
            if ($this.DemoFast) { $a.Add('-DemoFast') }
        }
        return $a.ToArray()
    }
}

# Starts the engine as a child process and hands its output back without threads or events:
# one outstanding ReadLineAsync per stream, checked from the caller's timer.
class EngineRunner {
    [object] $Proc = $null
    [object] $OutTask = $null
    [object] $ErrTask = $null
    [bool] $OutEof = $false
    [bool] $ErrEof = $false
    [string] $StartError = ''
    [string] $Arguments = ''
    [int] $ExitCode = -1
    [datetime] $StartedAt = [datetime]::Now
    [datetime] $ExitSeenAt = [datetime]::MinValue
    [System.Collections.Generic.List[string]] $ErrTail

    EngineRunner() {
        $this.ErrTail = [System.Collections.Generic.List[string]]::new()
    }

    static [string] HostExe() {
        try { return [System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName } catch { }
        return 'powershell.exe'
    }

    [bool] Start([string[]]$engineArgs) {
        $this.Arguments = [ArgLine]::Join($engineArgs)
        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = [EngineRunner]::HostExe()
        $psi.Arguments = $this.Arguments
        $psi.UseShellExecute = $false
        $psi.CreateNoWindow = $true
        $psi.RedirectStandardOutput = $true
        $psi.RedirectStandardError = $true
        $psi.RedirectStandardInput = $true
        $psi.StandardOutputEncoding = [System.Text.Encoding]::UTF8
        $psi.StandardErrorEncoding = [System.Text.Encoding]::UTF8
        try {
            $this.Proc = [System.Diagnostics.Process]::Start($psi)
            # nothing the engine might ask for can be answered; closing stdin makes a stray prompt return at once
            $this.Proc.StandardInput.Close()
            $this.StartedAt = [datetime]::Now
            return $true
        }
        catch {
            $this.StartError = $_.Exception.Message
            $this.Proc = $null
            return $false
        }
        return $false   # not reached; keeps every code path returning
    }

    hidden [string[]] Drain([string]$which) {
        $got = [System.Collections.Generic.List[string]]::new()
        if ($null -eq $this.Proc) { return $got.ToArray() }
        $guard = 0
        while ($guard -lt 400) {
            $guard++
            if ($which -eq 'out') {
                if ($this.OutEof) { break }
                if ($null -eq $this.OutTask) { $this.OutTask = $this.Proc.StandardOutput.ReadLineAsync() }
                if (-not $this.OutTask.IsCompleted) { break }
                $line = $null
                try { $line = $this.OutTask.Result } catch { $line = $null }
                $this.OutTask = $null
                if ($null -eq $line) { $this.OutEof = $true; break }
                $got.Add([string]$line)
            }
            else {
                if ($this.ErrEof) { break }
                if ($null -eq $this.ErrTask) { $this.ErrTask = $this.Proc.StandardError.ReadLineAsync() }
                if (-not $this.ErrTask.IsCompleted) { break }
                $line = $null
                try { $line = $this.ErrTask.Result } catch { $line = $null }
                $this.ErrTask = $null
                if ($null -eq $line) { $this.ErrEof = $true; break }
                $got.Add([string]$line)
            }
        }
        return $got.ToArray()
    }

    # Lines the engine printed since the last call (stdout). Error output is kept in ErrTail.
    [string[]] Poll() {
        $err = $this.Drain('err')
        foreach ($l in $err) {
            if ([string]::IsNullOrWhiteSpace($l)) { continue }
            $this.ErrTail.Add($l)
            if ($this.ErrTail.Count -gt 40) { $this.ErrTail.RemoveAt(0) }
        }
        return $this.Drain('out')
    }

    [bool] Alive() {
        if ($null -eq $this.Proc) { return $false }
        try { return (-not $this.Proc.HasExited) } catch { return $false }
        return $false   # not reached; keeps every code path returning
    }

    # True once the process has ended and everything it printed has been read. A program the engine
    # started can keep the pipes open after the engine itself is gone, so a few seconds after the
    # exit that no longer counts.
    [bool] Finished() {
        if ($null -eq $this.Proc) { return $true }
        if ($this.Alive()) { return $false }
        try { $this.ExitCode = [int]$this.Proc.ExitCode } catch { }
        if ($this.ExitSeenAt -eq [datetime]::MinValue) { $this.ExitSeenAt = [datetime]::Now }
        if ($this.OutEof -and $this.ErrEof) { return $true }
        return (([datetime]::Now - $this.ExitSeenAt).TotalSeconds -gt 4)
    }

    [void] RequestStop([string]$cancelFile) {
        if ([string]::IsNullOrEmpty($cancelFile)) { return }
        try { [System.IO.File]::WriteAllText($cancelFile, 'stop') } catch { }
    }

    [void] Kill() {
        if ($null -eq $this.Proc) { return }
        if ([Environment]::OSVersion.Platform -eq [PlatformID]::Win32NT) {
            try {
                $psi = New-Object System.Diagnostics.ProcessStartInfo
                $psi.FileName = [NativeProc]::Sys32('taskkill.exe')
                $psi.Arguments = '/PID ' + [string]$this.Proc.Id + ' /T /F'
                $psi.UseShellExecute = $false
                $psi.CreateNoWindow = $true
                $k = [System.Diagnostics.Process]::Start($psi)
                [void]$k.WaitForExit(8000)
            }
            catch { }
        }
        try { if (-not $this.Proc.HasExited) { $this.Proc.Kill() } } catch { }
    }

    [void] Dispose() {
        if ($null -ne $this.Proc) {
            try { $this.Proc.Dispose() } catch { }
            $this.Proc = $null
        }
    }
}

# The window talks to this class and nothing else. Every method does nothing by default, so a
# test can use the base class (or RecordingView) in place of the real window.
class GuiView {
    [void] ShowHome() { }
    [void] ShowRun([RunModel]$m) { }
    [void] Render([RunModel]$m, [datetime]$now) { }
    [void] Clock([RunModel]$m, [datetime]$now) { }
    [void] Beat([RunModel]$m, [datetime]$now) { }
    [bool] Confirm([string]$title, [string]$text, [string]$yes, [string]$no) { return $true }
    [void] Notify([string]$title, [string]$text) { }
    [void] CloseWindow() { }
}

class RecordingView : GuiView {
    [System.Collections.Generic.List[string]] $Calls
    [bool] $ConfirmAnswer = $true
    [int] $Renders = 0

    RecordingView() {
        $this.Calls = [System.Collections.Generic.List[string]]::new()
    }

    [void] ShowHome() { $this.Calls.Add('home') }
    [void] ShowRun([RunModel]$m) { $this.Calls.Add('run') }
    [void] Render([RunModel]$m, [datetime]$now) { $this.Renders = $this.Renders + 1 }
    [bool] Confirm([string]$title, [string]$text, [string]$yes, [string]$no) { $this.Calls.Add('confirm:' + $title); return $this.ConfirmAnswer }
    [void] Notify([string]$title, [string]$text) { $this.Calls.Add('notify:' + $title) }
    [void] CloseWindow() { $this.Calls.Add('close') }
}

class GuiController {
    [Ctx] $Ctx
    [GuiView] $View
    [RunModel] $Model
    [EngineRunner] $Runner
    [LaunchOptions] $Last
    [string] $ScriptPath = ''
    [string] $CancelFile = ''
    [datetime] $StopAskedAt = [datetime]::MinValue
    [datetime] $DoneAt = [datetime]::MinValue
    [int] $RenderedVersion = -1
    [datetime] $ClockAt = [datetime]::MinValue
    [int] $StopGraceSeconds = 30
    [bool] $Ended = $true

    GuiController([Ctx]$ctx, [GuiView]$view, [string]$scriptPath) {
        $this.Ctx = $ctx
        $this.View = $view
        $this.ScriptPath = $scriptPath
        $this.Model = [RunModel]::new()
    }

    [bool] Running() { return (-not $this.Ended) }

    hidden [string] CancelPath() {
        $dir = $this.Ctx.WorkDir
        if ([string]::IsNullOrEmpty($dir) -or -not [System.IO.Directory]::Exists($dir)) { $dir = [System.IO.Path]::GetTempPath() }
        return [EnvUtil]::Join($dir, 'cancel-' + [Fmt]::Stamp() + '.flag')
    }

    [bool] Launch([LaunchOptions]$o, [datetime]$now) {
        if ($this.Running()) { return $false }
        $problems = $o.Problems()
        if ($problems.Length -gt 0) {
            $this.View.Notify('Please check your choices', ($problems -join [Environment]::NewLine))
            return $false
        }
        if ($o.ChangesSystem() -and (-not $this.Ctx.IsAdmin)) {
            $what = 'Removing or installing Office needs administrator rights.'
            if ($o.Action -eq 'Repair') { $what = 'Fixing these problems needs administrator rights.' }
            $this.View.Notify('Administrator rights needed', ($what + ' Close this window, start OfficeRescue again and answer Yes when Windows asks.'))
            return $false
        }
        if ($o.ChangesSystem() -and [EnvUtil]::OnWindows()) {
            try { $o.OpenApps = [ProcUtil]::Friendly([ProcUtil]::Running([ProcUtil]::AppNames())) } catch { }
        }
        $ask = $o.Confirmation()
        if ($ask.Length -gt 0) {
            if (-not $this.View.Confirm('Ready to start?', $ask, 'Start', 'Not yet')) { return $false }
        }
        $this.CancelFile = $this.CancelPath()
        try { if ([System.IO.File]::Exists($this.CancelFile)) { [System.IO.File]::Delete($this.CancelFile) } } catch { }
        $parent = 0
        try { $parent = [System.Diagnostics.Process]::GetCurrentProcess().Id } catch { }
        $engineArgs = $o.ToArgs($this.ScriptPath, $this.CancelFile, $this.Ctx.WorkDir, $this.Ctx.OutDir, $parent)
        $engine = [EngineRunner]::new()
        if (-not $engine.Start($engineArgs)) {
            $this.View.Notify('The engine could not be started', $engine.StartError)
            return $false
        }
        $m = [RunModel]::new()
        $m.Title = $o.Headline()
        $m.Action = $o.Action
        $m.Demo = $o.IsDemo()
        $m.Preview = ($o.DryRun -and -not $o.IsDemo())
        if ($m.Preview) { $m.Title = 'Preview: ' + $m.Title }
        $m.Elevated = $this.Ctx.IsAdmin
        $m.StartedAt = $now
        $m.LastEventAt = $now
        $m.PulseAt = $now
        $this.Model = $m
        $this.Runner = $engine
        $this.Last = $o
        $this.Ended = $false
        $this.StopAskedAt = [datetime]::MinValue
        $this.DoneAt = [datetime]::MinValue
        $this.RenderedVersion = -1
        $this.View.ShowRun($m)
        return $true
    }

    hidden [void] Conclude([datetime]$now) {
        $this.Ended = $true
        if ($null -ne $this.Runner) {
            foreach ($l in $this.Runner.ErrTail) { $this.Model.AddRaw($l, $now) }
            $this.Runner.Dispose()
        }
        try { if ($this.CancelFile -and [System.IO.File]::Exists($this.CancelFile)) { [System.IO.File]::Delete($this.CancelFile) } } catch { }
    }

    # Called from the window's timer a few times a second.
    [void] Tick([datetime]$now) {
        if ($null -ne $this.Runner -and (-not $this.Ended)) {
            $lines = $this.Runner.Poll()
            foreach ($l in $lines) {
                $e = [EventLine]::Parse($l)
                if ($null -ne $e) { $this.Model.Apply($e, $now) } else { $this.Model.AddRaw($l, $now) }
            }
            if ($this.Model.Finished) {
                # the engine said it was done; give it a moment to exit, then make sure it did
                if ($this.DoneAt -eq [datetime]::MinValue) { $this.DoneAt = $now }
                if ($this.Runner.Finished() -or (($now - $this.DoneAt).TotalSeconds -gt 10)) {
                    if ($this.Runner.Alive()) { $this.Runner.Kill() }
                    $this.Conclude($now)
                }
            }
            elseif ($this.Runner.Finished()) {
                $err = $this.Runner.ErrTail.ToArray()
                $why = 'The engine stopped without finishing (exit code ' + [string]$this.Runner.ExitCode + ').'
                if ($err.Length -gt 0) { $why = $why + ' Its last message: ' + $err[$err.Length - 1] }
                $this.Model.Crash($why, $this.Runner.ExitCode, $err, $now)
                $this.Conclude($now)
            }
            elseif ($this.StopAskedAt -gt [datetime]::MinValue -and (($now - $this.StopAskedAt).TotalSeconds -gt $this.StopGraceSeconds)) {
                $this.Runner.Kill()
                $this.Model.Cancelled('Stopped. The engine did not react in time, so it was ended. Run OfficeRescue again to finish or clean up.', $now)
                $this.Conclude($now)
            }
        }
        if ($this.Model.Version -ne $this.RenderedVersion) {
            $this.RenderedVersion = $this.Model.Version
            $this.View.Render($this.Model, $now)
        }
        if (($now - $this.ClockAt).TotalSeconds -ge 1) {
            $this.ClockAt = $now
            $this.View.Clock($this.Model, $now)
        }
        $this.View.Beat($this.Model, $now)
    }

    [void] Stop([datetime]$now) {
        if (-not $this.Running()) { return }
        if ($this.Model.CancelAsked) { return }
        $q = 'Stopping in the middle of an install can leave Office half-installed. OfficeRescue can clean that up the next time it runs. Stop now?'
        if ($this.Model.Action -eq 'Repair') { $q = 'The repair that is running now is left to finish (stopping Windows'' own repair tools half way can damage Windows). The repairs after it are skipped. Stop after this one?' }
        if (-not $this.View.Confirm('Stop OfficeRescue?', $q, 'Stop', 'Keep going')) { return }
        $this.AskStop($now)
    }

    hidden [void] AskStop([datetime]$now) {
        $this.StopAskedAt = $now
        $this.Model.AskedToStop($now)
        if ($null -ne $this.Runner) { $this.Runner.RequestStop($this.CancelFile) }
    }

    # The window is closing. $true lets it close.
    [bool] CanClose([datetime]$now) {
        if (-not $this.Running()) { return $true }
        $q = 'OfficeRescue is still working. If you close the window now it stops the work, and Office may be left half-installed. Close anyway?'
        if ($this.Model.Action -eq 'Repair') { $q = 'OfficeRescue is still repairing. If you close the window now, the repair that is running finishes in the background and the rest are skipped. Close anyway?' }
        if (-not $this.View.Confirm('Close OfficeRescue?', $q, 'Close', 'Keep going')) { return $false }
        $this.AskStop($now)
        $deadline = [datetime]::Now.AddSeconds(8)
        while ([datetime]::Now -lt $deadline -and $this.Running()) {
            $this.Tick([datetime]::Now)
            Start-Sleep -Milliseconds 150
        }
        if ($this.Running()) {
            if ($null -ne $this.Runner) { $this.Runner.Kill() }
            $this.Model.Cancelled('Stopped because the window was closed.', [datetime]::Now)
            $this.Conclude([datetime]::Now)
        }
        return $true
    }

    # Runs the repairs ticked on the result page of a check.
    [bool] LaunchFixes([string[]]$ids, [datetime]$now) {
        $o = [LaunchOptions]::new()
        if ($null -ne $this.Last) {
            $o.Apps = $this.Last.Apps
            $o.Language = $this.Last.Language
            $o.Product = $this.Last.Product
        }
        $o.Action = 'Repair'
        $o.Fix = $ids
        return $this.Launch($o, $now)
    }

    [bool] Retry([datetime]$now, [bool]$force) {
        if ($null -eq $this.Last) { return $false }
        $o = $this.Last
        if ($force) { $o.Force = $true }
        return $this.Launch($o, $now)
    }

    [void] Dispose() {
        if ($null -ne $this.Runner) {
            if ($this.Runner.Alive()) { $this.Runner.Kill() }
            $this.Runner.Dispose()
            $this.Runner = $null
        }
        $this.Ended = $true
    }
}
