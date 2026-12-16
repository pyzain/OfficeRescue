class SaraRunner {
    [Ctx] $Ctx

    SaraRunner([Ctx]$ctx) { $this.Ctx = $ctx }

    hidden [string] FindExe([string]$dir) {
        $found = ''
        $hit = @(Get-ChildItem -Path $dir -Recurse -Filter '*.exe' -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '^(GetHelpCmd|SaRACmd)\.exe$' } | Select-Object -First 1)
        if ($hit.Count -gt 0) { $found = [string]$hit[0].FullName }
        return $found
    }

    # Path of the verified command-line tool, or '' when it cannot be obtained.
    [string] Prepare() {
        $c = $this.Ctx
        $dir = [FsUtil]::EnsureDir([EnvUtil]::Join($c.WorkDir, 'sara'))
        $exe = $this.FindExe($dir)
        if ($exe.Length -eq 0) {
            if ($c.DryRun) { [Ui]::Info('[dry-run] would download Microsoft SaRA (aka.ms/SaRA_EnterpriseVersionFiles)'); return '' }
            $zip = [EnvUtil]::Join($dir, 'sara.zip')
            [Ui]::Step('Downloading Microsoft Support and Recovery Assistant (command-line)')
            if (-not [NetUtil]::Download('https://aka.ms/SaRA_EnterpriseVersionFiles', $zip, 300, 'SaRA')) {
                [Ui]::Warn('Could not download SaRA: ' + [NetUtil]::LastError)
                return ''
            }
            if (-not [ZipUtil]::Extract($zip, $dir)) {
                [Ui]::Warn('Could not unpack SaRA: ' + [NetUtil]::LastError)
                return ''
            }
            $exe = $this.FindExe($dir)
        }
        if ($exe.Length -gt 0) {
            $err = [SigCheck]::Verify($exe, $c)
            if ($err.Length -gt 0) {
                [Ui]::Fail('SaRA tool rejected: ' + $err)
                return ''
            }
        }
        else { [Ui]::Warn('The SaRA package did not contain the command-line tool.') }
        return $exe
    }

    hidden [bool] Busy([string]$logs) {
        foreach ($q in @(Get-Process -ErrorAction SilentlyContinue)) {
            if ([string]$q.ProcessName -match '(?i)^(GetHelp|SaRA|OffScrub|OfficeScrub)') { return $true }
        }
        if ([System.IO.Directory]::Exists($logs)) {
            $cut = [datetime]::UtcNow.AddSeconds(-45)
            try {
                foreach ($f in [System.IO.Directory]::EnumerateFiles($logs, '*', [System.IO.SearchOption]::AllDirectories)) {
                    if (([System.IO.FileInfo]::new($f)).LastWriteTimeUtc -gt $cut) { return $true }
                }
            }
            catch { }
        }
        return $false
    }

    # The command returns quickly and the scrub keeps working in the background, so wait for it explicitly.
    hidden [void] WaitForScrub([string]$logs) {
        $c = $this.Ctx
        $start = [datetime]::Now
        $quietSince = [datetime]::MinValue
        $seenBusy = $false
        while (([datetime]::Now - $start).TotalMinutes -lt 20) {
            if ($c.Cancelled()) { return }
            if ($this.Busy($logs)) { $quietSince = [datetime]::MinValue; $seenBusy = $true }
            else {
                if ($quietSince -eq [datetime]::MinValue) { $quietSince = [datetime]::Now }
                $limit = 45
                if (-not $seenBusy) { $limit = 120 }
                if (([datetime]::Now - $quietSince).TotalSeconds -ge $limit) { break }
            }
            $secs = ([datetime]::Now - $start).TotalSeconds
            [EventBus]::Emit('pulse', @{ label = 'Office scrubber (SaRA)'; state = 'Busy'; text = 'working: Microsoft scrubber runs in the background'; why = 'the scrubber is working'; elapsed = [Math]::Round($secs, 0); bytes = 0; files = 0; rate = 0; io = 0; idle = 0; procs = 0 })
            [Ui]::Progress('Office scrubber (SaRA): working in the background, ' + [Fmt]::Dur($secs))
            Start-Sleep -Seconds 3
        }
        [Ui]::EndProgress()
    }

    [RunOutcome] Scrub([string]$exe) {
        $c = $this.Ctx
        $logs = [FsUtil]::EnsureDir([EnvUtil]::Join($c.WorkDir, 'sara-logs'))
        $argv = [string[]]@('-S', 'OfficeScrubScenario', '-AcceptEula', '-LogFolder', $logs)
        $names = [string[]]@('GetHelpCmd', 'SaRACmd', 'OfficeClickToRun', 'msiexec')
        $out = [Monitor]::Run($c, $exe, $argv, 'Office scrubber (SaRA)', [string[]]@(), $logs, $names, 60)
        if ($out.Started -and -not $out.Cancelled) { $this.WaitForScrub($logs) }
        return $out
    }
}

class CleanResult {
    [bool] $Declined = $false
    [bool] $Clean = $false
    [bool] $NeedsReboot = $false
    [string[]] $Remaining = @()
    [string[]] $Actions = @()
}

class Cleaner {
    [Ctx] $Ctx
    [OfficeState] $State
    [OdtManager] $Odt
    # false while clearing a failed install attempt: that reset is not what the person asked for
    [bool] $Reporting = $true

    Cleaner([Ctx]$ctx, [OfficeState]$state, [OdtManager]$odt) {
        $this.Ctx = $ctx
        $this.State = $state
        $this.Odt = $odt
    }

    # What an option did, for the "Your options" list; only for the removal the person started.
    hidden [void] Tell([string]$text) {
        if ($this.Reporting) { [Ui]::Choice($text) } else { $this.Ctx.Log.Info($text) }
    }

    hidden [bool] Traces() {
        $this.State.Refresh()
        return $this.State.HasOffice()
    }

    hidden [string[]] KnownDirs() {
        $l = [System.Collections.Generic.List[string]]::new()
        $pf = [EnvUtil]::Get('ProgramFiles')
        $pf86 = [EnvUtil]::Get('ProgramFiles(x86)')
        $pd = [EnvUtil]::Get('ProgramData')
        $cf = [EnvUtil]::Get('CommonProgramFiles')
        foreach ($b in @($pf, $pf86)) {
            if ($b) {
                $l.Add([EnvUtil]::Join($b, 'Microsoft Office'))
                $l.Add([EnvUtil]::Join($b, 'Microsoft Office 15'))
            }
        }
        if ($cf) { $l.Add([EnvUtil]::Join($cf, 'Microsoft Shared\ClickToRun')) }
        if ($pd) { $l.Add([EnvUtil]::Join($pd, 'Microsoft\ClickToRun')) }
        return $l.ToArray()
    }

    hidden [void] RestorePoint() {
        $c = $this.Ctx
        if ($c.DryRun) {
            if ($c.NoRestorePoint) { $this.Tell('Restore point: none would be made, as you chose.') }
            else { $this.Tell('Restore point: one would be made before Office is removed.') }
            return
        }
        if ($c.NoRestorePoint) { $this.Tell('Restore point: none was made, as you chose.'); return }
        try {
            [Ui]::Step('Creating a System Restore point (skipped by Windows if one was made in the last 24 hours)')
            # Windows skips a second restore point within 24 hours with a warning, not an error
            $warned = @(Checkpoint-Computer -Description 'OfficeRescue: before Office removal' -RestorePointType MODIFY_SETTINGS -ErrorAction Stop 3>&1 | Where-Object { $_ -is [System.Management.Automation.WarningRecord] })
            if ($warned.Count -gt 0) {
                $c.Log.Warn('restore point skipped by Windows: ' + [string]$warned[0].Message)
                $this.Tell('Restore point: Windows made none, because it already made one in the last 24 hours. The removal went on.')
            }
            else {
                $c.Log.Info('restore point created')
                $this.Tell('Restore point: made before Office was removed ("OfficeRescue: before Office removal").')
            }
        }
        catch {
            $c.Log.Warn('restore point not created: ' + $_.Exception.Message)
            [Ui]::Info('No restore point (System Protection may be off, or one already exists). Continuing.')
            $this.Tell('Restore point: Windows could not make one (System Protection is probably off). The removal went on.')
        }
    }

    hidden [void] RemoveStoreApps([System.Collections.Generic.List[string]]$acts) {
        $c = $this.Ctx
        foreach ($entry in $this.State.AppX) {
            if ($entry -notmatch '^Microsoft\.Office\.Desktop') { continue }
            $name = $entry.Split(' ')[0]
            if ($c.DryRun) { [Ui]::Info('[dry-run] would remove Store package ' + $name); continue }
            try {
                Get-AppxPackage -AllUsers -Name $name -ErrorAction SilentlyContinue | Remove-AppxPackage -AllUsers -ErrorAction Stop
                $acts.Add('removed Store package ' + $name)
                $c.Log.Info('removed Store package ' + $name)
            }
            catch { $c.Log.Warn('could not remove Store package ' + $name + ': ' + $_.Exception.Message) }
        }
    }

    # Microsoft's documented manual removal, only used with -Aggressive and only for what is still there.
    hidden [void] Manual([System.Collections.Generic.List[string]]$acts) {
        $c = $this.Ctx
        $s = $this.State
        $s.Refresh()
        [Ui]::Step('Step 3 of 3: removing what is left by hand (Microsoft''s documented manual steps; registry keys are exported first)')
        if (-not $c.DryRun) { [ProcUtil]::Kill([ProcUtil]::ServiceNames()) }

        if ($s.SvcExists) {
            if ($c.DryRun) { [Ui]::Info('[dry-run] would stop and delete the ClickToRunSvc service') }
            else {
                [void][NativeProc]::Run([NativeProc]::Sys32('sc.exe'), @('stop', 'ClickToRunSvc'), 60)
                $r = [NativeProc]::Run([NativeProc]::Sys32('sc.exe'), @('delete', 'ClickToRunSvc'), 60)
                $acts.Add('deleted service ClickToRunSvc (exit code ' + [string]$r.ExitCode + ')')
                $c.Log.Info('sc delete ClickToRunSvc -> ' + [string]$r.ExitCode)
            }
        }
        if ($s.Tasks.Count -gt 0) {
            if ($c.DryRun) { [Ui]::Info('[dry-run] would remove ' + [string]$s.Tasks.Count + ' Office scheduled task(s)') }
            else {
                try {
                    Get-ScheduledTask -TaskPath '\Microsoft\Office\*' -ErrorAction SilentlyContinue | Unregister-ScheduledTask -Confirm:$false -ErrorAction SilentlyContinue
                    $acts.Add('removed Office scheduled tasks')
                }
                catch { $c.Log.Warn('scheduled task removal failed: ' + $_.Exception.Message) }
            }
        }
        foreach ($d in $this.KnownDirs()) {
            if ([System.IO.Directory]::Exists($d)) {
                if ([FsClean]::DeleteDir($d, $c)) { $acts.Add('removed folder ' + $d) } else { [Ui]::Warn('Could not remove ' + $d) }
            }
        }
        foreach ($a in $s.BrokenUninstalls()) {
            if ([RegEdit]::DeleteTree([string]$a.View, ('SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\' + [string]$a.Key), $c)) { $acts.Add('removed broken uninstall entry ' + [string]$a.Name) }
        }
        foreach ($m in $s.OrphanMsi()) {
            $packed = [string]$m.Packed
            [void][RegEdit]::DeleteTree('64', ('SOFTWARE\Classes\Installer\Products\' + $packed), $c)
            [void][RegEdit]::DeleteTree('64', ('SOFTWARE\Classes\Installer\Features\' + $packed), $c)
            [void][RegEdit]::DeleteTree('64', ('SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UserData\S-1-5-18\Products\' + $packed), $c)
            $acts.Add('removed orphaned Windows Installer registration ' + [string]$m.Guid)
        }
        foreach ($v in @('64', '32')) {
            [void][RegEdit]::DeleteTree($v, 'SOFTWARE\Microsoft\Office\ClickToRun', $c)
            [void][RegEdit]::DeleteTree($v, 'SOFTWARE\Microsoft\AppVISV', $c)
        }
        $acts.Add('removed Click-to-Run and App-V registry roots')
    }

    hidden [bool] RebootPending() {
        $pending = [RegUtil]::KeyExists('HKLM', '64', 'SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending')
        $pfr = [RegUtil]::Get('HKLM', '64', 'SYSTEM\CurrentControlSet\Control\Session Manager', 'PendingFileRenameOperations')
        if ($null -ne $pfr) {
            foreach ($e in @($pfr)) { if (([string]$e) -match '(?i)office|clicktorun|microsoft shared') { $pending = $true } }
        }
        return $pending
    }

    # $ask = $false skips the explanation and the confirmation (used for the automatic reset between install attempts).
    [CleanResult] Run([bool]$ask) {
        $c = $this.Ctx
        $this.Reporting = $ask
        $s = $this.State
        $res = [CleanResult]::new()
        $acts = [System.Collections.Generic.List[string]]::new()
        if ($ask) { [Ui]::Head('Clean: remove Office the official way') }
        [EventBus]::Phase('clean', 'start', 'Looking for old Office')
        $s.Refresh()
        if (-not $s.HasOffice()) {
            [Ui]::Ok('No Office traces found - nothing to remove.')
            [EventBus]::Phase('clean', 'skip', 'No old Office found')
            $res.Clean = $true
            return $res
        }
        if ($ask) {
            foreach ($l in $s.Describe()) { [Ui]::Info($l) }
            $running = [ProcUtil]::Running([ProcUtil]::AppNames())
            if ($running.Length -gt 0) { [Ui]::Warn('These Office programs are open and will be closed: ' + ([ProcUtil]::Friendly($running) -join ', ')) }
            if ((-not $c.DryRun) -and (-not [Ui]::Confirm('Remove ALL Office products listed above? Save and close your Office files first.', $c.Yes, $c.Interactive))) {
                [Ui]::Warn('Cancelled. Nothing was changed.')
                [EventBus]::Phase('clean', 'skip', 'Cancelled')
                $res.Declined = $true
                return $res
            }
        }
        # so that "Choose for me" can install the same product again, also after a restart
        if (-not $c.DryRun) { [OwnedOffice]::Remember($c.WorkDir, $s.C2RProducts) }
        if ($ask) { $this.RestorePoint() }
        if (-not $c.DryRun) { [ProcUtil]::Kill([ProcUtil]::AppNames()); Start-Sleep -Seconds 2 }

        # step 1: Office Deployment Tool "Remove All"
        $needOdt = ($s.C2RPresent -or $s.C2RProducts.Count -gt 0 -or $s.HasC2RArp() -or $s.SvcExists)
        if ($needOdt -and -not $c.Cancelled()) {
            [Ui]::Step('Step 1 of 3: official removal with the Office Deployment Tool')
            [EventBus]::Phase('clean', 'note', 'Step 1 of 3: official removal (Office Deployment Tool)')
            if ($this.Odt.Prepare()) {
                $logs = [FsUtil]::EnsureDir([EnvUtil]::Join($c.WorkDir, 'logs'))
                $cfg = $this.Odt.WriteConfig('remove.xml', [OfficePlan]::BuildRemoveXml($logs))
                if ($c.DryRun) { [Ui]::Info('[dry-run] would run: setup.exe /configure remove.xml') }
                else {
                    $watch = [string[]]@([EnvUtil]::Join([EnvUtil]::Get('ProgramFiles'), 'Microsoft Office'))
                    $names = [string[]]@('setup', 'OfficeClickToRun', 'OfficeC2RClient', 'IntegratedOffice', 'msiexec')
                    $o = [Monitor]::Run($c, $this.Odt.SetupPath, @('/configure', $cfg), 'Office removal (ODT)', $watch, $logs, $names, 60)
                    $acts.Add('ODT removal: ' + $o.Describe())
                    if ($o.Ok()) { [Ui]::Ok('Office Deployment Tool finished the removal.') } else { [Ui]::Warn('ODT removal: ' + $o.Describe()) }
                }
            }
            else { [Ui]::Warn('Skipping the ODT step (tool not available).') }
        }
        $this.RemoveStoreApps($acts)

        $still = $true
        if (-not $c.DryRun) { $still = $this.Traces() }

        # step 2: Microsoft SaRA scrubber
        if ($still -and -not $c.DryRun -and -not $c.Cancelled()) {
            [Ui]::Step('Step 2 of 3: Microsoft Support and Recovery Assistant (Office scrubber)')
            [EventBus]::Phase('clean', 'note', 'Step 2 of 3: Microsoft scrubber (SaRA)')
            $sara = [SaraRunner]::new($c)
            $exe = $sara.Prepare()
            if ($exe.Length -gt 0) {
                $o2 = $sara.Scrub($exe)
                $acts.Add('SaRA Office scrubber: ' + $o2.Describe())
                $still = $this.Traces()
            }
            else { $acts.Add('SaRA scrubber: not available') }
        }
        elseif ($c.DryRun) {
            [Ui]::Step('Step 2 of 3: Microsoft Support and Recovery Assistant (Office scrubber)')
            [Ui]::Info('[dry-run] would run SaRA: -S OfficeScrubScenario -AcceptEula -LogFolder <work folder>')
        }

        # step 3: manual removal of what the official tools left behind
        $manual = ($c.Aggressive -or $c.Escalate)
        if ($manual -and ($still -or $c.DryRun) -and -not $c.Cancelled()) {
            if ($still) { [Ui]::Warn('The official tools left traces behind, so the documented manual removal runs next.') }
            [EventBus]::Phase('clean', 'note', 'Step 3 of 3: removing what is left by hand')
            $this.Manual($acts)
            if ($c.DryRun) { $this.Tell('Leftovers: anything Microsoft''s tools leave behind would be removed by hand (copies of the registry keys are saved first).') }
            else {
                $still = $this.Traces()
                if ($still) { $this.Tell('Leftovers: Microsoft''s tools left some behind. OfficeRescue removed what it could by hand, but some remain (listed in the details).') }
                else { $this.Tell('Leftovers: Microsoft''s tools left some behind, so OfficeRescue removed them by hand. Copies of the registry keys were saved first.') }
            }
        }
        elseif ($still -and -not $c.DryRun) {
            $tip = 'Restart the PC and run -Mode Clean again, or add -Aggressive for the manual removal (step 3).'
            if ([EventBus]::Enabled) { $tip = 'Restart Windows and run it again, or untick "Do not remove stubborn leftovers by hand" so that OfficeRescue removes them.' }
            [Ui]::Warn('Some Office traces remain. ' + $tip)
            $this.Tell('Leftovers: Microsoft''s tools left some behind. They were not removed by hand (Microsoft''s own tools only).')
        }
        elseif ($c.DryRun) { $this.Tell('Leftovers: only Microsoft''s own tools would be used. Anything they leave behind would stay.') }
        elseif (-not $c.Cancelled()) { $this.Tell('Leftovers: none. Microsoft''s own tools removed everything.') }

        $res.Actions = $acts.ToArray()
        if ($c.DryRun) {
            $res.Clean = $true
            [EventBus]::Phase('clean', 'skip', 'Preview: nothing was removed')
            return $res
        }
        $s.Refresh()
        $res.Clean = (-not $s.HasOffice())
        $res.Remaining = $s.Describe()
        $res.NeedsReboot = $this.RebootPending()
        if ($res.Clean) { [Ui]::Ok('Clean slate: no Office traces left.') }
        else {
            [Ui]::Warn('Still present:')
            foreach ($l in $res.Remaining) { [Ui]::Info($l) }
        }
        if ($res.NeedsReboot) { [Ui]::Warn('A restart is pending. Restart Windows before installing.') }
        $note = 'Done'
        if (-not $res.Clean) { $note = 'Some traces remain' }
        $st = 'ok'
        if (-not $res.Clean) { $st = 'warn' }
        [EventBus]::Phase('clean', $st, $note)
        return $res
    }
}

class InstallResult {
    [bool] $Ok = $false
    [bool] $NeedsReboot = $false
    [bool] $Declined = $false
    [bool] $Cancelled = $false
    [string] $Message = ''
    [int] $Attempts = 0
    [object] $Plan
    [Cause[]] $Causes = @()
}

class Installer {
    [Ctx] $Ctx
    [OfficeState] $State
    [OdtManager] $Odt
    [Cleaner] $Cleaner
    [RunWatch] $Watch

    Installer([Ctx]$ctx, [OfficeState]$state, [OdtManager]$odt, [Cleaner]$cleaner) {
        $this.Ctx = $ctx
        $this.State = $state
        $this.Odt = $odt
        $this.Cleaner = $cleaner
        $this.Watch = [RunWatch]::new($ctx)
    }

    # '32' or '64'. What the person chose wins. Otherwise: 32-bit Windows needs 32-bit Office; a Click-to-Run
    # Office that is still installed decides, because Microsoft's setup refuses to put 32-bit and 64-bit
    # Office side by side; below 3.5 GB of memory 32-bit is lighter; everything else gets 64-bit.
    static [string] ChooseEdition([string]$requested, [bool]$os64, [double]$ramGb, [string]$installedPlatform) {
        if ($requested -ieq 'x86') { return '32' }
        if ($requested -ieq 'x64') { return '64' }
        if (-not $os64) { return '32' }
        if ($installedPlatform -ieq 'x86') { return '32' }
        if ($installedPlatform -ieq 'x64') { return '64' }
        if ($ramGb -gt 0 -and $ramGb -lt 3.5) { return '32' }
        return '64'
    }

    # x86 / x64 of the Click-to-Run Office that is installed right now, '' when there is none.
    hidden [string] InstalledPlatform() {
        if ($this.State.C2RProducts.Count -eq 0) { return '' }
        return [string]$this.State.C2RPlatform
    }

    hidden [string] PickArch() {
        $ram = 0.0
        if ([Environment]::Is64BitOperatingSystem -and ($this.Ctx.Arch -inotmatch '^x(86|64)$')) {
            $os = [CimUtil]::First('Win32_OperatingSystem')
            if ($null -ne $os) { $ram = ([double]$os.TotalVisibleMemorySize) / 1048576.0 }
        }
        return [Installer]::ChooseEdition($this.Ctx.Arch, [Environment]::Is64BitOperatingSystem, $ram, $this.InstalledPlatform())
    }

    [OfficePlan] BuildPlan() {
        $c = $this.Ctx
        $key = $c.ProductKey
        if ([string]::IsNullOrWhiteSpace($key) -or $key -ieq 'Auto') { $key = 'M365-Home' }
        $prod = [Catalog]::Find($key)
        if ($null -eq $prod) { return $null }
        $plan = [OfficePlan]::new()
        $plan.Product = $prod
        $plan.Edition = $this.PickArch()
        $plan.Channel = $prod.Channel
        if ($c.Channel -and $prod.Licensing -ne 'Volume') { $plan.Channel = $c.Channel }
        $plan.Language = $c.Language
        $keep = [OfficePlan]::ParseApps($c.Apps)
        if ($keep.Length -gt 0) { $plan.KeepApps = $keep }
        $plan.AddOns = [OfficePlan]::ParseAddOns($c.AddOns)
        $plan.SourcePath = [EnvUtil]::Join($c.WorkDir, 'Source')
        $plan.LogPath = [EnvUtil]::Join($c.WorkDir, 'logs')
        $plan.UpdatesEnabled = (-not $c.NoUpdates)
        $plan.Silent = $c.Silent
        $plan.RemoveMsi = $this.State.HasMsiOffice()
        if ($this.Odt.Build -gt 0) { $plan.OdtBuild = $this.Odt.Build }
        return $plan
    }

    hidden [bool] SpaceOk() {
        $c = $this.Ctx
        $ok = $true
        try {
            $wRoot = [System.IO.Path]::GetPathRoot($c.WorkDir)
            $sRoot = [EnvUtil]::Get('SystemDrive') + '\'
            $wFree = ([System.IO.DriveInfo]::new($wRoot)).AvailableFreeSpace
            $sFree = ([System.IO.DriveInfo]::new($sRoot)).AvailableFreeSpace
            $gb = 1073741824
            if ($wRoot -ieq $sRoot) {
                if ($sFree -lt (9 * $gb)) { $ok = $false; [Ui]::Fail('Only ' + [Fmt]::Bytes([double]$sFree) + ' free on the system drive; about 9 GB are needed (download plus install).') }
            }
            else {
                if ($wFree -lt (5 * $gb)) { $ok = $false; [Ui]::Fail('Only ' + [Fmt]::Bytes([double]$wFree) + ' free in the work folder drive; about 5 GB are needed.') }
                if ($sFree -lt (4 * $gb)) { $ok = $false; [Ui]::Fail('Only ' + [Fmt]::Bytes([double]$sFree) + ' free on the system drive; about 4 GB are needed.') }
            }
        }
        catch { $c.Log.Warn('free-space check failed: ' + $_.Exception.Message) }
        return $ok
    }

    # Security software that is known to break Office installs. Returns $false when the install should not start.
    hidden [bool] SecurityGate([InstallResult]$r) {
        $c = $this.Ctx
        $blockers = [System.Collections.Generic.List[Cause]]::new()
        try {
            foreach ($p in [SecurityScan]::new($c).Run()) {
                if (-not $p.Running -or $p.Microsoft) { continue }
                if ($p.Unwanted) {
                    $cause = [Cause]::new('SECURITY.BLOCK', 2, ($p.Name + ' is installed and will most likely block the install'), ($p.Name + ' is running. ' + $p.Note), ('Uninstall ' + $p.Name + ' with its own uninstaller, restart Windows, then run OfficeRescue again.'))
                    $cause.NoRetry = $true
                    $blockers.Add($cause)
                }
                elseif ($p.SelfProtected) {
                    [Ui]::Warn($p.Name + ' is running and cannot be stopped even as administrator. If the install gets stuck, it is the first suspect.')
                }
                else { [Ui]::Info('Security software running: ' + $p.Name + ' (it scans the installer files and can slow the install).') }
            }
        }
        catch { $c.Log.Warn('security gate: ' + $_.Exception.Message) }
        if ($blockers.Count -eq 0) { return $true }
        [FailureAnalyzer]::Publish($blockers.ToArray())
        if ($c.Force) {
            [Ui]::Warn('Continuing although it is known to cause problems (-Force).')
            return $true
        }
        $r.Causes = $blockers.ToArray()
        $r.Message = $blockers[0].Title + '. ' + $blockers[0].Fix
        return $false
    }

    # Leftovers of an earlier, interrupted run would hold the same files again.
    hidden [void] ClearStale() {
        $c = $this.Ctx
        if ($c.DryRun) { return }
        $n = 0
        foreach ($proc in [CimUtil]::Query('Win32_Process', '', "Name='setup.exe'")) {
            if (([string]$proc.CommandLine) -match '(?i)/(configure|download)\s') {
                try { [NativeProc]::KillTree([int]$proc.ProcessId); $n++ } catch { }
            }
        }
        if ($n -gt 0) { [Ui]::Info('Stopped ' + [string]$n + ' unfinished setup process(es) from an earlier run.') }
        if (Get-Command -Name Get-BitsTransfer -ErrorAction SilentlyContinue) {
            try {
                $jobs = @(Get-BitsTransfer -AllUsers -ErrorAction SilentlyContinue | Where-Object { $_.DisplayName -match '(?i)office|clicktorun' })
                foreach ($j in $jobs) { try { Remove-BitsTransfer -BitsJob $j -ErrorAction SilentlyContinue } catch { } }
                if ($jobs.Count -gt 0) { [Ui]::Info('Cleared ' + [string]$jobs.Count + ' unfinished Office download job(s).') }
            }
            catch { }
        }
    }

    # What went wrong, from evidence. Reuses the diagnosis the monitor already made when it stopped a stuck step.
    hidden [Cause[]] Explain([RunOutcome]$o, [string]$phase, [OfficePlan]$plan, [string[]]$roots) {
        if ($o.Causes.Length -gt 0) { return $o.Causes }
        $an = [FailureAnalyzer]::new($this.Ctx, $this.Watch)
        $an.Roots = $roots
        $an.OwnLogDir = $plan.LogPath
        $ev = $an.Gather($false, 0)
        $causes = $an.Analyze($ev, $phase, $o.Stalled)
        [FailureAnalyzer]::Publish($causes)
        return $causes
    }

    [InstallResult] Run() {
        $c = $this.Ctx
        $r = [InstallResult]::new()

        $plan = $this.BuildPlan()
        if ($null -eq $plan) {
            $r.Message = 'Unknown product "' + $c.ProductKey + '". Use one of the catalog keys (for example M365-Home, 2024-Home, 2021-HomeBusiness) or a valid ODT product id.'
            [Ui]::Fail($r.Message)
            return $r
        }
        $r.Plan = $plan
        [Ui]::Head('Install: ' + ($plan.AppLabels() -join ', '))
        $edText = '64-bit'
        if ($plan.Edition -eq '32') { $edText = '32-bit' }
        [Ui]::Info('Product   : ' + $plan.Product.Label + '  [' + $plan.Product.ProductId + ']')
        [Ui]::Info('Edition   : ' + $edText + '   Channel: ' + $plan.Channel + '   Language: ' + ($plan.Languages() -join ', '))
        [Ui]::Info('Apps      : ' + ($plan.AppLabels() -join ', '))
        foreach ($bad in $plan.IgnoredLanguages()) { [Ui]::Warn('"' + $bad + '" is not a language code such as en-us, so it is left out.') }
        [EventBus]::Emit('summary', @{ product = $plan.Product.Label; productId = $plan.Product.ProductId; apps = $plan.AppLabels(); edition = $edText; channel = $plan.Channel; language = ($plan.Languages() -join ', ') })
        if (-not $plan.Product.Verified -and $plan.Product.Note) { [Ui]::Warn($plan.Product.Note) }
        if ($plan.Product.Family -eq '2019') { [Ui]::Warn('Office 2019 has no XLOOKUP, dynamic arrays or LET, and is out of support. Consider 2021, 2024 or Microsoft 365.') }
        foreach ($x in $plan.AddOns) {
            if ([Catalog]::AddOnId($plan.Product, $x).Length -eq 0) { [Ui]::Warn($x + ' cannot be added to this product and is skipped.') }
            else { [Ui]::Warn($x + ' is a separate product and needs its own licence.') }
        }
        [Ui]::Info('The tool installs the apps only. Activation is yours to do (sign in, or enter your licence in File > Account).')

        # only reachable when the person chose the other bitness themselves: stop now, not after a long download
        $have = $this.InstalledPlatform()
        $want = 'x64'
        if ($plan.Edition -eq '32') { $want = 'x86' }
        if ($have -and ($have -ine $want)) {
            $haveText = '64-bit'
            if ($have -ieq 'x86') { $haveText = '32-bit' }
            $r.Message = 'The Office already on this PC is ' + $haveText + ', and Microsoft''s installer cannot put ' + $edText + ' Office next to it. Choose ' + $haveText + ' under Version, or use Fix Office, which removes the old Office first.'
            if ($c.Mode -eq 'Auto') { $r.Message = 'Part of the old ' + $haveText + ' Office is still on this PC, and Microsoft''s installer cannot put ' + $edText + ' Office next to it. Restart Windows and run Fix Office again, or choose ' + $haveText + ' under Version.' }
            [Ui]::Fail($r.Message)
            return $r
        }

        if (-not $this.SpaceOk()) {
            if (-not $c.Force) {
                $r.Message = 'Not enough free disk space (free some space, or choose a work folder on another drive; "Try anyway" ignores this).'
                return $r
            }
            [Ui]::Warn('Continuing despite low disk space (-Force).')
        }
        if (-not $this.SecurityGate($r)) { return $r }
        if ((-not $c.DryRun) -and (-not [Ui]::Confirm('Start the installation now?', $c.Yes, $c.Interactive))) {
            $r.Declined = $true
            $r.Message = 'Cancelled by the user.'
            return $r
        }

        $haveOdt = $this.Odt.Prepare()
        if ((-not $haveOdt) -and (-not $c.DryRun)) {
            $r.Message = 'The Office Deployment Tool is not available.'
            return $r
        }
        if ($this.Odt.Build -gt 0) { $plan.OdtBuild = $this.Odt.Build }
        [void][FsUtil]::EnsureDir($plan.LogPath)
        [void][FsUtil]::EnsureDir($plan.SourcePath)
        $xml = $plan.BuildInstallXml()
        $cfg = $this.Odt.WriteConfig('install.xml', $xml)
        $c.Log.Info('install configuration:' + [Environment]::NewLine + $xml)
        if ($c.Silent) {
            if ($c.DryRun) { [Ui]::Choice('Microsoft''s setup window: it would be hidden, as you chose.') }
            else { [Ui]::Choice('Microsoft''s setup window: hidden, as you chose. OfficeRescue shows the progress instead.') }
        }
        if ($c.DryRun) {
            [Ui]::Info('[dry-run] configuration that would be used:')
            foreach ($line in $xml.Split([char]10)) { [Ui]::Info($line.TrimEnd()) }
            [Ui]::Info('[dry-run] would run: setup.exe /download install.xml, then setup.exe /configure install.xml')
            if ($c.KeepSource) { [Ui]::Choice('Downloaded Office files: they would be kept after the install, in ' + $plan.SourcePath + ', as you chose.') }
            [EventBus]::Phase('download', 'skip', 'Preview: nothing was downloaded')
            [EventBus]::Phase('install', 'skip', 'Preview: nothing was installed')
            $r.Ok = $true
            $r.Message = 'dry run only, nothing was installed'
            return $r
        }

        $this.ClearStale()
        [SleepGuard]::Enable()
        $roots = [string[]]@(
            [EnvUtil]::Join([EnvUtil]::Get('ProgramData'), 'Microsoft\ClickToRun'),
            [EnvUtil]::Join([EnvUtil]::Get('CommonProgramFiles'), 'Microsoft Shared\ClickToRun'),
            [EnvUtil]::Join([EnvUtil]::Get('ProgramFiles'), 'Microsoft Office')
        )
        try {
            $names = [string[]]@('setup', 'OfficeClickToRun', 'OfficeC2RClient', 'IntegratedOffice', 'msiexec')
            for ($attempt = 1; $attempt -le $c.MaxAttempts; $attempt++) {
                $r.Attempts = $attempt
                if ($c.Cancelled()) { $r.Cancelled = $true; $r.Message = 'Cancelled.'; break }
                if ($attempt -gt 1) {
                    [Ui]::Warn('Attempt ' + [string]$attempt + ' of ' + [string]$c.MaxAttempts + ': clearing the half-finished install first.')
                    [ProcUtil]::Kill([ProcUtil]::ServiceNames())
                    $clean = $this.Cleaner.Run($false)
                    if ($clean.NeedsReboot) {
                        $r.NeedsReboot = $true
                        $r.Message = 'A restart is pending after clearing the failed attempt. Restart Windows and run OfficeRescue again.'
                        break
                    }
                }
                [Ui]::Step('Downloading Office from Microsoft (setup.exe /download)')
                [EventBus]::Phase('download', 'start', 'Downloading from Microsoft')
                $dl = [Monitor]::Run($c, $this.Odt.SetupPath, @('/download', $cfg), 'Download', [string[]]@($plan.SourcePath), $plan.LogPath, $names, 240)
                if ($dl.Cancelled) { $r.Cancelled = $true; $r.Message = 'Cancelled.'; [EventBus]::Phase('download', 'fail', 'Cancelled'); break }
                if (-not $dl.Ok()) {
                    $r.Message = 'Download failed: ' + $dl.Describe()
                    [Ui]::Fail($r.Message)
                    $r.Causes = $this.Explain($dl, 'download', $plan, $roots)
                    [EventBus]::Phase('download', 'fail', $r.Message)
                    if ($dl.NoRetry()) { break }
                    continue
                }
                $m = [FsUtil]::Measure($plan.SourcePath, 20000, 10)
                [Ui]::Ok('Downloaded ' + [Fmt]::Bytes([double]$m.Bytes))
                if ([long]$m.Bytes -lt 200000000) {
                    $r.Message = 'The download finished but produced only ' + [Fmt]::Bytes([double]$m.Bytes) + '; something blocked the Office CDN.'
                    [Ui]::Fail($r.Message)
                    [EventBus]::Phase('download', 'fail', $r.Message)
                    continue
                }
                [EventBus]::Phase('download', 'ok', ('Downloaded ' + [Fmt]::Bytes([double]$m.Bytes)))
                [Ui]::Step('Installing from the downloaded files (setup.exe /configure)')
                [EventBus]::Phase('install', 'start', 'Installing')
                $cf = [Monitor]::Run($c, $this.Odt.SetupPath, @('/configure', $cfg), 'Install', $roots, $plan.LogPath, $names, 240)
                if ($cf.Cancelled) { $r.Cancelled = $true; $r.Message = 'Cancelled.'; [EventBus]::Phase('install', 'fail', 'Cancelled'); break }
                if ($cf.Ok()) {
                    $r.Ok = $true
                    $r.NeedsReboot = $cf.RebootNeeded()
                    $r.Message = 'Installation finished.'
                    [EventBus]::Phase('install', 'ok', 'Installed')
                    break
                }
                $r.Message = 'Install failed: ' + $cf.Describe()
                [Ui]::Fail($r.Message)
                $r.Causes = $this.Explain($cf, 'install', $plan, $roots)
                [EventBus]::Phase('install', 'fail', $r.Message)
                if ($cf.NoRetry()) { break }
            }
        }
        finally { [SleepGuard]::Disable() }

        if ((-not $r.Ok) -and (-not $r.Cancelled)) {
            if ($r.Causes.Length -gt 0) {
                $top = $r.Causes[0]
                $r.Message = $top.Title + '. ' + $top.Detail
                if ($top.Fix) { $r.Message = $r.Message + ' ' + $top.Fix }
            }
            [Ui]::Info('Run the diagnosis (it checks the drive, security software and installer state in depth) and send the report if this keeps happening.')
        }
        return $r
    }

    # Removes the multi-gigabyte download once the install is verified.
    [void] Cleanup() {
        $c = $this.Ctx
        if ($c.DryRun) { return }
        $src = [EnvUtil]::Join($c.WorkDir, 'Source')
        if ($c.KeepSource) {
            if ([System.IO.Directory]::Exists($src)) { [Ui]::Choice('Downloaded Office files: kept in ' + $src + ', as you chose.') }
            return
        }
        if ([System.IO.Directory]::Exists($src)) {
            if ([FsClean]::DeleteDir($src, $c)) { [Ui]::Info('Removed the downloaded installation files.') }
        }
    }
}

class VerifyResult {
    [bool] $Ok = $true
    [string[]] $Lines = @()
    [string[]] $Problems = @()
    [string[]] $Notes = @()
}

class Verifier {
    [Ctx] $Ctx
    [OfficeState] $State

    Verifier([Ctx]$ctx, [OfficeState]$state) {
        $this.Ctx = $ctx
        $this.State = $state
    }

    [VerifyResult] Run([object]$plan) {
        $c = $this.Ctx
        $s = $this.State
        $res = [VerifyResult]::new()
        $lines = [System.Collections.Generic.List[string]]::new()
        $probs = [System.Collections.Generic.List[string]]::new()
        $notes = [System.Collections.Generic.List[string]]::new()
        $s.Refresh()

        $keep = [OfficePlan]::ParseApps($c.Apps)
        $addOns = [OfficePlan]::ParseAddOns($c.AddOns)
        $prod = $null
        if ($null -ne $plan) {
            $keep = $plan.KeepApps
            $addOns = $plan.AddOns
            $prod = $plan.Product
        }
        if ($keep.Length -eq 0) { $keep = [OfficePlan]::CoreApps() }
        foreach ($app in [AppCatalog]::All()) {
            $wanted = $false
            foreach ($id in $app.OdtIds) { if ($keep -contains $id) { $wanted = $true } }
            if ((-not $wanted) -or [string]::IsNullOrEmpty($app.Exe)) { continue }
            $known = 1
            if ($null -ne $prod) { $known = $prod.Has($app.Key) }
            if ($known -eq 0) { continue }
            if ($s.HasApp($app.Exe)) { $lines.Add($app.Label + ': installed, version ' + [string]$s.Apps[$app.Exe].Version) }
            elseif ($known -eq 1) { $probs.Add($app.Label + ' is missing (' + $app.Exe + ' not found).') }
            else { $notes.Add($app.Label + ' was not found. Some products do not include it, so this may be normal.') }
        }
        foreach ($extra in $addOns) {
            $exe = [AppCatalog]::ExeOf($extra)
            if ($exe -and $s.HasApp($exe)) { $lines.Add($extra + ': installed, version ' + [string]$s.Apps[$exe].Version) }
            elseif ($exe) { $probs.Add($extra + ' is missing (' + $exe + ' not found).') }
        }
        if ($s.C2RProducts.Count -gt 0) { $lines.Add('Registered product(s): ' + ($s.C2RProducts -join ', ') + ', version ' + $s.C2RVersion + ', ' + $s.C2RPlatform) }
        else { $probs.Add('No Click-to-Run product is registered.') }
        if ($s.LastScenarioResult -and ($s.LastScenarioResult -notmatch '(?i)^(success|succeeded|ok)$')) {
            $probs.Add('The last Click-to-Run operation reports: ' + $s.LastScenario + ' / ' + $s.LastScenarioResult)
        }
        if (-not $s.SvcExists) { $probs.Add('The Click-to-Run service is not registered.') }
        elseif ($s.SvcStart -eq 'Disabled') { $probs.Add('The Click-to-Run service is disabled (fix: sc config ClickToRunSvc start= auto).') }

        # a local update source would be deleted with the work folder; reset it to Microsoft's CDN
        $url = $s.C2RUpdateUrl
        if ($url -and ($url -match '^[A-Za-z]:\\') -and -not [System.IO.Directory]::Exists($url)) {
            if ([RegEdit]::DeleteValue('SOFTWARE\Microsoft\Office\ClickToRun\Configuration', 'UpdateUrl', $c)) {
                $lines.Add('Reset the update source (it pointed to a folder that no longer exists).')
            }
        }

        # what the installed edition can do in Excel
        $family = ''
        foreach ($id in $s.C2RProducts) {
            $p = [Catalog]::Find([string]$id)
            if ($null -ne $p) { $family = [string]$p.Family }
        }
        if ($family) {
            $rank = [Catalog]::LevelRank($family)
            $feat = 'Excel functions: classic set'
            if ($rank -ge 5) { $feat = $feat + ', XLOOKUP, dynamic arrays (FILTER, SORT, UNIQUE), LET' }
            if ($rank -ge 6) { $feat = $feat + ', LAMBDA, VSTACK, TEXTSPLIT' }
            if ($rank -ge 7) { $feat = $feat + ', GROUPBY, REGEX*' }
            if ($rank -le 4) { $feat = $feat + '  (no XLOOKUP / dynamic arrays / LET in this edition)' }
            $lines.Add($feat)
        }
        $res.Lines = $lines.ToArray()
        $res.Problems = $probs.ToArray()
        $res.Notes = $notes.ToArray()
        $res.Ok = ($probs.Count -eq 0)
        return $res
    }
}
