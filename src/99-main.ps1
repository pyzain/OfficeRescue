class App {
    static [void] Banner([Ctx]$ctx) {
        [Ui]::Line('', '')
        [Ui]::Line('  OfficeRescue ' + $ctx.Version + '  -  diagnose, clean and install Microsoft Office the official way', 'Cyan')
        [Ui]::Line('  by pyzain (github.com/pyzain). It never activates, cracks or licenses anything.', 'DarkGray')
        $who = 'standard user'
        if ($ctx.IsAdmin) { $who = 'administrator' }
        [Ui]::Line('  PowerShell ' + $ctx.PSVer + ' (' + $ctx.PSEdition + '), running as ' + $who, 'DarkGray')
        if ($ctx.DryRun) { [Ui]::Line('  DRY RUN: nothing will be changed.', 'Yellow') }
    }

    # Windows PowerShell 5.1 on older .NET defaults to TLS 1.0/1.1, which Microsoft's servers refuse.
    static [void] EnableTls() {
        try {
            $current = [System.Net.ServicePointManager]::SecurityProtocol
            [System.Net.ServicePointManager]::SecurityProtocol = ($current -bor [System.Net.SecurityProtocolType]::Tls12)
        }
        catch { }
    }

    # folders
    # The work folder is always a folder that is clearly ours, so the Cleaner's allow-list can trust it.
    static [string] ResolveWorkDir([Ctx]$ctx, [string]$requested) {
        $p = ''
        if (-not [string]::IsNullOrWhiteSpace($requested)) {
            try { $p = [System.IO.Path]::GetFullPath($requested.Trim().Trim([char]'"')) } catch { $p = '' }
            if ($p.Length -gt 0) {
                $leaf = [System.IO.Path]::GetFileName($p.TrimEnd([char]'\'))
                if ($leaf -notmatch '(?i)OfficeRescue') { $p = [System.IO.Path]::Combine($p, 'OfficeRescue') }
            }
        }
        if ($p.Length -eq 0) {
            $base = ''
            if ($ctx.IsAdmin) { $base = [EnvUtil]::Get('ProgramData') } else { $base = [EnvUtil]::Get('LOCALAPPDATA') }
            if ([string]::IsNullOrEmpty($base)) { $base = [System.IO.Path]::GetTempPath() }
            $p = [System.IO.Path]::Combine($base, 'OfficeRescue')
        }
        # setup.exe is unreliable with non-ASCII characters in the source path
        if ($p -match '[^\x20-\x7E]') {
            $drive = [EnvUtil]::Get('SystemDrive')
            if ([string]::IsNullOrEmpty($drive)) { $drive = 'C:' }
            $p = $drive + '\OfficeRescue-Work'
            [Ui]::Warn('The default work folder has non-ASCII characters; using ' + $p + ' instead.')
        }
        return $p
    }

    # Folders to try for the reports, best first. OfficeRescue's own folder is skipped when it is installed in
    # Program Files, so the reports end up where the person can find them.
    static [string[]] OutDirCandidates([Ctx]$ctx, [string]$requested) {
        $cands = [System.Collections.Generic.List[string]]::new()
        if (-not [string]::IsNullOrWhiteSpace($requested)) { $cands.Add($requested.Trim().Trim([char]'"')) }
        else {
            if ($ctx.ScriptDir -and -not [FsUtil]::IsUnderProgramFiles($ctx.ScriptDir)) { $cands.Add([System.IO.Path]::Combine($ctx.ScriptDir, 'OfficeRescue-Reports')) }
            $desk = ''
            try { $desk = [Environment]::GetFolderPath('Desktop') } catch { $desk = '' }
            if ($desk) { $cands.Add([System.IO.Path]::Combine($desk, 'OfficeRescue-Reports')) }
            $cands.Add([System.IO.Path]::Combine([System.IO.Path]::GetTempPath(), 'OfficeRescue-Reports'))
        }
        return $cands.ToArray()
    }

    static [string] ResolveOutDir([Ctx]$ctx, [string]$requested) {
        return [FsUtil]::FirstWritable([App]::OutDirCandidates($ctx, $requested))
    }

    static [void] Prepare([Ctx]$ctx, [string]$workReq, [string]$outReq) {
        $ctx.Stamp = [Fmt]::Stamp()
        $ctx.Redactor = [Redactor]::new()
        $ctx.Report = [Report]::new($ctx.Redactor)
        $needsWork = (@('SelfTest', 'ScanTemplate') -notcontains $ctx.Mode)
        $logPath = ''
        $notes = [System.Collections.Generic.List[string]]::new()
        if ($needsWork) {
            $ctx.WorkDir = [App]::ResolveWorkDir($ctx, $workReq)
            try {
                if ($ctx.IsAdmin -and [EnvUtil]::OnWindows()) {
                    # never trust a folder that another account could have prepared (see WorkFolder)
                    $wf = [WorkFolder]::Prepare($ctx.WorkDir)
                    $ctx.WorkDir = [string]$wf.Path
                    $ctx.WorkProblem = [string]$wf.Problem
                    foreach ($n in $wf.Notes) { $notes.Add([string]$n); [Ui]::Warn([string]$n) }
                    if ($ctx.WorkProblem) { [Ui]::Warn($ctx.WorkProblem) }
                }
                else { [void][FsUtil]::EnsureDir($ctx.WorkDir) }
                if (-not $ctx.WorkProblem) {
                    $logs = [FsUtil]::EnsureDir([EnvUtil]::Join($ctx.WorkDir, 'logs'))
                    $logPath = [EnvUtil]::Join($logs, 'OfficeRescue-' + $ctx.Stamp + '.log')
                }
            }
            catch {
                [Ui]::Warn('Work folder problem: ' + $_.Exception.Message)
                if ($ctx.IsAdmin -and [EnvUtil]::OnWindows() -and -not $ctx.WorkProblem) { $ctx.WorkProblem = 'The work folder could not be prepared: ' + $_.Exception.Message }
            }
            $ctx.OutDir = [App]::ResolveOutDir($ctx, $outReq)
        }
        $ctx.Log = [Logger]::new($logPath, $ctx.Redactor)
        $ctx.Log.Info('OfficeRescue ' + $ctx.Version + ', mode ' + $ctx.Mode + ', PowerShell ' + $ctx.PSVer + ', admin ' + [string]$ctx.IsAdmin)
        foreach ($n in $notes) { $ctx.Log.Warn($n) }
    }

    static [void] NewReport([Ctx]$ctx) {
        $ctx.Report = [Report]::new($ctx.Redactor)
    }

    static [bool] RequireAdmin([Ctx]$ctx) {
        if ($ctx.IsAdmin -or $ctx.DryRun) { return $true }
        [Ui]::Fail('This action needs administrator rights. Start Windows PowerShell with "Run as administrator" and run the tool again (or add -DryRun to preview).')
        return $false
    }

    # console output
    static [void] PrintFindings([Report]$rep) {
        $shown = 0
        for ($s = 4; $s -ge 2; $s--) {
            foreach ($f in $rep.Findings) {
                if ([int]$f.Severity -ne $s) { continue }
                $flag = ''
                if ($f.Blocking) { $flag = '  [blocks install]' }
                $line = $f.Id + '  ' + $f.Title + $flag
                [EventBus]::Emit('finding', @{ id = $f.Id; severity = [string]$f.Severity; title = $f.Title; detail = [string]$f.Detail; fix = [string]$f.Remedy; blocking = [bool]$f.Blocking })
                if ($s -ge 3) { [Ui]::Fail($line) } else { [Ui]::Warn($line) }
                if ($f.Detail) { [Ui]::Info('why: ' + [Fmt]::Trunc($f.Detail, 220)) }
                if ($f.Remedy) { [Ui]::Info('fix: ' + [Fmt]::Trunc($f.Remedy, 220)) }
                $shown++
            }
        }
        if ($shown -eq 0) { [Ui]::Ok('No warnings or failures.') }
    }

    static [void] PrintSummary([Ctx]$ctx, [object]$hyps, [string]$next) {
        $rep = $ctx.Report
        [Ui]::Head('Result')
        [Ui]::Line('  critical ' + [string]$rep.Count([Severity]::Critical) + '   fail ' + [string]$rep.Count([Severity]::Fail) + '   warn ' + [string]$rep.Count([Severity]::Warn) + '   ok ' + [string]$rep.Count([Severity]::Pass), 'White')
        [EventBus]::Emit('counts', @{ critical = [int]$rep.Count([Severity]::Critical); fail = [int]$rep.Count([Severity]::Fail); warn = [int]$rep.Count([Severity]::Warn); pass = [int]$rep.Count([Severity]::Pass) })
        [Ui]::Line('', '')
        [App]::PrintFindings($rep)
        $list = @()
        if ($null -ne $hyps) { $list = @($hyps) }
        if ($list.Count -gt 0) {
            [Ui]::Line('', '')
            [Ui]::Step('Most likely root causes')
            $n = 0
            foreach ($h in $list) {
                $n++
                if ($n -gt 3) { break }
                [Ui]::Info([string]$n + '. ' + $h.Title + '  (' + $h.Strength() + ')')
                $str = 1
                if ($h.Score -ge 60) { $str = 3 }
                elseif ($h.Score -ge 40) { $str = 2 }
                $proof = @($h.Evidence | Select-Object -First 3)
                [EventBus]::Emit('cause', @{ id = ('HYP.' + [string]$h.Id); strength = $str; title = [string]$h.Title; detail = ($proof -join '  |  '); fix = [string]$h.Plan; noRetry = $false; restart = $false })
            }
        }
        [Ui]::Line('', '')
        [Ui]::Step('Next step')
        [Ui]::Info($next)
    }

    # Writes the redacted .txt and .json report; returns @(txtPath, jsonPath) or an empty array.
    static [string[]] WriteReports([Ctx]$ctx, [object]$hyps, [string]$next) {
        $paths = [System.Collections.Generic.List[string]]::new()
        if ([string]::IsNullOrEmpty($ctx.OutDir)) {
            [Ui]::Warn('No writable report folder was found; the report is only shown on screen.')
            return $paths.ToArray()
        }
        try {
            $meta = [ordered]@{ mode = $ctx.Mode; elevated = $ctx.IsAdmin; 'next step' = $next }
            $text = $ctx.Report.ToText($hyps, $ctx.Version, $meta)
            $json = $ctx.Report.ToJson($hyps, $ctx.Version, $meta)
            $stem = [EnvUtil]::Join($ctx.OutDir, 'OfficeRescue-report-' + $ctx.Stamp)
            [System.IO.File]::WriteAllText($stem + '.txt', $text, [System.Text.UTF8Encoding]::new($true))
            [System.IO.File]::WriteAllText($stem + '.json', $json, [System.Text.UTF8Encoding]::new($false))
            $paths.Add($stem + '.txt')
            $paths.Add($stem + '.json')
            $ctx.Log.Info('report written: ' + $stem + '.txt')
            [EventBus]::Emit('report', @{ txt = ($stem + '.txt'); json = ($stem + '.json') })
            if (-not $ctx.NoClipboard) {
                try {
                    Set-Clipboard -Value $text -ErrorAction Stop
                    [Ui]::Ok('The redacted report is also on your clipboard: paste it into the chat.')
                }
                catch { [Ui]::Info('(Could not copy the report to the clipboard; use the file instead.)') }
            }
        }
        catch { [Ui]::Warn('Could not write the report: ' + $_.Exception.Message) }
        return $paths.ToArray()
    }

    # Excel template
    # Returns the highest Excel level the workbook needs (0-7), or -1 when it could not be read.
    static [int] ScanTemplate([Ctx]$ctx) {
        $path = $ctx.TemplatePath
        if ([string]::IsNullOrWhiteSpace($path)) {
            if (-not $ctx.Interactive) {
                [Ui]::Fail('Give the workbook with -TemplatePath.')
                return -1
            }
            $path = [Ui]::Ask('Path of the .xlsx / .xlsm / .xltx file (you can drag it into this window)', '')
        }
        $path = $path.Trim().Trim([char]'"')
        if ($path.Length -eq 0) { return -1 }
        $res = [TemplateScanner]::Scan($path)
        $name = [System.IO.Path]::GetFileName($path)
        foreach ($l in [TemplateScanner]::Lines($res, $name)) { [Ui]::Info($l) }
        $ctx.Log.Info('template scan: ok=' + [string]$res.Ok + ' minimum level ' + [string]$res.MaxRank)
        if (-not [bool]$res.Ok) { return -1 }
        return [int]$res.MaxRank
    }

    static [string] ChooseProduct([int]$need, [string]$suggested) {
        $all = [Catalog]::All()
        [Ui]::Head('Which Office do you want to install?')
        [Ui]::Info('Pick the product that matches the licence you will activate with (subscription or one-time purchase).')
        [Ui]::Info('This tool only installs. Excel 2019 and older have no XLOOKUP, dynamic arrays or LET.')
        if ($need -ge 0) { [Ui]::Info('The template needs ' + [FunctionTable]::LevelName($need) + ' or newer; products that qualify are marked with *.') }
        $default = 1
        for ($i = 0; $i -lt $all.Length; $i++) { if ($all[$i].Key -ieq $suggested) { $default = $i + 1 } }
        if ($default -gt 1) { [Ui]::Info('This PC has (or had) ' + $all[$default - 1].Label + '. Press Enter to install it again, so the licence bought for it still works.') }
        for ($i = 0; $i -lt $all.Length; $i++) {
            $p = $all[$i]
            $mark = ' '
            if ($need -ge 0 -and [Catalog]::LevelRank([string]$p.Family) -ge $need) { $mark = '*' }
            $note = ''
            if ($p.Family -eq '2019') { $note = '  (not recommended)' }
            elseif (-not $p.Verified) { $note = '  (id unverified)' }
            [Ui]::Line('  ' + $mark + '[' + ([string]($i + 1)).PadLeft(2) + '] ' + $p.Label + $note, 'White')
        }
        $answer = [Ui]::Ask('Number, catalog key or ODT product id (Enter = ' + [string]$default + ')', [string]$default)
        if ($answer -match '^\d+$') {
            $n = [int]$answer
            if ($n -ge 1 -and $n -le $all.Length) { return [string]$all[$n - 1].Key }
        }
        $found = [Catalog]::Find($answer)
        if ($null -ne $found) { return [string]$found.Key }
        [Ui]::Warn('Not recognised; using Microsoft 365 apps (M365-Home).')
        return 'M365-Home'
    }

    # Settles the product (chooser when someone is at the keyboard) and checks it against the Excel file.
    # Returns Success; Cancelled when the person backs out; Failed when the window stops before any change
    # because the Office would be too old for the file.
    static [int] PrepareProduct([Ctx]$ctx) {
        $need = -1
        $file = ''
        if (-not [string]::IsNullOrWhiteSpace($ctx.TemplatePath)) {
            [Ui]::Step('Reading the Excel template to see which Office version it needs')
            $file = [System.IO.Path]::GetFileName(([string]$ctx.TemplatePath).Trim().Trim([char]'"'))
            $need = [App]::ScanTemplate($ctx)
            if ($need -lt 0) { [Ui]::Choice('Excel file ' + $file + ': it could not be read, so it did not decide which Office is installed (the details say why).') }
        }
        $auto = ([string]::IsNullOrWhiteSpace($ctx.ProductKey) -or ($ctx.ProductKey -ieq 'Auto'))
        if ($auto) {
            # "Choose for me" means the Office the person already owns, when OfficeRescue can tell which one it is
            $owned = [OwnedOffice]::Read($ctx.WorkDir)
            $pick = $owned.Choice()
            if ($ctx.Interactive -and (-not $ctx.Yes)) { $ctx.ProductKey = [App]::ChooseProduct($need, $pick) }
            else {
                $ctx.ProductKey = $pick
                if ($owned.ChoiceSource()) {
                    $label = [string]([Catalog]::Find($pick)).Label
                    [Ui]::Info('No product given: installing ' + $label + ' again, the Office this PC has (or had), so the licence bought for it still works.')
                }
                else { [Ui]::Info('No product given: using the Microsoft 365 apps (M365-Home), which have every Excel function.') }
            }
        }
        if ($need -ge 0) {
            $needText = [FunctionTable]::LevelName($need) + ' or newer'
            if ($need -ge 7) { $needText = 'Microsoft 365' }
            $prod = [Catalog]::Find($ctx.ProductKey)
            if (($null -ne $prod) -and ([Catalog]::LevelRank([string]$prod.Family) -lt $need)) {
                $older = 'Excel file ' + $file + ': it needs ' + $needText + ', but ' + $prod.Label + ' is older, so some of its formulas would show #NAME?.'
                [Ui]::Warn($prod.Label + ' is older than this template needs (' + [FunctionTable]::LevelName($need) + '). Some formulas would show #NAME? in Excel.')
                if ([EventBus]::Enabled -and -not $ctx.Force) {
                    # the window cannot ask: stop before anything is changed, and let the person decide
                    $better = [string]([Catalog]::Find([TemplateScanner]::SuggestProduct($need))).Label
                    [Ui]::Choice($older + ' Nothing was changed.')
                    [EventBus]::Emit('finding', @{ id = 'TEMPLATE.TOO.OLD'; severity = 'Fail'; title = ($prod.Label + ' is too old for ' + $file); detail = ('The file uses functions from ' + $needText + '. In ' + $prod.Label + ' those formulas would show #NAME?.'); fix = ('Choose a newer product under Product, for example ' + $better + ', or press "Try anyway" to install ' + $prod.Label + ' all the same.'); blocking = $true })
                    $ctx.ResultMessage = 'Nothing was changed. ' + $file + ' needs ' + $needText + ', and ' + $prod.Label + ' is older. Choose a newer product (for example ' + $better + '), or press "Try anyway".'
                    return [int][ExitCode]::Failed
                }
                if (-not [Ui]::Confirm('Install it anyway?', $ctx.Yes, $ctx.Interactive)) { return [int][ExitCode]::Cancelled }
                if ($ctx.DryRun) { [Ui]::Choice($older + ' It would be installed anyway, as you chose.') }
                else { [Ui]::Choice($older + ' It is installed anyway, as you chose.') }
            }
            elseif ($null -ne $prod) { [Ui]::Choice('Excel file ' + $file + ': it needs ' + $needText + '. ' + $prod.Label + ' has that, so its formulas will work.') }
            else { [Ui]::Choice('Excel file ' + $file + ': it needs ' + $needText + '.') }
        }
        return [int][ExitCode]::Success
    }

    # modes
    static [int] Diagnose([Ctx]$ctx, [string]$failure) {
        [Ui]::Head('Diagnose: read-only health report')
        [EventBus]::Phase('diagnose', 'start', 'Collecting information (nothing is changed)')
        [Ui]::Info('Nothing is changed. Every line of the report is redacted (user, computer, SIDs, e-mail, IP, MAC, keys).')
        [App]::NewReport($ctx)
        if ($failure) {
            [void]$ctx.Report.Add('RUN.FAILED', 'Run', [Severity]::Fail, 'The previous run did not succeed', $failure, 'The findings below usually explain why.')
        }
        $state = [OfficeState]::new($ctx)
        $diag = [Diagnoser]::new($ctx, $state)
        $diag.Run($false)
        $hyps = $diag.Hypotheses()
        $offers = [App]::OffersFor($ctx, $state, 'Diagnose')
        $ticked = @($offers | Where-Object { $_.Ticked }).Count
        $next = $diag.Recommend($hyps, $ticked, ($offers.Length - $ticked))
        if ($ctx.Deep) { [Ui]::Choice('Deeper checks: included (90 days of events, and a check of every Windows system file).') }
        [App]::PrintSummary($ctx, $hyps, $next)
        [App]::PublishOffers($ctx, $offers)
        $health = $diag.OfficeHealth()
        [EventBus]::Emit('health', @{ office = $health; blockers = [int]@($ctx.Report.Blockers()).Count })
        $paths = [App]::WriteReports($ctx, $hyps, $next)
        [Ui]::Line('', '')
        if ($paths.Length -ge 2) {
            [Ui]::Ok('Report saved: ' + $paths[0])
            [Ui]::Info('Machine-readable copy: ' + $paths[1])
        }
        [EventBus]::Phase('diagnose', 'ok', 'Report saved')
        $ctx.ResultMessage = [App]::CheckHeadline($ctx, $health, $ticked, ($offers.Length - $ticked))
        $rc = [int][ExitCode]::Success
        # someone at the keyboard (the text menu, or -Mode Diagnose in a console) can fix right away
        if ($ctx.Interactive -and (-not [EventBus]::Enabled) -and $offers.Length -gt 0 -and $ctx.IsAdmin -and (-not $failure)) {
            $ticked = [System.Collections.Generic.List[string]]::new()
            foreach ($o in $offers) { if ($o.Ticked) { $ticked.Add($o.Id) } }
            if ($ticked.Count -gt 0) {
                [Ui]::Line('', '')
                if ([Ui]::Confirm('Fix the ticked problems now (' + ($ticked.ToArray() -join ', ') + ')?', $false, $true)) {
                    $ctx.Fix = ($ticked.ToArray() -join ',')
                    $lock = [object]'none'
                    if (-not $ctx.DryRun) { $lock = [App]::TakeEngineLock() }
                    if ($null -eq $lock) {
                        [Ui]::Fail('Another OfficeRescue run is already working on this PC. When it has finished: .\OfficeRescue.ps1 -Mode Repair -Fix ' + $ctx.Fix)
                    }
                    else {
                        $keep = $ctx.ResultMessage
                        $askedAlready = $ctx.Yes
                        $ctx.Yes = $true
                        try { $rc = [App]::Repair($ctx) }
                        finally {
                            $ctx.Yes = $askedAlready
                            [App]::ReleaseEngineLock($lock)
                        }
                        if ([string]::IsNullOrEmpty($ctx.ResultMessage)) { $ctx.ResultMessage = $keep }
                    }
                }
            }
        }
        return $rc
    }

    # One line for the end of a check: the verdict, and whether OfficeRescue can fix things.
    static [string] CheckHeadline([Ctx]$ctx, [string]$health, [int]$fixable) { return [App]::CheckHeadline($ctx, $health, $fixable, 0) }

    # $fixable: offers ticked because a problem asks for them; $optional: unticked ones (clean-ups, optional checks).
    static [string] CheckHeadline([Ctx]$ctx, [string]$health, [int]$fixable, [int]$optional) {
        $b = @($ctx.Report.Blockers()).Count
        $fix = ''
        if ($fixable -eq 1) { $fix = ' OfficeRescue can fix 1 problem for you: see below.' }
        elseif ($fixable -gt 1) { $fix = ' OfficeRescue can fix ' + [string]$fixable + ' problems for you: see below.' }
        elseif ($optional -eq 1) { $fix = ' 1 optional fix is listed below.' }
        elseif ($optional -gt 1) { $fix = ' ' + [string]$optional + ' optional fixes are listed below.' }
        if ($b -gt 0) { return ([string]$b + ' problem(s) would stop an Office install.' + $fix) }
        if ($health -eq 'healthy') {
            if ($fixable -gt 0) { return ('Office is installed and looks healthy.' + $fix) }
            return ('Office is installed and looks healthy. Nothing needs fixing.' + $fix)
        }
        if ($health -eq 'broken') { return ('Office on this PC is damaged or half removed. Next: Fix Office for me.' + $fix) }
        return ('No Office is installed yet. Next: Fix Office for me.' + $fix)
    }

    # The repairs that answer what the checks found. They are kept in the report and shown to the person.
    static [RepairInfo[]] OffersFor([Ctx]$ctx, [OfficeState]$state, [string]$mode) {
        $office = ''
        if ($state.C2RProducts.Count -gt 0 -and $state.ClientExeExists) { $office = 'c2r' }
        $managed = $false
        try { $managed = [RepairCatalog]::IsManaged() } catch { $managed = $false }
        $offers = [RepairCatalog]::Offers([object[]]$ctx.Report.Findings.ToArray(), $office, $mode, $managed, $ctx.Freeable, $ctx.Recycle)
        $ctx.Report.Offers = $offers
        return $offers
    }

    static [void] PublishOffers([Ctx]$ctx, [RepairInfo[]]$offers) { [RepairCatalog]::Publish($ctx, $offers) }

    # The quick, harmless repairs "Fix Office for me" makes by itself on its way.
    static [string[]] QuickFixIds([Ctx]$ctx, [OfficeState]$state) {
        $ids = [System.Collections.Generic.List[string]]::new()
        foreach ($o in [App]::OffersFor($ctx, $state, 'Auto')) { if ($o.Quick) { $ids.Add($o.Id) } }
        return $ids.ToArray()
    }

    static [int] Repair([Ctx]$ctx) {
        if (-not [App]::RequireAdmin($ctx)) { $ctx.ResultMessage = 'This needs administrator rights.'; return [int][ExitCode]::Usage }
        [Ui]::Head('Fix this PC')
        $unknown = [System.Collections.Generic.List[string]]::new()
        $ids = [RepairCatalog]::Parse($ctx.Fix, $unknown)
        if ($unknown.Count -gt 0) {
            [Ui]::Fail('Unknown repair(s): ' + ($unknown.ToArray() -join ', ') + '. Known: ' + ([RepairCatalog]::Ids() -join ', '))
            $ctx.ResultMessage = 'Unknown repair: ' + ($unknown.ToArray() -join ', ') + '.'
            return [int][ExitCode]::Usage
        }
        if ($ids.Length -eq 0) {
            [Ui]::Fail('Nothing to fix was chosen. Use -Fix with one or more of: ' + ([RepairCatalog]::Ids() -join ', '))
            $ctx.ResultMessage = 'Nothing to fix was chosen.'
            return [int][ExitCode]::Usage
        }
        $list = [System.Collections.Generic.List[RepairInfo]]::new()
        foreach ($id in $ids) { $list.Add([RepairCatalog]::Find($id)) }
        foreach ($l in [RepairCatalog]::Describe($list.ToArray())) { if ($l) { [Ui]::Info($l) } }
        if (-not [Ui]::Confirm('Start these repairs?', $ctx.Yes, $ctx.Interactive)) {
            $ctx.ResultMessage = 'Nothing was changed.'
            return [int][ExitCode]::Cancelled
        }
        $outs = ([Repairer]::new($ctx)).Run($ids)
        $state = [OfficeState]::new($ctx)
        $state.Refresh()
        $health = [Diagnoser]::Health($state, $ctx.Report)
        [EventBus]::Emit('health', @{ office = $health; blockers = 0 })
        $good = 0
        $bad = 0
        $restart = $false
        foreach ($o in $outs) {
            if ($o.Good()) { $good++ } elseif ($o.State -ne 'skipped') { $bad++ }
            if ($o.Restart) { $restart = $true }
        }
        [App]::WriteRepairReport($ctx, $outs, $health)
        $next = ''
        if ($health -ne 'healthy') { $next = 'Auto' }
        if ($restart -and -not $ctx.DryRun) {
            # after the restart the window says what comes next: Fix Office for me, or a new check to see it is fixed
            $after = $next
            if ($after.Length -eq 0) { $after = 'Diagnose' }
            [ResumeNote]::Write($ctx.WorkDir, $after, 'repairs')
        }
        $msg = ''
        if ($ctx.DryRun) { $msg = 'Preview finished. Nothing was changed.' }
        elseif ($bad -eq 0) { $msg = 'All done: ' + [string]$good + ' repair(s) finished.' }
        else { $msg = [string]$good + ' repair(s) worked, ' + [string]$bad + ' did not (see below).' }
        if ($restart -and -not $ctx.DryRun) { $msg = $msg + ' Restart Windows to finish.' }
        if ($next -eq 'Auto' -and -not $ctx.DryRun) {
            if ($restart) { $msg = $msg + ' After the restart, open OfficeRescue again and choose "Fix Office for me".' }
            else { $msg = $msg + ' Next: "Fix Office for me".' }
        }
        $ctx.ResultMessage = $msg
        if ($bad -gt 0) { return [int][ExitCode]::Failed }
        if ($restart -and -not $ctx.DryRun) { return [int][ExitCode]::RestartNeeded }
        return [int][ExitCode]::Success
    }

    # A short text file next to the other reports: what was repaired, and where the copies are.
    static [void] WriteRepairReport([Ctx]$ctx, [RepairOutcome[]]$outs, [string]$health) {
        if ([string]::IsNullOrEmpty($ctx.OutDir)) { return }
        try {
            $sb = [System.Text.StringBuilder]::new()
            [void]$sb.AppendLine('OfficeRescue repair report  v' + $ctx.Version)
            [void]$sb.AppendLine('generated: ' + [Fmt]::Iso([datetime]::Now))
            [void]$sb.AppendLine('All identity data (user, host, SID, e-mail, IP, MAC, keys) is redacted. Review before sharing.')
            [void]$sb.AppendLine('')
            foreach ($o in $outs) {
                [void]$sb.AppendLine('[' + $o.State.ToUpperInvariant() + '] ' + $o.Id + '  ' + $o.Title)
                [void]$sb.AppendLine('       ' + $ctx.Redactor.RedactText($o.Message))
            }
            [void]$sb.AppendLine('')
            [void]$sb.AppendLine('Office on this PC afterwards: ' + $health)
            if ($ctx.Log.Path) { [void]$sb.AppendLine('Log: ' + $ctx.Redactor.RedactText($ctx.Log.Path)) }
            $path = [EnvUtil]::Join($ctx.OutDir, 'OfficeRescue-repairs-' + $ctx.Stamp + '.txt')
            [System.IO.File]::WriteAllText($path, $sb.ToString(), [System.Text.UTF8Encoding]::new($true))
            [Ui]::Ok('Repair report saved: ' + $path)
            [EventBus]::Emit('report', @{ txt = $path; json = '' })
        }
        catch { [Ui]::Warn('Could not write the repair report: ' + $_.Exception.Message) }
    }

    static [void] DiagnoseAfterFailure([Ctx]$ctx, [string]$what) {
        if ($ctx.DryRun) { return }
        $keep = $ctx.ResultMessage
        if ([EventBus]::Enabled) {
            # the window has no prompt to answer: a failed run always leaves a report behind
            if ($ctx.Cancelled()) { return }
            [Ui]::Info('Collecting a health report to explain what went wrong...')
            [void][App]::Diagnose($ctx, $what)
            $ctx.ResultMessage = $keep
            return
        }
        [Ui]::Line('', '')
        if (-not [Ui]::Confirm('Run the full diagnosis now and save a report you can send for help?', $ctx.Yes, $ctx.Interactive)) { return }
        [void][App]::Diagnose($ctx, $what)
        $ctx.ResultMessage = $keep
    }

    static [int] Clean([Ctx]$ctx) {
        if (-not [App]::RequireAdmin($ctx)) { $ctx.ResultMessage = 'This needs administrator rights.'; return [int][ExitCode]::Usage }
        $state = [OfficeState]::new($ctx)
        $odt = [OdtManager]::new($ctx)
        $cleaner = [Cleaner]::new($ctx, $state, $odt)
        $r = $cleaner.Run($true)
        if ($r.Declined) { return [int][ExitCode]::Cancelled }
        if ($ctx.DryRun) {
            if ($state.HasOffice()) { $ctx.ResultMessage = 'Preview finished: nothing was removed. A real run would remove the Office listed in the details.' }
            else { $ctx.ResultMessage = 'Preview finished: no Office was found, so there is nothing to remove.' }
            [Ui]::Ok($ctx.ResultMessage)
            return [int][ExitCode]::Success
        }
        if ($r.NeedsReboot) { $ctx.ResultMessage = 'Office is removed. Restart Windows before installing.'; return [int][ExitCode]::RestartNeeded }
        if ($r.Clean) { $ctx.ResultMessage = 'Office is removed.'; return [int][ExitCode]::Success }
        $ctx.ResultMessage = 'Some traces remain: ' + ($r.Remaining -join ' ')
        return [int][ExitCode]::Failed
    }

    static [int] Verify([Ctx]$ctx, [object]$plan) {
        [Ui]::Head('Verify: is Office really installed?')
        [EventBus]::Phase('verify', 'start', 'Checking the installed apps')
        $state = [OfficeState]::new($ctx)
        # "Check and repair my Office" on its own: the services and Office checks decide which repairs to offer
        $standalone = ($ctx.Mode -eq 'Verify')
        if ($standalone) {
            [App]::NewReport($ctx)
            ([ServicesCheck]::new($ctx)).Execute()
            ([OfficeCheck]::new($ctx, $state)).Execute()
        }
        $v = [Verifier]::new($ctx, $state)
        $res = $v.Run($plan)
        foreach ($l in $res.Lines) { [Ui]::Ok($l) }
        foreach ($n in $res.Notes) { [Ui]::Info($n) }
        foreach ($p in $res.Problems) { [Ui]::Fail($p) }
        $offers = [RepairInfo[]]@()
        if ($standalone) {
            [App]::PrintFindings($ctx.Report)
            $offers = [App]::OffersFor($ctx, $state, 'Verify')
            if (-not $res.Ok) {
                foreach ($o in $offers) {
                    if ($o.Id -eq 'OFFICEQUICK') { $o.Ticked = $true; $o.Reason = 'Office problems found: ' + ($res.Problems -join ' ') }
                }
            }
            [App]::PublishOffers($ctx, $offers)
            [EventBus]::Emit('health', @{ office = [Diagnoser]::Health($state, $ctx.Report); blockers = 0 })
        }
        if ($res.Ok) {
            [Ui]::Ok('Everything expected is installed.')
            [Ui]::Info('Open Excel and activate under File > Account. This tool never activates anything.')
            [EventBus]::Phase('verify', 'ok', 'Everything expected is installed')
            if ($standalone) { $ctx.ResultMessage = 'Everything you chose is installed. If an Office app still crashes or will not open, tick a repair below and press "Fix the ticked problems".' }
            else { $ctx.ResultMessage = 'Office is installed. Open Word or Excel and sign in (or enter your licence) to activate it.' }
            return [int][ExitCode]::Success
        }
        [EventBus]::Phase('verify', 'fail', 'Something is missing')
        if ($standalone) {
            $quick = $false
            foreach ($o in $offers) { if ($o.Id -eq 'OFFICEQUICK') { $quick = $true } }
            if ($quick) { $ctx.ResultMessage = 'Something is wrong with Office: ' + ($res.Problems -join ' ') + ' Microsoft''s Quick Repair usually puts it right: it is ticked below.' }
            else { $ctx.ResultMessage = 'Something is wrong with Office: ' + ($res.Problems -join ' ') + ' Office''s own repair tool is not there, so choose "Fix Office for me".' }
        }
        else { $ctx.ResultMessage = 'The install finished but this is missing: ' + ($res.Problems -join ' ') }
        return [int][ExitCode]::Failed
    }

    # Shared tail of Install and Auto.
    static [int] Finish([Ctx]$ctx, [Installer]$inst, [InstallResult]$r) {
        if ($r.Declined) { return [int][ExitCode]::Cancelled }
        if ($r.Cancelled) {
            $ctx.ResultMessage = 'Cancelled. Nothing more was changed.'
            return [int][ExitCode]::Cancelled
        }
        if (-not $r.Ok) {
            $ctx.ResultMessage = $r.Message
            [App]::DiagnoseAfterFailure($ctx, $r.Message)
            return [int][ExitCode]::Failed
        }
        if ($ctx.DryRun) {
            $ctx.ResultMessage = 'Preview finished: nothing was changed. The steps and "Your options" show what a real run would do.'
            [Ui]::Ok($ctx.ResultMessage)
            return [int][ExitCode]::Success
        }
        $v = [App]::Verify($ctx, $r.Plan)
        if ($v -eq [int][ExitCode]::Success) { $inst.Cleanup() }
        if ($r.NeedsReboot) {
            [Ui]::Warn('Restart Windows to finish the installation.')
            if ($v -eq [int][ExitCode]::Success) {
                $ctx.ResultMessage = 'Office is installed. Restart Windows to finish, then open Word or Excel and sign in to activate.'
                return [int][ExitCode]::RestartNeeded
            }
        }
        return $v
    }

    static [int] Install([Ctx]$ctx) {
        if (-not [App]::RequireAdmin($ctx)) { $ctx.ResultMessage = 'This needs administrator rights.'; return [int][ExitCode]::Usage }
        $pp = [App]::PrepareProduct($ctx)
        if ($pp -ne [int][ExitCode]::Success) { return $pp }
        $state = [OfficeState]::new($ctx)
        $state.Refresh()
        if ($state.HasOffice()) {
            [Ui]::Warn('Office files or registrations are already present. If the install fails, run -Mode Clean (or -Mode Auto) first.')
        }
        $odt = [OdtManager]::new($ctx)
        $cleaner = [Cleaner]::new($ctx, $state, $odt)
        $inst = [Installer]::new($ctx, $state, $odt, $cleaner)
        $r = $inst.Run()
        return [App]::Finish($ctx, $inst, $r)
    }

    static [int] Auto([Ctx]$ctx) {
        if (-not [App]::RequireAdmin($ctx)) { $ctx.ResultMessage = 'This needs administrator rights.'; return [int][ExitCode]::Usage }
        [Ui]::Head('Auto: preflight, clean, install, verify')
        [App]::NewReport($ctx)
        $state = [OfficeState]::new($ctx)
        $diag = [Diagnoser]::new($ctx, $state)
        [Ui]::Step('Preflight checks')
        [EventBus]::Phase('preflight', 'start', 'Checking this PC before changing anything')
        $diag.Run($true)
        # small, harmless problems (a service switched off, the clock, a dead proxy) are fixed on the way
        $quick = [App]::QuickFixIds($ctx, $state)
        if ($quick.Length -gt 0) {
            if ($ctx.DryRun) {
                [Ui]::Info('[dry-run] would fix first: ' + ($quick -join ', '))
                $names = [System.Collections.Generic.List[string]]::new()
                foreach ($id in $quick) { $names.Add(([RepairCatalog]::Find($id)).Title) }
                [Ui]::Choice('Preview: these small problems would be fixed first: ' + ($names.ToArray() -join '; ') + '.')
            }
            else {
                [Ui]::Step('Fixing small problems first')
                [EventBus]::Phase('preflight', 'note', 'Fixing small problems first')
                [void]([Repairer]::new($ctx)).Run($quick)
                [App]::NewReport($ctx)
                [EventBus]::Phase('preflight', 'note', 'Checking this PC again')
                $diag.Run($true)
            }
        }
        [App]::PrintFindings($ctx.Report)
        $blockers = @($ctx.Report.Blockers())
        if ($blockers.Count -gt 0 -and (-not $ctx.Force)) {
            $hyps = $diag.Hypotheses()
            $offers = [App]::OffersFor($ctx, $state, 'Auto')
            $next = $diag.Recommend($hyps, $offers.Length)
            [Ui]::Line('', '')
            [Ui]::Fail('Stopping before any change: ' + [string]$blockers.Count + ' blocking problem(s) found (add -Force to try anyway).')
            [Ui]::Info($next)
            [App]::PublishOffers($ctx, $offers)
            [EventBus]::Emit('health', @{ office = $diag.OfficeHealth(); blockers = [int]$blockers.Count })
            $paths = [App]::WriteReports($ctx, $hyps, $next)
            if ($paths.Length -ge 2) { [Ui]::Info('Preflight report: ' + $paths[0]) }
            [EventBus]::Phase('preflight', 'fail', ([string]$blockers.Count + ' problem(s) block the install'))
            $ctx.ResultMessage = 'Nothing was changed. ' + [string]$blockers.Count + ' problem(s) would stop the install: ' + (($blockers | ForEach-Object { $_.Title }) -join '; ') + '. ' + $next
            return [int][ExitCode]::Failed
        }
        $warns = [int]$ctx.Report.Count([Severity]::Warn) + [int]$ctx.Report.Count([Severity]::Fail)
        if ($warns -gt 0) { [EventBus]::Phase('preflight', 'warn', ([string]$warns + ' warning(s), nothing blocks the install')) }
        else { [EventBus]::Phase('preflight', 'ok', 'Nothing in the way') }
        $pp = [App]::PrepareProduct($ctx)
        if ($pp -ne [int][ExitCode]::Success) { return $pp }

        $state.Refresh()
        $odt = [OdtManager]::new($ctx)
        $cleaner = [Cleaner]::new($ctx, $state, $odt)
        if ($state.HasOffice()) {
            $cr = $cleaner.Run($true)
            if ($cr.Declined) { return [int][ExitCode]::Cancelled }
            if ($cr.NeedsReboot -and (-not $ctx.DryRun)) {
                [Ui]::Warn('Restart Windows now, then run -Mode Auto again. The cleaning is done.')
                $ctx.ResultMessage = 'The old Office is removed. Restart Windows now, then start OfficeRescue again to install the new one.'
                return [int][ExitCode]::RestartNeeded
            }
            if ((-not $cr.Clean) -and (-not $ctx.DryRun)) {
                $go = $ctx.Force
                if (-not $go) { $go = [Ui]::Confirm('Some Office traces could not be removed. Try the installation anyway?', $ctx.Yes, $ctx.Interactive) }
                if (-not $go) {
                    $ctx.ResultMessage = 'Some traces of the old Office could not be removed: ' + ($cr.Remaining -join ' ') + ' Restart Windows and run OfficeRescue again.'
                    return [int][ExitCode]::Failed
                }
            }
        }
        else {
            [Ui]::Ok('No old Office found: nothing to clean.')
            [EventBus]::Phase('clean', 'skip', 'No old Office found')
        }
        $inst = [Installer]::new($ctx, $state, $odt, $cleaner)
        $r = $inst.Run()
        return [App]::Finish($ctx, $inst, $r)
    }

    static [int] Menu([Ctx]$ctx) {
        $done = $false
        while (-not $done) {
            $dry = 'off'
            if ($ctx.DryRun) { $dry = 'ON' }
            $agg = 'off'
            if ($ctx.Aggressive) { $agg = 'ON' }
            [Ui]::Head('OfficeRescue ' + $ctx.Version + ' - main menu')
            [Ui]::Line('  [1] Check and fix     health report, then fix what it can (start here)', 'White')
            [Ui]::Line('  [2] Auto              clean old Office, install, verify', 'White')
            [Ui]::Line('  [3] Clean             remove Office the official way', 'White')
            [Ui]::Line('  [4] Install           install Word, Excel and PowerPoint only', 'White')
            [Ui]::Line('  [5] Check my Office   check the apps and offer Office''s own repair', 'White')
            [Ui]::Line('  [6] Scan a template   which Office version does an Excel file need?', 'White')
            [Ui]::Line('  [7] Self-test         check the tool itself (changes nothing)', 'White')
            [Ui]::Line('  [D] Dry run: ' + $dry + '     [A] Aggressive cleanup: ' + $agg + '     [0] Quit', 'Gray')
            $choice = ([Ui]::Ask('Choose', '')).Trim().ToUpper()
            $ran = $false
            try {
                switch ($choice) {
                    '1' { $ctx.Mode = 'Diagnose'; [void][App]::Diagnose($ctx, ''); $ran = $true }
                    '2' { $ctx.Mode = 'Auto'; [void][App]::Auto($ctx); $ran = $true }
                    '3' { $ctx.Mode = 'Clean'; [void][App]::Clean($ctx); $ran = $true }
                    '4' { $ctx.Mode = 'Install'; [void][App]::Install($ctx); $ran = $true }
                    '5' { $ctx.Mode = 'Verify'; [void][App]::Verify($ctx, $null); $ran = $true }
                    '6' { $ctx.Mode = 'ScanTemplate'; $ctx.TemplatePath = ''; [void][App]::ScanTemplate($ctx); $ran = $true }
                    '7' { $ctx.Mode = 'SelfTest'; [void][SelfTest]::RunAll(); $ran = $true }
                    'D' { $ctx.DryRun = (-not $ctx.DryRun) }
                    'A' { $ctx.Aggressive = (-not $ctx.Aggressive) }
                    '0' { $done = $true }
                    'Q' { $done = $true }
                    default { [Ui]::Warn('Please type one of the numbers shown.') }
                }
            }
            catch {
                [Ui]::Fail('That action stopped with an error: ' + $_.Exception.Message)
                $ctx.Log.Error('menu action failed: ' + $_.Exception.Message)
                $ran = $true
            }
            if ($ran -and (-not $done)) { [void][Ui]::Ask('Press Enter to return to the menu', '') }
        }
        return [int][ExitCode]::Success
    }

    static [void] PlanFor([Ctx]$ctx) {
        switch ($ctx.Mode) {
            'Auto' { [EventBus]::Plan([string[]]@('preflight|Check this PC', 'clean|Remove old Office', 'download|Download Office', 'install|Install Office', 'verify|Check the result')) }
            'Install' { [EventBus]::Plan([string[]]@('download|Download Office', 'install|Install Office', 'verify|Check the result')) }
            'Clean' { [EventBus]::Plan([string[]]@('clean|Remove old Office')) }
            'Diagnose' { [EventBus]::Plan([string[]]@('diagnose|Check this PC')) }
            'Repair' {
                $steps = [System.Collections.Generic.List[string]]::new()
                foreach ($id in [RepairCatalog]::Parse($ctx.Fix, $null)) { $steps.Add('fix-' + $id.ToLowerInvariant() + '|' + ([RepairCatalog]::Find($id)).Title) }
                if ($steps.Count -gt 0) { [EventBus]::Plan($steps.ToArray()) }
            }
            'Verify' { [EventBus]::Plan([string[]]@('verify|Check the result')) }
            'ScanTemplate' { [EventBus]::Plan([string[]]@('scan|Read the Excel file')) }
        }
    }

    # Only one run at a time may change Office on this PC. Returns the held lock, or $null when another run has it.
    static [object] TakeEngineLock() {
        try {
            $m = New-Object System.Threading.Mutex($false, 'Global\OfficeRescue.Engine')
            $got = $false
            try { $got = $m.WaitOne(0) }
            catch [System.Threading.AbandonedMutexException] { $got = $true }
            if ($got) { return $m }
            $m.Dispose()
            return $null
        }
        catch {
            # a lock that cannot be created must not stop the work
            return [object]'none'
        }
        return [object]'none'   # not reached; keeps every code path returning
    }

    static [void] ReleaseEngineLock([object]$lock) {
        if ($null -eq $lock) { return }
        if ($lock -is [System.Threading.Mutex]) {
            try { $lock.ReleaseMutex() } catch { }
            try { $lock.Dispose() } catch { }
        }
    }

    static [int] Dispatch([Ctx]$ctx) {
        $code = [int][ExitCode]::Failed
        if ($ctx.Demo) {
            [App]::PlanFor($ctx)
            return ([DemoEngine]::new($ctx)).Run()
        }
        [App]::PlanFor($ctx)
        $lock = $null
        if ((@('Auto', 'Clean', 'Install') -contains $ctx.Mode) -and (-not $ctx.DryRun) -and $ctx.WorkProblem) {
            [Ui]::Fail($ctx.WorkProblem)
            $ctx.ResultMessage = 'Nothing was changed. ' + $ctx.WorkProblem + ' Restart Windows and try again; if it keeps happening, run "Check and fix this PC" and send the report.'
            return [int][ExitCode]::Failed
        }
        if ((@('Auto', 'Clean', 'Install') -contains $ctx.Mode) -and $ctx.DryRun) {
            [Ui]::Choice('Preview only: nothing on this PC is changed. The steps show what a real run would do.')
        }
        if ((@('Auto', 'Clean', 'Install', 'Repair') -contains $ctx.Mode) -and (-not $ctx.DryRun)) {
            $lock = [App]::TakeEngineLock()
            if ($null -eq $lock) {
                [Ui]::Fail('Another OfficeRescue run is already working on this PC. Wait for it to finish (or close its window), then try again.')
                $ctx.ResultMessage = 'Another OfficeRescue run is already working on this PC. Wait for it to finish, then try again.'
                return [int][ExitCode]::Failed
            }
        }
        try {
            switch ($ctx.Mode) {
                'Gui' { $code = [App]::Gui($ctx) }
                'GuiCheck' { $code = ([GuiCheck]::new($ctx)).Run() }
                'Menu' { $code = [App]::Menu($ctx) }
                'Diagnose' { $code = [App]::Diagnose($ctx, '') }
                'Repair' { $code = [App]::Repair($ctx) }
                'Clean' { $code = [App]::Clean($ctx) }
                'Install' { $code = [App]::Install($ctx) }
                'Auto' { $code = [App]::Auto($ctx) }
                'Verify' { $code = [App]::Verify($ctx, $null) }
                'Shortcut' { $code = [App]::Shortcut($ctx) }
                'ScanTemplate' { $code = [App]::TemplateMode($ctx) }
                'SelfTest' {
                    [SelfTest]::ScriptPath = [string]$ctx.ScriptPath
                    if ([SelfTest]::RunAll() -eq 0) { $code = [int][ExitCode]::Success } else { $code = [int][ExitCode]::Failed }
                }
            }
        }
        finally { [App]::ReleaseEngineLock($lock) }
        return $code
    }

    static [int] TemplateMode([Ctx]$ctx) {
        [Ui]::Head('Excel template: which Office version does it need?')
        [EventBus]::Phase('scan', 'start', 'Reading the Excel file')
        $need = [App]::ScanTemplate($ctx)
        if ($need -ge 0) {
            $level = [FunctionTable]::LevelName($need)
            if ([EventBus]::Enabled) {
                $res = [TemplateScanner]::Scan(([string]$ctx.TemplatePath).Trim().Trim([char]'"'))
                $lines = [TemplateScanner]::Lines($res, [System.IO.Path]::GetFileName([string]$ctx.TemplatePath))
                $suggest = ''
                foreach ($l in $lines) { if ($l.StartsWith('Suggested -Product:')) { $suggest = $l } }
                [EventBus]::Emit('finding', @{ id = 'TEMPLATE.LEVEL'; severity = 'Info'; title = ('Minimum edition for this file: ' + $level); detail = ($lines -join [Environment]::NewLine); fix = $suggest; blocking = $false })
            }
            [EventBus]::Phase('scan', 'ok', ('Needs ' + $level))
            $ctx.ResultMessage = 'This Excel file needs: ' + $level + '.'
            return [int][ExitCode]::Success
        }
        if ([string]::IsNullOrWhiteSpace($ctx.TemplatePath) -and (-not $ctx.Interactive)) {
            $ctx.ResultMessage = 'Choose an Excel file first.'
            return [int][ExitCode]::Usage
        }
        [EventBus]::Phase('scan', 'fail', 'The file could not be read')
        $ctx.ResultMessage = 'The Excel file could not be read. Is it open in Excel, protected by a password, or not a real .xlsx file?'
        return [int][ExitCode]::Failed
    }

    # Opens the window; the text menu is the fallback when the window cannot be created.
    static [int] Gui([Ctx]$ctx) {
        $problem = ''
        try {
            $gui = [GuiApp]::new($ctx)
            return $gui.Run()
        }
        catch { $problem = $_.Exception.Message }
        [void][NativeProbe]::ShowConsole($true)
        $ctx.Log.Error('window failed: ' + $problem)
        try { [System.IO.File]::AppendAllText([EnvUtil]::Join([System.IO.Path]::GetTempPath(), 'OfficeRescue-gui-error.log'), ([datetime]::Now.ToString('s') + '  ' + $problem + [Environment]::NewLine)) } catch { }
        [Ui]::Fail('The window could not be opened: ' + $problem)
        [Ui]::Info('Using the text menu instead. (Details were saved in OfficeRescue-gui-error.log in your Temp folder.)')
        $ctx.Mode = 'Menu'
        $ctx.Interactive = $true
        return [App]::Menu($ctx)
    }

    static [int] Shortcut([Ctx]$ctx) {
        $made = [ShortcutMaker]::Create($ctx)
        if ($made.Length -gt 0) {
            [Ui]::Ok('Shortcut created: ' + $made)
            $ctx.ResultMessage = 'Shortcut created on your desktop.'
            return [int][ExitCode]::Success
        }
        [Ui]::Fail('Could not create the shortcut: ' + [ShortcutMaker]::LastError)
        $ctx.ResultMessage = 'Could not create the shortcut.'
        return [int][ExitCode]::Failed
    }

    static [int] Run([Ctx]$ctx, [string]$workReq, [string]$outReq) {
        [App]::EnableTls()
        [App]::Prepare($ctx, $workReq, $outReq)
        [App]::Banner($ctx)
        [EventBus]::Emit('hello', @{ version = $ctx.Version; mode = $ctx.Mode; elevated = $ctx.IsAdmin; powershell = $ctx.PSVer; demo = $ctx.Demo; workDir = $ctx.WorkDir; outDir = $ctx.OutDir })
        $code = [int][ExitCode]::Failed
        try { $code = [App]::Dispatch($ctx) }
        catch {
            [Ui]::Fail('Unexpected error: ' + $_.Exception.Message)
            $ctx.Log.Error('unexpected error: ' + $_.Exception.Message)
            $ctx.Log.Error([string]$_.ScriptStackTrace)
            $ctx.ResultMessage = 'The tool hit an unexpected error: ' + $_.Exception.Message
            $code = [int][ExitCode]::Failed
        }
        [Ui]::Line('', '')
        if ($ctx.Log.Path) { [Ui]::Info('Log file: ' + $ctx.Log.Path) }
        $good = ($code -eq [int][ExitCode]::Success -or $code -eq [int][ExitCode]::RestartNeeded)
        if ([string]::IsNullOrEmpty($ctx.ResultMessage)) {
            if ($good) { $ctx.ResultMessage = 'Done.' } else { $ctx.ResultMessage = 'It did not finish. See the details above.' }
        }
        [EventBus]::Done($code, $good, ($code -eq [int][ExitCode]::RestartNeeded), $ctx.ResultMessage)
        return $code
    }
}
# Entry point. Plain script code on purpose: it is the only place that can see the
# param block, so it copies every parameter into the Ctx object the classes use.
$script:RescueExit = 1
try {
    $runMode = $Mode
    $demoRun = (-not [string]::IsNullOrEmpty($Demo))
    if ((-not $script:OnWindows) -and (@('SelfTest', 'ScanTemplate') -notcontains $runMode) -and (-not $demoRun)) {
        Write-Host 'OfficeRescue manages Microsoft Office, so it needs Windows. On this system only -Mode SelfTest and -Mode ScanTemplate (and -Demo) work.' -ForegroundColor Yellow
        $script:RescueExit = 2
    }
    else {
        $interactive = $false
        try { $interactive = ([Environment]::UserInteractive -and (-not [Console]::IsInputRedirected)) } catch { $interactive = $false }
        if ($Host.Name -match 'ISE') { $interactive = $true }
        if ($EventStream) {
            $interactive = $false
            [EventBus]::Enabled = $true
        }
        if (($runMode -eq 'Menu') -and (-not $interactive)) { $runMode = 'Diagnose' }
        if (($runMode -eq 'Gui') -and ((-not [Environment]::UserInteractive) -or $EventStream)) { $runMode = 'Diagnose' }

        $main = [Ctx]::new()
        $main.Mode = $runMode
        if ($PSCommandPath) { $main.ScriptDir = Split-Path -Parent $PSCommandPath } else { $main.ScriptDir = (Get-Location).Path }
        $main.Version = $script:ToolVersion
        $main.PSVer = $PSVersionTable.PSVersion.ToString()
        $main.PSEdition = [string]$PSVersionTable.PSEdition
        $main.IsAdmin = [bool](Test-RescueAdmin)
        $main.Interactive = $interactive
        $main.EventStream = $EventStream.IsPresent
        $main.Deep = $Deep.IsPresent
        $main.DryRun = $DryRun.IsPresent
        $main.Yes = $Yes.IsPresent
        $main.Force = $Force.IsPresent
        $main.Aggressive = $Aggressive.IsPresent
        $main.Escalate = ($Aggressive.IsPresent -or (($runMode -eq 'Auto') -and (-not $NoEscalate.IsPresent)))
        $main.Silent = $Silent.IsPresent
        $main.NoUpdates = $NoUpdates.IsPresent
        $main.NoRestorePoint = $NoRestorePoint.IsPresent
        $main.NoClipboard = $NoClipboard.IsPresent -or $EventStream.IsPresent
        $main.HideConsole = $HideConsole.IsPresent
        $main.KeepSource = $KeepSource.IsPresent
        $main.SkipSig = $SkipSignatureCheck.IsPresent
        $main.OdtPath = $OdtPath
        $main.ProductKey = $Product
        $main.Arch = $Architecture
        $main.Channel = $Channel
        $main.Language = $Language
        $main.Apps = $Apps
        $main.AddOns = $AddOns
        $main.TemplatePath = $TemplatePath
        $main.Fix = $Fix
        $main.StallMinutes = $StallMinutes
        $main.MaxAttempts = $MaxAttempts
        $main.Demo = $Demo
        $main.DemoFast = $DemoFast.IsPresent
        $main.CancelFile = $CancelFile
        $main.ParentPid = $ParentPid
        $main.ScriptPath = [string]$PSCommandPath
        $script:RescueExit = [App]::Run($main, $WorkDir, $OutDir)
    }
}
catch {
    $script:StartFailure = $_.Exception.Message
    if ($script:StartFailure -match '^$') { $script:StartFailure = [string]$_ }
    try { [System.IO.File]::AppendAllText((Join-Path ([System.IO.Path]::GetTempPath()) 'OfficeRescue-gui-error.log'), ([datetime]::Now.ToString('s') + '  ' + $script:StartFailure + [Environment]::NewLine)) } catch { }
    if ($Mode -eq 'Gui') {
        try { [void][NativeProbe]::ShowConsole($true) } catch { }
    }
    Write-Host ('OfficeRescue stopped: ' + $script:StartFailure) -ForegroundColor Red
    $script:RescueExit = 1
}

# a window that was opened for the user (and would vanish at once) waits for a key press
$windowOwned = ($ElevatedChild -or ($Mode -eq 'Gui')) -and [Environment]::UserInteractive -and (-not $EventStream) -and (-not $Yes)
if ($windowOwned -and (($script:RescueExit -ne 0) -and ($script:RescueExit -ne 10)) -and (-not [string]::IsNullOrEmpty($script:StartFailure))) {
    try { [void](Read-Host 'Press Enter to close this window') } catch { }
}
elseif ($ElevatedChild -and ($Mode -ne 'Gui') -and [Environment]::UserInteractive -and (-not $EventStream)) {
    try { [void](Read-Host 'Press Enter to close this window') } catch { }
}
exit $script:RescueExit
