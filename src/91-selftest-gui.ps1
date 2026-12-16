# Tests for everything the window is built on. None of them needs a screen: the model, the options, the
# markup (as XML) and the whole engine-to-window pipeline (a real child process playing scripted runs)
# can all be checked on any computer. What only Windows can check is done by -Mode GuiCheck.
class GuiSelfTest {
    static [hashtable] E([string]$type, [hashtable]$data) {
        $h = @{ t = $type }
        if ($null -ne $data) { foreach ($k in $data.Keys) { $h[[string]$k] = $data[$k] } }
        return $h
    }

    static [datetime] T0() { return [datetime]'2026-01-01T10:00:00' }

    static [void] TestArgs() {
        [Ui]::Step('Command-line quoting for the engine process')
        [SelfTest]::Eq('plain text is quoted', [ArgLine]::Quote('abc'), '"abc"')
        [SelfTest]::Eq('spaces survive', [ArgLine]::Quote('C:\Program Files\x'), '"C:\Program Files\x"')
        [SelfTest]::Eq('a trailing backslash is doubled', [ArgLine]::Quote('C:\dir\'), '"C:\dir\\"')
        [SelfTest]::Eq('quotes inside are escaped', [ArgLine]::Quote('say "hi"'), '"say \"hi\""')
        [SelfTest]::Eq('backslashes before a quote are doubled', [ArgLine]::Quote('a\"b'), '"a\\\"b"')
        [SelfTest]::Eq('empty value', [ArgLine]::Quote(''), '""')
        [SelfTest]::Eq('flags stay bare, values are quoted', [ArgLine]::Join([string[]]@('-Mode', 'Auto', '-File', 'C:\a b\x.ps1')), '-Mode "Auto" -File "C:\a b\x.ps1"')
    }

    static [void] TestEventLines() {
        [Ui]::Step('Engine events: written by the engine, read by the window')
        $original = 'quote " backslash \ tab ' + [char]9 + ' new' + [char]10 + 'line caf' + [char]0xE9 + ' <b> & {x}'
        $sw = [System.IO.StringWriter]::new()
        $old = [Console]::Out
        $was = [EventBus]::Enabled
        [EventBus]::Enabled = $true
        [Console]::SetOut($sw)
        try {
            [EventBus]::Emit('log', @{ level = 'info'; text = $original })
            [EventBus]::Emit('finding', @{ id = 'X.1'; severity = 'Warn'; title = 'T'; detail = 'D'; fix = 'F'; blocking = $true })
            [EventBus]::Plan([string[]]@('a|First', 'b|Second'))
            [EventBus]::Emit('progress', @{ text = 'Checking: disk'; done = 3; total = 15 })
        }
        finally {
            [Console]::SetOut($old)
            [EventBus]::Enabled = $was
        }
        $lines = @($sw.ToString() -split "\r?\n" | Where-Object { $_.Length -gt 0 })
        [SelfTest]::Eq('four events were written', $lines.Count, 4)
        [SelfTest]::Check('every line is plain ASCII', (-not ($lines -join '').ToCharArray().Where({ [int]$_ -gt 126 }).Count), '')
        $e0 = [EventLine]::Parse([string]$lines[0])
        [SelfTest]::Check('log event is read back', ($null -ne $e0 -and $e0['t'] -eq 'log'), '')
        [SelfTest]::Check('awkward text survives the round trip exactly', ($null -ne $e0 -and [string]$e0['text'] -ceq $original), '')
        $e1 = [EventLine]::Parse([string]$lines[1])
        [SelfTest]::Check('booleans stay booleans', ($null -ne $e1 -and [EventData]::Flag($e1, 'blocking')), '')
        $e2 = [EventLine]::Parse([string]$lines[2])
        $phases = [EventData]::List($e2, 'phases')
        [SelfTest]::Eq('plan carries both steps', $phases.Count, 2)
        [SelfTest]::Check('plan steps are hashtables with id and title', (($phases[1] -is [hashtable]) -and $phases[1]['title'] -eq 'Second'), '')
        $e3 = [EventLine]::Parse([string]$lines[3])
        [SelfTest]::Eq('numbers are numbers', ([EventData]::Number($e3, 'total') + [EventData]::Number($e3, 'done')), 18)
        [SelfTest]::Check('a line without the prefix is not an event', ($null -eq [EventLine]::Parse('Downloading 12%')), '')
        [SelfTest]::Check('broken JSON is not an event and does not throw', ($null -eq [EventLine]::Parse([EventBus]::Prefix + '{"t":"log",')), '')
        [SelfTest]::Check('an empty line is not an event', ($null -eq [EventLine]::Parse('')), '')
        [SelfTest]::Eq('missing keys read as empty text', [EventData]::Text(@{ a = 1 }, 'b'), '')
        [SelfTest]::Eq('missing keys read as zero', [EventData]::Number(@{ a = 1 }, 'b'), 0)
    }

    static [void] TestModel() {
        [Ui]::Step('Run model: what the window shows, built only from engine events')
        $t0 = [GuiSelfTest]::T0()
        $m = [RunModel]::new()
        $m.StartedAt = $t0
        $m.LastEventAt = $t0
        $m.Action = 'Auto'
        $m.Title = 'Fix Office'
        $plan = @{ phases = @(@{ id = 'preflight'; title = 'Check this PC' }, @{ id = 'download'; title = 'Download Office' }, @{ id = 'verify'; title = 'Check the result' }) }
        $m.Apply([GuiSelfTest]::E('plan', $plan), $t0)
        [SelfTest]::Eq('steps come from the plan', $m.Steps.Count, 3)
        [SelfTest]::Eq('steps start as pending', $m.Steps[0].State, 'pending')
        $m.Apply([GuiSelfTest]::E('phase', @{ id = 'preflight'; state = 'start'; note = 'Checking' }), $t0)
        [SelfTest]::Eq('a started step is running', $m.Steps[0].State, 'start')
        [SelfTest]::Eq('step counter', $m.StepOf(), 'Step 1 of 3')
        [SelfTest]::Eq('phase title is remembered', $m.PhaseTitle, 'Check this PC')
        $m.Apply([GuiSelfTest]::E('phase', @{ id = 'preflight'; state = 'ok'; note = 'Nothing in the way' }), $t0)
        [SelfTest]::Eq('a finished step is ok', $m.Steps[0].State, 'ok')
        [SelfTest]::Eq('the note is kept', $m.Steps[0].Note, 'Nothing in the way')
        $m.Apply([GuiSelfTest]::E('phase', @{ id = 'surprise'; state = 'start'; note = '' }), $t0)
        [SelfTest]::Eq('a step the plan did not announce is added', $m.Steps.Count, 4)
        [SelfTest]::Eq('an unknown step is shown by its id', $m.Steps[3].Title, 'surprise')
        $m.Apply([GuiSelfTest]::E('phase', @{ id = 'diagnose'; state = 'start'; note = '' }), $t0)
        [SelfTest]::Eq('the engine''s own extra step gets a readable title', $m.Steps[4].Title, 'Look for the reason')

        $m.Apply([GuiSelfTest]::E('phase', @{ id = 'download'; state = 'start'; note = 'Downloading from Microsoft' }), $t0)
        $live = $m.Live($t0.AddSeconds(3))
        [SelfTest]::Eq('before the first sign of life the badge says WORKING', $live.Headline, 'WORKING')
        $silent = $m.Live($t0.AddSeconds(45))
        [SelfTest]::Eq('45 seconds of silence from the engine says NO NEWS', $silent.Headline, 'NO NEWS')
        [SelfTest]::Eq('...in a warning tone', $silent.Tone, 'warn')
        [SelfTest]::Has('...and explains it', $silent.Detail, 'heard nothing')

        $pulse = @{ label = 'Download'; state = 'Active'; text = 'Downloading'; why = 'files are being written'; elapsed = 60; bytes = 1350000000; files = 9; rate = 9000000; io = 400000; idle = 0; procs = 2 }
        $m.Apply([GuiSelfTest]::E('pulse', $pulse), $t0.AddSeconds(60))
        $a = $m.Live($t0.AddSeconds(60))
        [SelfTest]::Eq('Active is LIVE', $a.Headline, 'LIVE')
        [SelfTest]::Eq('LIVE is good news', $a.Tone, 'good')
        [SelfTest]::Check('LIVE draws a tall, fast trace', ($a.Amplitude -ge 0.9 -and $a.Speed -ge 1.2), '')
        [SelfTest]::Has('the reason is shown', $a.Detail, 'files are being written')
        $hint = $m.Hint($t0.AddSeconds(60))
        [SelfTest]::Has('download hint counts minutes from the measured speed', $hint, 'About 3 min left')
        [SelfTest]::Has('...and names the usual size', $hint, '2.')

        $pulse['state'] = 'Busy'
        $m.Apply([GuiSelfTest]::E('pulse', $pulse), $t0.AddSeconds(61))
        [SelfTest]::Eq('Busy is WORKING', $m.Live($t0.AddSeconds(61)).Headline, 'WORKING')
        $pulse['state'] = 'Waiting'
        $pulse['idle'] = 40
        $m.Apply([GuiSelfTest]::E('pulse', $pulse), $t0.AddSeconds(62))
        $w = $m.Live($t0.AddSeconds(62))
        [SelfTest]::Eq('Waiting is WAITING', $w.Headline, 'WAITING')
        [SelfTest]::Has('the idle time is part of the message', $w.Detail, '40s ago')
        [SelfTest]::Has('...and keeps growing without a new report', $m.Live($t0.AddSeconds(82)).Detail, '1m')
        $pulse['state'] = 'Quiet'
        $pulse['idle'] = 200
        $m.Apply([GuiSelfTest]::E('pulse', $pulse), $t0.AddSeconds(63))
        $q = $m.Live($t0.AddSeconds(63))
        [SelfTest]::Eq('Quiet is NO SIGN', $q.Headline, 'NO SIGN')
        [SelfTest]::Check('NO SIGN draws an almost flat trace', ($q.Amplitude -lt 0.1), '')
        $pulse['state'] = 'Stalled'
        $m.Apply([GuiSelfTest]::E('pulse', $pulse), $t0.AddSeconds(64))
        $s = $m.Live($t0.AddSeconds(64))
        [SelfTest]::Eq('Stalled is STUCK', $s.Headline, 'STUCK')
        [SelfTest]::Eq('STUCK is red', $s.Tone, 'bad')
        [SelfTest]::Eq('STUCK draws a flat line', $s.Amplitude, 0)

        $m.Apply([GuiSelfTest]::E('progress', @{ text = 'Checking: disk'; done = 3; total = 15 }), $t0.AddSeconds(65))
        [SelfTest]::Eq('progress text is kept', $m.ProgressText, 'Checking: disk')
        [SelfTest]::Eq('progress total is kept', $m.ProgressTotal, 15)

        $f = @{ id = 'SEC.AV.UNWANTED'; severity = 'Fail'; title = 'Segurazo is installed'; detail = 'd'; fix = 'f'; blocking = $true }
        $m.Apply([GuiSelfTest]::E('finding', $f), $t0.AddSeconds(66))
        $f['title'] = 'Segurazo is installed (again)'
        $m.Apply([GuiSelfTest]::E('finding', $f), $t0.AddSeconds(67))
        [SelfTest]::Eq('a finding with the same id replaces the old one', $m.Findings.Count, 1)
        [SelfTest]::Check('blocking is remembered', $m.HasBlockingFinding(), '')
        $c = @{ id = 'DISK.ERRORS'; strength = 3; title = 'The disk has errors'; detail = 'detail'; fix = 'Back up your files.'; noRetry = $true; restart = $false }
        $m.Apply([GuiSelfTest]::E('cause', $c), $t0.AddSeconds(68))
        [SelfTest]::Eq('a cause is stored', $m.Causes.Count, 1)
        [SelfTest]::Eq('strength 3 is shown in words', $m.Causes[0].StrengthText(), 'shown by evidence from this run')
        [SelfTest]::Check('a cause can forbid a retry', $m.CauseForbidsRetry(), '')
        $m.Apply([GuiSelfTest]::E('counts', @{ critical = 0; fail = 1; warn = 2; pass = 30 }), $t0.AddSeconds(69))
        [SelfTest]::Check('counts are kept', ($m.HasCounts -and $m.CountPass -eq 30 -and $m.CountWarn -eq 2), '')
        $m.Apply([GuiSelfTest]::E('report', @{ txt = 'C:\r\a.txt'; json = 'C:\r\a.json' }), $t0.AddSeconds(70))
        [SelfTest]::Eq('report path is kept', $m.ReportTxt, 'C:\r\a.txt')
        $version = $m.Version
        $m.Apply([GuiSelfTest]::E('nonsense', @{ x = 1 }), $t0.AddSeconds(71))
        [SelfTest]::Check('an unknown event is counted and does not break anything', ($m.Version -eq $version + 1), '')
        $m.Apply($null, $t0)
        [SelfTest]::Eq('a null event is ignored', $m.Version, ($version + 1))

        $m.Apply([GuiSelfTest]::E('done', @{ code = 1; ok = $false; restart = $false; message = 'Nothing was changed.' }), $t0.AddSeconds(72))
        [SelfTest]::Check('done ends the run', $m.Finished, '')
        [SelfTest]::Eq('a failed run says so', $m.Outcome, 'failed')
        [SelfTest]::Eq('the badge says FAILED', $m.Live($t0.AddSeconds(73)).Headline, 'FAILED')
        $running = 0
        foreach ($st in $m.Steps) { if ($st.State -eq 'start') { $running++ } }
        [SelfTest]::Eq('no step is left "running" after the end', $running, 0)
        [SelfTest]::Eq('steps that were never reached are marked as skipped', $m.Steps[2].State, 'skip')
        [SelfTest]::Has('the next step names the cause fix and forbids a retry', $m.Next(), 'Do not run it again before this is fixed: Back up your files.')
        [SelfTest]::Eq('elapsed time stops at the end', [int]$m.ElapsedSeconds($t0.AddSeconds(500)), 72)
        $m.Cancelled('x', $t0)
        [SelfTest]::Eq('a finished run cannot be cancelled again', $m.Outcome, 'failed')

        $ok = [RunModel]::new()
        $ok.Action = 'Install'
        $ok.Apply([GuiSelfTest]::E('done', @{ code = 0; ok = $true; restart = $false; message = 'Office is installed.' }), $t0)
        [SelfTest]::Eq('a good run says ok', $ok.Outcome, 'ok')
        [SelfTest]::Eq('the badge says DONE', $ok.Live($t0).Headline, 'DONE')
        [SelfTest]::Has('the next step is to activate', $ok.Next(), 'activate')
        [SelfTest]::Has('...and never claims OfficeRescue does it', $ok.Next(), 'never activates')
        $rs = [RunModel]::new()
        $rs.Apply([GuiSelfTest]::E('done', @{ code = 10; ok = $true; restart = $true; message = 'Restart.' }), $t0)
        [SelfTest]::Eq('exit code 10 means restart', $rs.Outcome, 'restart')
        [SelfTest]::Has('the restart advice is explicit', $rs.Next(), 'Restart Windows now')
        $cn = [RunModel]::new()
        $cn.Apply([GuiSelfTest]::E('done', @{ code = 3; ok = $false; restart = $false; message = 'Cancelled.' }), $t0)
        [SelfTest]::Eq('exit code 3 means cancelled', $cn.Outcome, 'cancelled')
        $cr = [RunModel]::new()
        $cr.Apply([GuiSelfTest]::E('phase', @{ id = 'install'; state = 'start'; note = '' }), $t0)
        $cr.Crash('The engine stopped.', 1, [string[]]@('boom'), $t0)
        [SelfTest]::Eq('a crash is its own outcome', $cr.Outcome, 'crashed')
        [SelfTest]::Eq('the running step is closed as failed', $cr.Steps[0].State, 'fail')
        [SelfTest]::Has('the next step says what to send', $cr.Next(), 'Copy summary')
        $cs = [RunModel]::new()
        $cs.Apply([GuiSelfTest]::E('cause', @{ id = 'X'; strength = 2; title = 't'; detail = ''; fix = 'Free some space.'; noRetry = $false; restart = $true }), $t0)
        $cs.Apply([GuiSelfTest]::E('done', @{ code = 1; ok = $false; restart = $false; message = 'm' }), $t0)
        [SelfTest]::Has('a cause that needs a restart says so first', $cs.Next(), 'Restart Windows first. Free some space.')
        [SelfTest]::Check('...and the restart button is offered', $cs.CauseNeedsRestart(), '')

        $ring = [RunModel]::new()
        for ($i = 0; $i -lt 3100; $i++) { $ring.AddRaw('line ' + [string]$i, $t0) }
        [SelfTest]::Check('the log keeps at most 3000 rows', ($ring.Log.Count -le 3000), ('rows: ' + [string]$ring.Log.Count))
        [SelfTest]::Eq('...but counts every row ever added', $ring.LogSeq, 3100)
        [SelfTest]::Eq('the newest row is the last one added', $ring.LogTail(1)[0].Text, 'line 3099')
        [SelfTest]::Eq('tail of 0 rows is empty', $ring.LogTail(0).Length, 0)

        $st2 = [RunModel]::new()
        $st2.AskedToStop($t0)
        $stop = $st2.Live($t0)
        [SelfTest]::Eq('after pressing Stop the badge says STOPPING', $stop.Headline, 'STOPPING')
    }

    static [void] TestOptions() {
        [Ui]::Step('Launch options: what the window asks the engine to do')
        $o = [LaunchOptions]::new()
        [SelfTest]::Eq('default product label', $o.ProductLabel(), [Catalog]::Find('M365-Home').Label)
        [SelfTest]::Eq('default apps are the three core apps', $o.AppsLabel(), 'Word, Excel, PowerPoint')
        [SelfTest]::Eq('the defaults have no problems', $o.Problems().Length, 0)
        [SelfTest]::Check('Fix changes the system', $o.ChangesSystem(), '')
        [SelfTest]::Has('the summary names what will be installed', $o.Summary(), 'Word, Excel, PowerPoint')
        $ask = $o.Confirmation()
        [SelfTest]::Has('the question lists the removal', $ask, 'Remove the Microsoft Office')
        [SelfTest]::Has('...the install', $ask, 'Download and install')
        [SelfTest]::Has('...the time it takes', $ask, '30 to 90 minutes')
        [SelfTest]::Has('...that documents are not touched', $ask, 'documents are not touched')
        [SelfTest]::Has('...that Office is never activated', $ask, 'never activates')
        $o.DryRun = $true
        [SelfTest]::Check('a preview changes nothing', (-not $o.ChangesSystem()), '')
        [SelfTest]::Eq('...and asks nothing', $o.Confirmation(), '')
        [SelfTest]::Has('...and says so', $o.Summary(), 'Preview only')
        $o.DryRun = $false
        $o.Action = 'Diagnose'
        [SelfTest]::Check('a check changes nothing', (-not $o.ChangesSystem()), '')
        [SelfTest]::Eq('...and asks nothing first', $o.Confirmation(), '')
        $o.Action = 'Clean'
        [SelfTest]::Check('Remove changes the system', $o.ChangesSystem(), '')
        [SelfTest]::Lacks('...but does not promise an install', $o.Confirmation(), 'Download and install')
        $o.Action = 'Auto'
        $o.Demo = 'Success'
        [SelfTest]::Check('a demo changes nothing', (-not $o.ChangesSystem()), '')
        $o.Demo = ''

        # what is on this PC shapes the question
        [SelfTest]::Lacks('the summary has no double brackets', $o.Summary(), ') (')
        [SelfTest]::Has('...the data it downloads', $o.Confirmation(), 'about 3 GB')
        $o.OpenApps = [string[]]@('Word', 'Excel')
        [SelfTest]::Has('open apps are named before they are closed', $o.Confirmation(), 'Open now: Word, Excel')
        $o.OpenApps = [string[]]@()
        $o.AutoProduct = '2021-Home'
        $o.AutoSource = 'installed'
        $o.Installed = [string[]]@('HomeStudent2021Retail', 'VisioPro2021Retail')
        [SelfTest]::Eq('"Choose for me" is the Office on this PC', $o.ProductLabel(), [Catalog]::Find('2021-Home').Label)
        [SelfTest]::Lacks('...so nothing is said about replacing it', $o.Confirmation(), 'replaced by')
        [SelfTest]::Has('Visio on this PC is mentioned', $o.Confirmation(), 'Tick Visio')
        $o.AddOns = [string[]]@('Visio')
        [SelfTest]::Lacks('...not when Visio is ticked', $o.Confirmation(), 'Tick Visio')
        $o.AddOns = [string[]]@()
        $o.Product = 'M365-Home'
        [SelfTest]::Has('replacing a bought Office with a subscription is pointed out', $o.Confirmation(), 'replaced by')
        $o.Action = 'Clean'
        [SelfTest]::Has('Remove says Visio goes too', $o.Confirmation(), 'Visio is on this PC and is removed too.')
        [SelfTest]::Lacks('...and nothing about downloading', $o.Confirmation(), 'about 3 GB')
        $o.Action = 'Diagnose'
        [SelfTest]::Eq('a check warns about nothing', $o.Warnings().Length, 0)
        $o = [LaunchOptions]::new()
        [SelfTest]::Eq('"Same as Windows" means MatchOS', [WpfView]::LanguageId(' Same as Windows '), 'MatchOS')
        [SelfTest]::Eq('...a typed id stays as it is', [WpfView]::LanguageId('fr-fr'), 'fr-fr')
        [SelfTest]::Has('the list says when nothing is known', [WpfView]::AutoLabel([OwnedOffice]::new()), 'Microsoft 365')
        $own = [OwnedOffice]::new()
        $own.Installed = [string[]]@('HomeBusiness2024Retail')
        [SelfTest]::Has('the list names the Office on this PC', [WpfView]::AutoLabel($own), 'Office Home & Business 2024, the Office on this PC')
        $own.Installed = [string[]]@()
        $own.Removed = [string[]]@('HomeBusiness2024Retail')
        [SelfTest]::Has('...or the one OfficeRescue removed', [WpfView]::AutoLabel($own), ', the Office this PC had')

        $o.Apps = [string[]]@()
        [SelfTest]::Eq('no apps chosen is a problem', $o.Problems().Length, 1)
        $o.Product = '2024-Word'
        [SelfTest]::Eq('...except for a single-app product', $o.Problems().Length, 0)
        $o.Product = 'Auto'
        $o.Apps = [string[]]@('Word')
        $o.Product = 'NoSuchProduct'
        [SelfTest]::Has('an unknown product is a problem', ($o.Problems() -join ' '), 'not recognised')
        $o.Product = 'Auto'
        foreach ($good in @('MatchOS', 'en-us', 'fr-fr,de-de', 'zh-hans-cn', ' en-us ')) {
            $o.Language = $good
            [SelfTest]::Eq('language accepted: [' + $good + ']', $o.Problems().Length, 0)
        }
        foreach ($badLang in @('', 'english', 'e', 'en-us,', 'en_us', '12-34')) {
            $o.Language = $badLang
            [SelfTest]::Check('language refused: [' + $badLang + ']', ($o.Problems().Length -ge 1), '')
        }
        $o.Language = 'MatchOS'
        $o.Action = 'ScanTemplate'
        [SelfTest]::Check('scanning a file needs a file', ($o.Problems().Length -ge 1), '')
        $o.TemplatePath = 'Z:\definitely\missing.xlsx'
        [SelfTest]::Has('a missing file is named', ($o.Problems() -join ' '), 'was not found')
        $o.TemplatePath = ''

        $o = [LaunchOptions]::new()
        $o.Apps = [string[]]@('Word', 'Outlook')
        $o.AddOns = [string[]]@('Visio')
        $o.Language = 'en-us, fr-fr'
        $o.DryRun = $true
        $o.Demo = 'Quiet'
        $o.DemoFast = $true
        $a = $o.ToArgs('C:\Tools\Office Rescue\OfficeRescue.ps1', 'C:\Temp\stop.flag', 'C:\Work Dir', 'C:\Out', 4242)
        $flat = ' ' + ($a -join ' ') + ' '
        [SelfTest]::Has('arguments: script', $flat, 'OfficeRescue.ps1')
        [SelfTest]::Has('arguments: event stream', $flat, ' -EventStream ')
        [SelfTest]::Has('arguments: no relaunch', $flat, ' -NoElevate ')
        [SelfTest]::Has('arguments: never prompts', $flat, ' -Yes ')
        [SelfTest]::Has('arguments: the stop flag', $flat, ' -CancelFile C:\Temp\stop.flag ')
        [SelfTest]::Has('arguments: parent pid', $flat, ' -ParentPid 4242 ')
        [SelfTest]::Has('arguments: apps joined by commas', $flat, ' -Apps Word,Outlook ')
        [SelfTest]::Has('arguments: add-ons', $flat, ' -AddOns Visio ')
        [SelfTest]::Has('arguments: spaces in the language list are removed', $flat, ' -Language en-us,fr-fr ')
        [SelfTest]::Has('arguments: dry run', $flat, ' -DryRun ')
        [SelfTest]::Has('arguments: demo', $flat, ' -Demo Quiet ')
        [SelfTest]::Has('arguments: fast demo', $flat, ' -DemoFast ')
        $line = [ArgLine]::Join($a)
        [SelfTest]::Has('the joined line quotes the script path', $line, '"C:\Tools\Office Rescue\OfficeRescue.ps1"')
        [SelfTest]::Has('...and the work folder', $line, '"C:\Work Dir"')
        $o2 = [LaunchOptions]::new()
        $b = ' ' + (($o2.ToArgs('x.ps1', '', '', '', 0)) -join ' ') + ' '
        [SelfTest]::Lacks('no parent pid when none is given', $b, '-ParentPid')
        [SelfTest]::Lacks('no demo switches for a real run', $b, '-Demo')
        [SelfTest]::Lacks('no dry-run unless asked', $b, '-DryRun')
        [SelfTest]::Lacks('Fix Office for me does not ask for the manual removal itself (the engine does it by default)', $b, '-Aggressive')

        # "More options": each action shows, and passes on, only the options that do something for it
        [SelfTest]::Eq('the check offers only the deeper checks', ([LaunchOptions]::OptionsFor('Diagnose') -join ','), 'Deep')
        [SelfTest]::Eq('"Check and repair my Office" has no options', [LaunchOptions]::OptionsFor('Verify').Length, 0)
        [SelfTest]::Eq('Remove Office: preview, restore point, leftovers', ([LaunchOptions]::OptionsFor('Clean') -join ','), 'Preview,NoRestore,NoEscalate')
        [SelfTest]::Lacks('Remove Office has no Excel file', ([LaunchOptions]::OptionsFor('Clean') -join ','), 'Template')
        [SelfTest]::Has('Install Office takes the Excel file', ([LaunchOptions]::OptionsFor('Install') -join ','), 'Template')
        [SelfTest]::Lacks('...but not the restore point (nothing is removed)', ([LaunchOptions]::OptionsFor('Install') -join ','), 'NoRestore')
        [SelfTest]::Eq('Fix Office for me has all but the deeper checks', [LaunchOptions]::OptionsFor('Auto').Length, 6)
        $d = [LaunchOptions]::new()
        $d.Action = 'Diagnose'
        $d.DryRun = $true
        $d.KeepSource = $true
        $d.Deep = $true
        $d.NoEscalate = $true
        $d.TemplatePath = 'Z:\gone.xlsx'
        $d.DropUnused()
        [SelfTest]::Check('boxes ticked under another action do not count for the check', ((-not $d.DryRun) -and (-not $d.KeepSource) -and (-not $d.NoEscalate) -and $d.TemplatePath.Length -eq 0), '')
        [SelfTest]::Check('...the deeper checks still do', $d.Deep, '')
        [SelfTest]::Eq('...so a hidden Excel file cannot block the start', $d.Problems().Length, 0)
        $r = [LaunchOptions]::new()
        $r.Action = 'Clean'
        $r.Deep = $true
        $r.DropUnused()
        $rm = ' ' + (($r.ToArgs('x.ps1', '', '', '', 0)) -join ' ') + ' '
        [SelfTest]::Has('Remove Office clears stubborn leftovers by hand', $rm, ' -Aggressive ')
        [SelfTest]::Lacks('...and the deeper checks are not passed on', $rm, '-Deep')
        [SelfTest]::Has('...the summary says leftovers go too', $r.Summary(), 'its leftovers')
        $r.NoEscalate = $true
        $rm = ' ' + (($r.ToArgs('x.ps1', '', '', '', 0)) -join ' ') + ' '
        [SelfTest]::Lacks('...unless "official removal only" is ticked', $rm, '-Aggressive')
        [SelfTest]::Has('...which is passed on', $rm, ' -NoEscalate ')
        [SelfTest]::Has('...and the summary says so', $r.Summary(), 'own tools only')

        # what each action means for the Office on this PC
        $n = [LaunchOptions]::new()
        $n.OfficeHere = $false
        [SelfTest]::Has('Fix Office for me on a PC without Office simply installs it', $n.OfficeNote(), 'simply installs it')
        [SelfTest]::Check('...which is plain information, not a caution', (-not $n.OfficeCaution()), '')
        [SelfTest]::Has('...and the question does not promise to remove an Office', $n.Confirmation(), 'Clear what is left of an old Office')
        [SelfTest]::Lacks('...that is not there', $n.Confirmation(), 'Remove the Microsoft Office that is on this PC')
        $n.Action = 'Verify'
        [SelfTest]::Check('checking an Office that is not there cannot start', (-not $n.Possible()), '')
        [SelfTest]::Has('...and the note points to step 2', $n.OfficeNote(), 'Step 2: Fix Office for me')
        $n.Action = 'Clean'
        [SelfTest]::Has('Remove Office without an installed Office still clears leftovers', $n.OfficeNote(), 'clears what is left')
        [SelfTest]::Check('...and can start', $n.Possible(), '')
        $n.OfficeHere = $true
        $n.Action = 'Auto'
        [SelfTest]::Has('Fix Office for me with Office installed says it reinstalls it', $n.OfficeNote(), 'removes it and installs it again')
        [SelfTest]::Check('...as a caution', $n.OfficeCaution(), '')
        $n.Action = 'Install'
        [SelfTest]::Has('Install Office next to an installed Office adds the apps', $n.OfficeNote(), 'adds the apps you choose')
        $n.Action = 'Diagnose'
        [SelfTest]::Eq('the check needs no note', $n.OfficeNote(), '')
        $n.Action = 'Verify'
        [SelfTest]::Check('checking an installed Office can start', $n.Possible(), '')
        [SelfTest]::Eq('...and needs no note', $n.OfficeNote(), '')
        $n.Demo = 'Success'
        $n.OfficeHere = $false
        [SelfTest]::Check('a demo can always start', $n.Possible(), '')
    }

    # the "can fix" list, repair runs and what comes next
    static [void] TestFixes() {
        [Ui]::Step('Fix it for me: offers, repair runs and the next step')
        $t0 = [GuiSelfTest]::T0()
        $m = [RunModel]::new()
        $m.Action = 'Diagnose'
        $m.Apply([GuiSelfTest]::E('offer', @{ id = 'SERVICES'; title = 'Turn needed Windows services back on'; what = 'w'; time = 'a few seconds'; minutes = 1; restart = $false; internet = $false; ticked = $true; caution = ''; reason = 'Windows Installer service is disabled' }), $t0)
        $m.Apply([GuiSelfTest]::E('offer', @{ id = 'WINHEALTH'; title = 'Repair Windows system files'; what = 'w'; time = '15 to 45 minutes'; minutes = 45; restart = $true; internet = $true; ticked = $true; caution = 'c'; reason = 'r' }), $t0)
        $m.Apply([GuiSelfTest]::E('offer', @{ id = 'WINHEALTH'; title = 'Repair Windows system files'; what = 'w2'; time = '15 to 45 minutes'; minutes = 45; restart = $true; internet = $true; ticked = $false; caution = 'c'; reason = 'r' }), $t0)
        [SelfTest]::Eq('offers are kept, once per repair', $m.Offers.Count, 2)
        [SelfTest]::Check('...the newest version wins', ((-not $m.Offers[1].Ticked) -and $m.Offers[1].What -eq 'w2'), '')
        [SelfTest]::Eq('...in the order they came', $m.Offers[0].Id, 'SERVICES')
        $m.Apply([GuiSelfTest]::E('health', @{ office = 'none'; blockers = 0 }), $t0)
        $m.Apply([GuiSelfTest]::E('done', @{ code = 0; ok = $true; restart = $false; message = 'No Office is installed yet.' }), $t0)
        [SelfTest]::Has('after a check with offers, the next step is to tick and fix', $m.Next(), 'Fix the ticked problems')
        [SelfTest]::Eq('no Office and nothing blocking: next is Fix Office for me', $m.NextAction(), 'Auto')
        $m.Apply([GuiSelfTest]::E('finding', @{ id = 'PEND.REBOOT'; severity = 'Fail'; title = 'restart pending'; detail = ''; fix = ''; blocking = $true }), $t0)
        [SelfTest]::Eq('...but not while something still blocks the install', $m.NextAction(), '')
        [SelfTest]::Check('a pending restart shows the restart button', $m.NeedsRestart(), '')

        $h = [RunModel]::new()
        $h.Action = 'Diagnose'
        $h.Apply([GuiSelfTest]::E('health', @{ office = 'healthy'; blockers = 0 }), $t0)
        $h.Apply([GuiSelfTest]::E('done', @{ code = 0; ok = $true; restart = $false; message = 'Office is installed and looks healthy. Nothing needs fixing.' }), $t0)
        [SelfTest]::Eq('a healthy Office needs no next step', $h.NextAction(), '')
        [SelfTest]::Has('...and the advice says nothing was changed', $h.Next(), 'Nothing was changed')
        [SelfTest]::Check('...and no restart', (-not $h.NeedsRestart()), '')

        $r = [RunModel]::new()
        $r.Action = 'Repair'
        $r.Apply([GuiSelfTest]::E('plan', @{ phases = @(@{ id = 'fix-services'; title = 'Turn needed Windows services back on' }, @{ id = 'fix-winhealth'; title = 'Repair Windows system files' }) }), $t0)
        $r.Apply([GuiSelfTest]::E('phase', @{ id = 'fix-services'; state = 'start'; note = '' }), $t0)
        $r.Apply([GuiSelfTest]::E('progress', @{ text = 'Windows repair (DISM): 62%, 4m'; done = 62; total = 100 }), $t0)
        [SelfTest]::Eq('repair progress is a percentage', $r.ProgressTotal, 100)
        $r.Apply([GuiSelfTest]::E('fixed', @{ id = 'SERVICES'; title = 'Turn needed Windows services back on'; state = 'fixed'; message = 'Turned back on: Windows Installer.'; restart = $false }), $t0)
        $r.Apply([GuiSelfTest]::E('fixed', @{ id = 'WINHEALTH'; title = 'Repair Windows system files'; state = 'fixed'; message = 'Repaired.'; restart = $true }), $t0)
        $r.Apply([GuiSelfTest]::E('health', @{ office = 'none'; blockers = 0 }), $t0)
        $r.Apply([GuiSelfTest]::E('done', @{ code = 10; ok = $true; restart = $true; message = 'All done.' }), $t0)
        [SelfTest]::Eq('each repair result is kept', $r.Fixes.Count, 2)
        [SelfTest]::Eq('a fixed repair is drawn in green', $r.Fixes[0].Tone(), 'good')
        [SelfTest]::Eq('...and labelled in words', $r.Fixes[0].Label(), 'Fixed')
        [SelfTest]::Check('a repair that needs a restart shows the restart button', $r.NeedsRestart(), '')
        [SelfTest]::Has('...and the advice says to restart, then what comes next', $r.Next(), 'Restart Windows now')
        [SelfTest]::Has('...which is Fix Office for me', $r.Next(), 'Fix Office for me')
        [SelfTest]::Eq('after the repairs, next is Fix Office for me', $r.NextAction(), 'Auto')
        $f2 = [FixRow]::new()
        $f2.State = 'failed'
        [SelfTest]::Eq('a failed repair is drawn in red', $f2.Tone(), 'bad')
        $r.Fixes.Add($f2)
        [SelfTest]::Eq('no next step while a repair failed', $r.NextAction(), '')
        [SelfTest]::Has('the summary lists the repairs', $r.SummaryText(), '[Fixed] Repair Windows system files')

        $cl = [RunModel]::new()
        $cl.Action = 'Clean'
        $cl.Apply([GuiSelfTest]::E('done', @{ code = 0; ok = $true; restart = $false; message = 'Office is removed.' }), $t0)
        [SelfTest]::Eq('after removing Office, next is Install Office', $cl.NextAction(), 'Install')
        $cr = [RunModel]::new()
        $cr.Action = 'Clean'
        $cr.Apply([GuiSelfTest]::E('done', @{ code = 10; ok = $true; restart = $true; message = 'Office is removed. Restart Windows.' }), $t0)
        [SelfTest]::Eq('...also when Windows must restart first', $cr.NextAction(), 'Install')
        $ar = [RunModel]::new()
        $ar.Action = 'Auto'
        $ar.Apply([GuiSelfTest]::E('plan', @{ phases = @(@{ id = 'preflight'; title = 'Check this PC' }, @{ id = 'install'; title = 'Install Office' }) }), $t0)
        $ar.Apply([GuiSelfTest]::E('done', @{ code = 10; ok = $true; restart = $true; message = 'Restart Windows first.' }), $t0)
        [SelfTest]::Eq('a fix stopped for a restart goes on after it', $ar.NextAction(), 'Auto')
        $ai = [RunModel]::new()
        $ai.Action = 'Auto'
        $ai.Apply([GuiSelfTest]::E('plan', @{ phases = @(@{ id = 'preflight'; title = 'Check this PC' }, @{ id = 'install'; title = 'Install Office' }) }), $t0)
        $ai.Apply([GuiSelfTest]::E('phase', @{ id = 'install'; state = 'ok'; note = 'Installed' }), $t0)
        $ai.Apply([GuiSelfTest]::E('done', @{ code = 10; ok = $true; restart = $true; message = 'Installed. Restart Windows.' }), $t0)
        [SelfTest]::Eq('...but not once Office is installed', $ai.NextAction(), '')
        $dm = [RunModel]::new()
        $dm.Action = 'Repair'
        $dm.Demo = $true
        $dm.Apply([GuiSelfTest]::E('fixed', @{ id = 'WINHEALTH'; title = 'x'; state = 'fixed'; message = 'm'; restart = $true }), $t0)
        $dm.Apply([GuiSelfTest]::E('done', @{ code = 10; ok = $true; restart = $true; message = 'demo' }), $t0)
        [SelfTest]::Eq('a demo never suggests a next step', $dm.NextAction(), '')
        $pv = [RunModel]::new()
        $pv.Action = 'Clean'
        $pv.Preview = $true
        $pv.Apply([GuiSelfTest]::E('choice', @{ text = 'Restore point: one would be made before Office is removed.' }), $t0)
        $pv.Apply([GuiSelfTest]::E('choice', @{ text = 'Restore point: one would be made before Office is removed.' }), $t0)
        $pv.Apply([GuiSelfTest]::E('choice', @{ text = 'Leftovers: only Microsoft''s own tools would be used. Anything they leave behind would stay.' }), $t0)
        $pv.Apply([GuiSelfTest]::E('done', @{ code = 0; ok = $true; restart = $false; message = 'Preview finished: nothing was removed.' }), $t0)
        [SelfTest]::Eq('what the options did is kept, each line once', $pv.Choices.Count, 2)
        [SelfTest]::Check('...and the view is told to draw it', $pv.DirtyChoices, '')
        [SelfTest]::Eq('a preview of Remove Office offers no "Next: Install Office"', $pv.NextAction(), '')
        [SelfTest]::Has('...and says nothing was changed', $pv.Next(), 'only a preview')
        [SelfTest]::Has('...and how to do it for real', $pv.Next(), 'untick "Preview only"')
        [SelfTest]::Has('the copied summary lists the options', $pv.SummaryText(), 'Your options: Leftovers')
        [SelfTest]::Has('...and says Windows is not really restarted', $dm.Next(), 'This was a demo')

        $a = [RunModel]::new()
        $a.Action = 'Auto'
        $a.Apply([GuiSelfTest]::E('plan', @{ phases = @(@{ id = 'preflight'; title = 'Check this PC' }, @{ id = 'clean'; title = 'Remove old Office' }) }), $t0)
        $a.Apply([GuiSelfTest]::E('phase', @{ id = 'preflight'; state = 'start'; note = '' }), $t0)
        $a.Apply([GuiSelfTest]::E('phase', @{ id = 'fix-dns'; state = 'start'; note = '' }), $t0)
        $a.Apply([GuiSelfTest]::E('phase', @{ id = 'fix-dns'; state = 'ok'; note = 'The cache is cleared.' }), $t0)
        $a.Apply([GuiSelfTest]::E('phase', @{ id = 'fix-clock'; state = 'start'; note = '' }), $t0)
        [SelfTest]::Eq('a repair made on the way sits right below the check', $a.Steps[1].Id, 'fix-dns')
        [SelfTest]::Eq('...the next one below it', $a.Steps[2].Id, 'fix-clock')
        [SelfTest]::Eq('...and the plan''s next step after them', $a.Steps[3].Id, 'clean')
        [SelfTest]::Eq('a repair step gets its readable title', $a.Steps[1].Title, ([RepairCatalog]::Find('DNS')).Title)
        $a.Apply([GuiSelfTest]::E('phase', @{ id = 'preflight'; state = 'note'; note = 'Checking this PC again' }), $t0)
        [SelfTest]::Eq('back to the check when it says so', $a.PhaseId, 'preflight')

        # what the window asks before repairs start
        $o = [LaunchOptions]::new()
        $o.Action = 'Repair'
        [SelfTest]::Has('nothing ticked is a problem', ($o.Problems() -join ' '), 'Tick at least one')
        $o.Fix = [string[]]@('WINHEALTH', 'DNS')
        [SelfTest]::Eq('the ticked repairs make no problem', $o.Problems().Length, 0)
        [SelfTest]::Check('repairs change the system', $o.ChangesSystem(), '')
        [SelfTest]::Eq('the headline', $o.Headline(), 'Fix this PC')
        $ask = $o.Confirmation()
        [SelfTest]::Has('the question lists the repairs in run order', $ask, '1. Clear the network name cache')
        [SelfTest]::Has('...with the time', $ask, '15 to 45 minutes')
        [SelfTest]::Has('...the restart', $ask, 'restart at the end')
        [SelfTest]::Has('...and to save work first', $ask, 'Save your work')
        $args1 = ' ' + ($o.ToArgs('x.ps1', '', '', '', 0) -join ' ') + ' '
        [SelfTest]::Has('arguments: repair mode', $args1, ' -Mode Repair ')
        [SelfTest]::Has('arguments: the ticked repairs', $args1, ' -Fix WINHEALTH,DNS ')
        $o.Fix = [string[]]@('OFFICEQUICK')
        $o.OpenApps = [string[]]@('Word')
        [SelfTest]::Has('Office''s repair names the open apps it closes', $o.Confirmation(), 'Open now: Word')
        $o.Fix = [string[]]@('DNS')
        [SelfTest]::Lacks('...other repairs do not close Office', $o.Confirmation(), 'Open now')
        $o.Fix = [string[]]@()
        $o.Demo = 'Fixes'
        [SelfTest]::Eq('a repair demo needs nothing ticked', $o.Problems().Length, 0)
        $d = [LaunchOptions]::new()
        $d.Action = 'Diagnose'
        [SelfTest]::Has('the check says it lists what can be fixed', $d.Summary(), 'what OfficeRescue can fix')
        [SelfTest]::Has('Fix Office says it fixes small problems first', ([LaunchOptions]::new()).Confirmation(), 'fix small problems')
    }

    static [void] TestDrawing() {
        [Ui]::Step('Drawing helpers (heartbeat trace, icon, markup)')
        $pts = [Heartbeat]::Points(0.0, 1.0, 200.0, 56.0, 100)
        $pairs = @($pts -split ' ')
        [SelfTest]::Eq('101 points for 100 samples', $pairs.Count, 101)
        [SelfTest]::Check('numbers use a dot and a comma between x and y', ($pts -match '^\d+\.\d,\d+\.\d( \d+\.\d,\d+\.\d)*$'), '')
        $ys = [System.Collections.Generic.List[double]]::new()
        foreach ($p in $pairs) { $ys.Add([double]::Parse($p.Split(',')[1], [System.Globalization.CultureInfo]::InvariantCulture)) }
        $min = ($ys | Measure-Object -Minimum).Minimum
        $max = ($ys | Measure-Object -Maximum).Maximum
        [SelfTest]::Check('the trace stays inside its box', ($min -ge 0 -and $max -le 56), ('min ' + [string]$min + ' max ' + [string]$max))
        [SelfTest]::Check('a full-strength beat has a clear spike', ($min -lt 12), ('highest point at y=' + [string]$min))
        $flat = [Heartbeat]::Points(0.3, 0.0, 200.0, 56.0, 100)
        $distinct = @($flat -split ' ' | ForEach-Object { $_.Split(',')[1] } | Sort-Object -Unique)
        [SelfTest]::Eq('zero amplitude is a flat line', $distinct.Count, 1)
        [SelfTest]::Check('the phase moves the trace', ([Heartbeat]::Points(0.0, 1.0, 200.0, 56.0, 100) -ne [Heartbeat]::Points(0.25, 1.0, 200.0, 56.0, 100)), '')
        [SelfTest]::Check('one full cycle gives the same trace again', ([Heartbeat]::Points(0.0, 1.0, 200.0, 56.0, 100) -eq [Heartbeat]::Points(1.0, 1.0, 200.0, 56.0, 100)), '')
        [SelfTest]::Check('the signal peaks at the R wave', ([Heartbeat]::Signal(0.42) -gt 0.9 -and [Heartbeat]::Signal(0.9) -lt 0.05), '')

        $png = [BrandIcon]::Png()
        [SelfTest]::Check('the embedded icon is a PNG', ($png.Length -gt 1000 -and $png[0] -eq 137 -and $png[1] -eq 80 -and $png[2] -eq 78 -and $png[3] -eq 71), ('length ' + [string]$png.Length))
        $ico = [BrandIcon]::Ico()
        [SelfTest]::Check('the .ico header is valid', ($ico[0] -eq 0 -and $ico[1] -eq 0 -and $ico[2] -eq 1 -and $ico[3] -eq 0 -and $ico[4] -eq 1 -and $ico[5] -eq 0), '')
        [SelfTest]::Eq('the .ico holds the PNG after a 22-byte header', $ico.Length, ($png.Length + 22))
        [SelfTest]::Eq('the picture offset is 22', $ico[18], 22)
        [SelfTest]::Check('the PNG bytes are copied unchanged', ($ico[22] -eq 137 -and $ico[$ico.Length - 1] -eq $png[$png.Length - 1]), '')

        $x = [GuiXaml]::Window()
        $doc = $null
        try { $doc = [xml]$x } catch { [SelfTest]::Check('the window markup is well-formed XML', $false, $_.Exception.Message) }
        if ($null -ne $doc) {
            [SelfTest]::Check('the window markup is well-formed XML', $true, '')
            $nm = [System.Xml.XmlNamespaceManager]::new($doc.NameTable)
            $nm.AddNamespace('x', 'http://schemas.microsoft.com/winfx/2006/xaml')
            $nm.AddNamespace('p', 'http://schemas.microsoft.com/winfx/2006/xaml/presentation')
            $declared = [System.Collections.Generic.List[string]]::new()
            foreach ($n in $doc.SelectNodes('//*[@x:Name]', $nm)) {
                $inTemplate = $false
                $anc = $n.ParentNode
                while ($null -ne $anc) {
                    if ($anc.LocalName -eq 'ControlTemplate') { $inTemplate = $true }
                    $anc = $anc.ParentNode
                }
                if (-not $inTemplate) { $declared.Add([string]$n.GetAttribute('Name', 'http://schemas.microsoft.com/winfx/2006/xaml')) }
            }
            $names = [string[]][GuiXaml]::Names()
            $missing = @($names | Where-Object { $declared -notcontains $_ })
            $extra = @($declared | Where-Object { $names -notcontains $_ })
            [SelfTest]::Check('every name the code looks up exists in the markup', ($missing.Count -eq 0), ('missing: ' + ($missing -join ', ')))
            [SelfTest]::Check('every named element is listed for the code', ($extra.Count -eq 0), ('not listed: ' + ($extra -join ', ')))
            [SelfTest]::Eq('no name is declared twice', @($declared | Select-Object -Unique).Count, $declared.Count)
            [SelfTest]::Eq('no name is listed twice', @($names | Select-Object -Unique).Count, $names.Count)
            $keys = [System.Collections.Generic.List[string]]::new()
            foreach ($n in $doc.SelectNodes('//*[@x:Key]', $nm)) { $keys.Add([string]$n.GetAttribute('Key', 'http://schemas.microsoft.com/winfx/2006/xaml')) }
            $unknown = [System.Collections.Generic.List[string]]::new()
            foreach ($mt in [regex]::Matches($x, '\{StaticResource\s+([A-Za-z0-9_]+)\}')) {
                $k = $mt.Groups[1].Value
                if ($keys -notcontains $k) { $unknown.Add($k) }
            }
            [SelfTest]::Check('every {StaticResource} points at a resource that exists', ($unknown.Count -eq 0), ($unknown -join ', '))
            [SelfTest]::Check('the markup uses no data binding (all text is set from code)', (-not $x.Contains('{Binding')), '')
            $targets = [System.Collections.Generic.List[string]]::new()
            foreach ($n in $doc.SelectNodes('//@TargetName', $nm)) { $targets.Add([string]$n.Value) }
            $tpl = @('Bd', 'Dot', 'Tx')
            $badTarget = @($targets | Where-Object { $tpl -notcontains $_ })
            [SelfTest]::Check('every trigger targets a part that exists in its template', ($badTarget.Count -eq 0), ($badTarget -join ', '))
        }
        foreach ($st in @('pending', 'start', 'ok', 'warn', 'fail', 'skip')) {
            $ok = $true
            try { [void][xml][GuiXaml]::StepRow($st) } catch { $ok = $false }
            [SelfTest]::Check('step row "' + $st + '" is well-formed', $ok, '')
        }
        foreach ($tone in @('info', 'warn', 'bad', 'good')) {
            $ok = $true
            try { [void][xml][GuiXaml]::FindingCard($tone) } catch { $ok = $false }
            [SelfTest]::Check('finding card "' + $tone + '" is well-formed', $ok, '')
        }
        $fr = $null
        try { $fr = [xml][GuiXaml]::FixRow() } catch { $fr = $null }
        [SelfTest]::Check('the "can fix" row is well-formed', ($null -ne $fr), '')
        if ($null -ne $fr) { [SelfTest]::Eq('...a tick box holding three lines of text', $fr.DocumentElement.FirstChild.ChildNodes.Count, 3) }
        $ok = $true
        try { [void][xml][GuiXaml]::CauseCard() } catch { $ok = $false }
        [SelfTest]::Check('cause card is well-formed', $ok, '')
        $sx = [xml][GuiXaml]::StepRow('ok')
        [SelfTest]::Eq('a step row has an icon cell and a text cell', @($sx.DocumentElement.ChildNodes | Where-Object { $_.LocalName -ne 'Grid.ColumnDefinitions' }).Count, 2)
        $cx = [xml][GuiXaml]::CauseCard()
        [SelfTest]::Eq('a cause card has five text lines', $cx.DocumentElement.FirstChild.ChildNodes.Count, 5)
        $fx = [xml][GuiXaml]::FindingCard('warn')
        [SelfTest]::Eq('a finding card has three text lines', $fx.DocumentElement.FirstChild.ChildNodes.Count, 3)

        $argsText = [ShortcutMaker]::Arguments('C:\Tools\Office Rescue\OfficeRescue.ps1')
        [SelfTest]::Has('shortcut: opens the window', $argsText, '-Mode Gui -HideConsole')
        [SelfTest]::Has('shortcut: quotes the script path', $argsText, '"C:\Tools\Office Rescue\OfficeRescue.ps1"')
        [SelfTest]::Has('shortcut: single-threaded for WPF', $argsText, '-STA')
        [SelfTest]::Check('shortcut icon lives in the user profile', ([ShortcutMaker]::IconPath() -like '*officerescue.ico'), '')
        $c = [SelfTest]::NewCtx()
        $c.ScriptPath = ''
        [SelfTest]::Eq('no shortcut without a script file', [ShortcutMaker]::Create($c), '')
        [SelfTest]::Check('...and the reason is given', ([ShortcutMaker]::LastError.Length -gt 0), '')
        $lock = [App]::TakeEngineLock()
        [SelfTest]::Check('the engine lock can be taken', ($null -ne $lock), '')
        [App]::ReleaseEngineLock($lock)
        [App]::ReleaseEngineLock($null)
    }

    hidden static [bool] Drive([GuiController]$ctl, [int]$seconds) {
        $until = [datetime]::Now.AddSeconds($seconds)
        while ($ctl.Running() -and [datetime]::Now -lt $until) {
            $ctl.Tick([datetime]::Now)
            Start-Sleep -Milliseconds 50
        }
        $ctl.Tick([datetime]::Now)
        return (-not $ctl.Running())
    }

    hidden static [GuiController] NewController([RecordingView]$view, [string]$workDir) {
        $c = [SelfTest]::NewCtx()
        $c.WorkDir = $workDir
        $c.OutDir = $workDir
        $c.IsAdmin = $true
        $c.ScriptPath = [SelfTest]::ScriptPath
        return [GuiController]::new($c, $view, [SelfTest]::ScriptPath)
    }

    # The real pipeline: a second copy of this script plays a scripted run and the controller follows it.
    static [void] TestPipeline() {
        [Ui]::Step('Engine to window pipeline (a real child process plays scripted runs)')
        $script = [SelfTest]::ScriptPath
        if ([string]::IsNullOrEmpty($script) -or -not [System.IO.File]::Exists($script)) {
            [Ui]::Info('(the pipeline tests need the script file path and are skipped here)')
            return
        }
        $work = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(), 'officerescue-gui-test-' + [guid]::NewGuid().ToString('N'))
        [void][System.IO.Directory]::CreateDirectory($work)
        try {
            $view = [RecordingView]::new()
            $ctl = [GuiSelfTest]::NewController($view, $work)
            $o = [LaunchOptions]::new()
            $o.Demo = 'Success'
            $o.DemoFast = $true
            [SelfTest]::Check('the engine process starts', $ctl.Launch($o, [datetime]::Now), '')
            [SelfTest]::Check('the run page is shown', ($view.Calls -contains 'run'), '')
            [SelfTest]::Check('the run ends on its own', [GuiSelfTest]::Drive($ctl, 120), 'still running after 120 seconds')
            $m = $ctl.Model
            [SelfTest]::Eq('outcome of the success demo', $m.Outcome, 'ok')
            [SelfTest]::Eq('it has the five steps of a full fix', $m.Steps.Count, 5)
            $notOk = @($m.Steps | Where-Object { $_.State -ne 'ok' }).Count
            [SelfTest]::Eq('every step ended ok', $notOk, 0)
            [SelfTest]::Check('liveness reports arrived during the run', ($m.PulseCount -ge 3), ('reports: ' + [string]$m.PulseCount))
            [SelfTest]::Check('the view was asked to draw', ($view.Renders -gt 0), '')
            [SelfTest]::Check('a finished run is no longer running', (-not $ctl.Running()), '')
            [SelfTest]::Has('the engine''s own closing message is kept', $m.Message, 'demo')
            [SelfTest]::Eq('what the options did arrives as two lines', $m.Choices.Count, 2)
            [SelfTest]::Has('...the restore point', ($m.Choices -join ' '), 'Restore point: made')
            [SelfTest]::Has('...and the leftovers', ($m.Choices -join ' '), 'Leftovers: none')
            [SelfTest]::Check('the stop flag file is cleaned up', (@(Get-ChildItem -Path $work -Filter 'cancel-*.flag' -ErrorAction SilentlyContinue).Count -eq 0), '')
            $again = $ctl.Launch($o, [datetime]::Now)
            [SelfTest]::Check('a second run can start after the first', $again, '')
            [void][GuiSelfTest]::Drive($ctl, 120)
            [SelfTest]::Check('...and ends too', (-not $ctl.Running()), '')
            $ctl.Dispose()

            $view2 = [RecordingView]::new()
            $ctl2 = [GuiSelfTest]::NewController($view2, $work)
            $o2 = [LaunchOptions]::new()
            $o2.Demo = 'Locked'
            $o2.DemoFast = $true
            [void]$ctl2.Launch($o2, [datetime]::Now)
            [void][GuiSelfTest]::Drive($ctl2, 120)
            [SelfTest]::Eq('the "found a blocker" demo fails cleanly', $ctl2.Model.Outcome, 'failed')
            [SelfTest]::Check('...with a blocking finding', $ctl2.Model.HasBlockingFinding(), '')
            [SelfTest]::Check('...whose title names the problem', (@($ctl2.Model.Findings | Where-Object { $_.Title -like '*Segurazo*' }).Count -ge 1), '')
            [SelfTest]::Check('...and the window is told what it can fix', (@($ctl2.Model.Offers | Where-Object { $_.Id -eq 'SERVICES' }).Count -eq 1), '')
            [SelfTest]::Has('...and how to start that', $ctl2.Model.Next(), 'Fix the ticked problems')
            $ctl2.Dispose()

            $viewF = [RecordingView]::new()
            $ctlF = [GuiSelfTest]::NewController($viewF, $work)
            $oF = [LaunchOptions]::new()
            $oF.Action = 'Repair'
            $oF.Demo = 'Fixes'
            $oF.DemoFast = $true
            [SelfTest]::Check('the repair demo starts', $ctlF.Launch($oF, [datetime]::Now), '')
            [void][GuiSelfTest]::Drive($ctlF, 120)
            [SelfTest]::Eq('the repair demo ends asking for a restart', $ctlF.Model.Outcome, 'restart')
            [SelfTest]::Eq('...with one step per repair', $ctlF.Model.Steps.Count, 3)
            [SelfTest]::Eq('...and one result per repair', $ctlF.Model.Fixes.Count, 3)
            [SelfTest]::Eq('...every step ended ok', @($ctlF.Model.Steps | Where-Object { $_.State -ne 'ok' }).Count, 0)
            [SelfTest]::Has('...and it says it was a demo', $ctlF.Model.Next(), 'This was a demo')
            $ctlF.Dispose()

            $view3 = [RecordingView]::new()
            $ctl3 = [GuiSelfTest]::NewController($view3, $work)
            $o3 = [LaunchOptions]::new()
            $o3.Demo = 'DiskErrors'
            $o3.DemoFast = $true
            [void]$ctl3.Launch($o3, [datetime]::Now)
            [void][GuiSelfTest]::Drive($ctl3, 120)
            [SelfTest]::Eq('the disk-error demo fails', $ctl3.Model.Outcome, 'failed')
            $disk = @($ctl3.Model.Causes | Where-Object { $_.Id -eq 'DISK.ERRORS' })
            [SelfTest]::Eq('the real cause (the disk) is named', $disk.Count, 1)
            [SelfTest]::Check('...and it says a retry is pointless', ($disk.Count -eq 1 -and $disk[0].NoRetry), '')
            [SelfTest]::Has('...and the next step says to back up first', $ctl3.Model.Next(), 'Do not run it again')
            $ctl3.Dispose()

            $view4 = [RecordingView]::new()
            $ctl4 = [GuiSelfTest]::NewController($view4, $work)
            $o4 = [LaunchOptions]::new()
            $o4.Action = 'NotAMode'
            [void]$ctl4.Launch($o4, [datetime]::Now)
            [void][GuiSelfTest]::Drive($ctl4, 60)
            [SelfTest]::Eq('an engine that cannot start is reported as a crash', $ctl4.Model.Outcome, 'crashed')
            [SelfTest]::Check('...with what it printed', ($ctl4.Model.Message.Length -gt 20), $ctl4.Model.Message)
            [SelfTest]::Check('...and the window can start again afterwards', (-not $ctl4.Running()), '')
            $ctl4.Dispose()

            $view5 = [RecordingView]::new()
            $ctl5 = [GuiSelfTest]::NewController($view5, $work)
            $o5 = [LaunchOptions]::new()
            $o5.Demo = 'Success'
            [void]$ctl5.Launch($o5, [datetime]::Now)
            $until = [datetime]::Now.AddSeconds(4)
            while ([datetime]::Now -lt $until) { $ctl5.Tick([datetime]::Now); Start-Sleep -Milliseconds 100 }
            [SelfTest]::Check('a live run is still running after 4 seconds', $ctl5.Running(), '')
            [SelfTest]::Check('...and live news has arrived', ($ctl5.Model.EventCount -gt 3), ('events: ' + [string]$ctl5.Model.EventCount))
            $ctl5.Stop([datetime]::Now)
            [SelfTest]::Check('Stop asked for a confirmation', ($view5.Calls -contains 'confirm:Stop OfficeRescue?'), '')
            [SelfTest]::Check('the badge says STOPPING at once', ($ctl5.Model.Live([datetime]::Now).Headline -eq 'STOPPING'), '')
            [void][GuiSelfTest]::Drive($ctl5, 30)
            [SelfTest]::Check('the engine stops by itself at a safe point', (-not $ctl5.Running()), 'still running 30 seconds after Stop')
            [SelfTest]::Eq('outcome after Stop', $ctl5.Model.Outcome, 'cancelled')
            $ctl5.Dispose()

            $view6 = [RecordingView]::new()
            $ctl6 = [GuiSelfTest]::NewController($view6, $work)
            $o6 = [LaunchOptions]::new()
            $o6.Demo = 'Success'
            [void]$ctl6.Launch($o6, [datetime]::Now)
            $until = [datetime]::Now.AddSeconds(3)
            while ([datetime]::Now -lt $until) { $ctl6.Tick([datetime]::Now); Start-Sleep -Milliseconds 100 }
            [SelfTest]::Check('closing the window while it works asks first', $ctl6.CanClose([datetime]::Now), '')
            [SelfTest]::Check('...and the work is ended afterwards', (-not $ctl6.Running()), '')
            [SelfTest]::Check('...with a confirmation', ($view6.Calls -contains 'confirm:Close OfficeRescue?'), '')
            $ctl6.Dispose()

            $view7 = [RecordingView]::new()
            $ctl7 = [GuiSelfTest]::NewController($view7, $work)
            $o7 = [LaunchOptions]::new()
            $o7.Demo = 'Success'
            $view7.ConfirmAnswer = $false
            [void]$ctl7.Launch($o7, [datetime]::Now)
            [SelfTest]::Check('the run starts', $ctl7.Running(), '')
            [SelfTest]::Check('answering "keep going" keeps the window open', (-not $ctl7.CanClose([datetime]::Now)), '')
            [SelfTest]::Check('...and the work continues', $ctl7.Running(), '')
            $ctl7.Dispose()

            $view8 = [RecordingView]::new()
            $ctl8 = [GuiSelfTest]::NewController($view8, $work)
            $o8 = [LaunchOptions]::new()
            $o8.Apps = [string[]]@()
            [SelfTest]::Check('bad choices are refused before anything starts', (-not $ctl8.Launch($o8, [datetime]::Now)), '')
            [SelfTest]::Check('...with an explanation', ($view8.Calls -contains 'notify:Please check your choices'), '')
            [SelfTest]::Check('...and nothing is running', (-not $ctl8.Running()), '')
            $o9 = [LaunchOptions]::new()
            $ctl8.Ctx.IsAdmin = $false
            [SelfTest]::Check('a change without administrator rights is refused', (-not $ctl8.Launch($o9, [datetime]::Now)), '')
            [SelfTest]::Check('...with an explanation', ($view8.Calls -contains 'notify:Administrator rights needed'), '')
            $ctl8.Ctx.IsAdmin = $true
            $view8.ConfirmAnswer = $false
            [SelfTest]::Check('answering "not yet" to the question starts nothing', (-not $ctl8.Launch($o9, [datetime]::Now)), '')
            $ctl8.Dispose()
        }
        finally {
            try { [System.IO.Directory]::Delete($work, $true) } catch { }
        }
    }

    # An Excel file checked through the engine, the way the window's Tools menu does it.
    static [void] TestTemplateRun() {
        [Ui]::Step('Excel file check through the engine process')
        $script = [SelfTest]::ScriptPath
        if ([string]::IsNullOrEmpty($script) -or -not [System.IO.File]::Exists($script)) {
            [Ui]::Info('(skipped here)')
            return
        }
        $zt = [ZipUtil]::ZipFileType()
        if ($null -eq $zt) { [SelfTest]::Check('the zip library loads', $false, ''); return }
        $work = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(), 'officerescue-gui-test-' + [guid]::NewGuid().ToString('N'))
        [void][System.IO.Directory]::CreateDirectory($work)
        $book = [System.IO.Path]::Combine($work, 'sample.xlsx')
        try {
            $za = $zt::Open($book, 'Create')
            try {
                [SelfTest]::AddEntry($za, 'xl/workbook.xml', '<workbook/>')
                [SelfTest]::AddEntry($za, 'xl/worksheets/sheet1.xml', '<worksheet><sheetData><row r="1"><c r="A1"><f>_xlfn.XLOOKUP(1,A:A,B:B)</f></c></row></sheetData></worksheet>')
            }
            finally { $za.Dispose() }
            $view = [RecordingView]::new()
            $ctl = [GuiSelfTest]::NewController($view, $work)
            $o = [LaunchOptions]::new()
            $o.Action = 'ScanTemplate'
            $o.TemplatePath = $book
            [SelfTest]::Check('the check starts', $ctl.Launch($o, [datetime]::Now), '')
            [void][GuiSelfTest]::Drive($ctl, 90)
            [SelfTest]::Eq('the check succeeds', $ctl.Model.Outcome, 'ok')
            $f = @($ctl.Model.Findings | Where-Object { $_.Id -eq 'TEMPLATE.LEVEL' })
            [SelfTest]::Eq('the answer arrives as one finding', $f.Count, 1)
            [SelfTest]::Check('...which names the edition', ($f.Count -eq 1 -and $f[0].Title -like '*Excel 2021*'), $(if ($f.Count -eq 1) { $f[0].Title } else { 'no finding' }))
            [SelfTest]::Check('...and lists the functions that need it', ($f.Count -eq 1 -and $f[0].Detail -like '*XLOOKUP*'), '')

            # "Install Office" with an Excel file that needs a newer Office than the chosen one: the preview
            # stops before any change and says why, like a real run would
            if ([EnvUtil]::OnWindows()) {
                $p = [LaunchOptions]::new()
                $p.Action = 'Install'
                $p.Product = '2019-HomeBusiness'
                $p.TemplatePath = $book
                $p.DryRun = $true
                [SelfTest]::Check('a preview install starts', $ctl.Launch($p, [datetime]::Now), '')
                [void][GuiSelfTest]::Drive($ctl, 90)
                $pm = $ctl.Model
                [SelfTest]::Check('...it is marked as a preview', ($pm.Preview -and $pm.Title -like 'Preview:*'), $pm.Title)
                [SelfTest]::Eq('...it stops: Office 2019 is too old for the file', $pm.Outcome, 'failed')
                [SelfTest]::Check('...with a finding that stops the install (so "Try anyway" is offered)', $pm.HasBlockingFinding(), '')
                $said = $pm.Choices -join ' '
                [SelfTest]::Has('...the options say the preview changes nothing', $said, 'Preview only')
                [SelfTest]::Has('...and what the Excel file needs', $said, 'sample.xlsx: it needs Excel 2021 or newer')
                [SelfTest]::Has('...and that nothing was changed', $said, 'Nothing was changed')
                [SelfTest]::Has('...the advice names a newer product', $pm.Message, 'Choose a newer product')
                [SelfTest]::Has('...and the hint says a real run would stop too', $pm.Next(), 'a real run would stop here too')
                [SelfTest]::Eq('...no next step is offered after a preview', $pm.NextAction(), '')
            }
            else { [Ui]::Info('(the install preview with an Excel file runs on Windows only)') }
            $ctl.Dispose()
        }
        finally {
            try { [System.IO.Directory]::Delete($work, $true) } catch { }
        }
    }
}
