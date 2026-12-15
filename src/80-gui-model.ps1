class ArgLine {
    # CommandLineToArgvW quoting, so paths with spaces, quotes or trailing backslashes survive.
    static [string] Quote([string]$value) {
        if ($null -eq $value) { $value = '' }
        $sb = [System.Text.StringBuilder]::new()
        [void]$sb.Append('"')
        $slashes = 0
        foreach ($ch in $value.ToCharArray()) {
            if ($ch -eq [char]'\') { $slashes++; continue }
            if ($ch -eq [char]'"') {
                [void]$sb.Append([string]::new([char]'\', ($slashes * 2 + 1)))
                [void]$sb.Append('"')
                $slashes = 0
                continue
            }
            if ($slashes -gt 0) { [void]$sb.Append([string]::new([char]'\', $slashes)); $slashes = 0 }
            [void]$sb.Append($ch)
        }
        if ($slashes -gt 0) { [void]$sb.Append([string]::new([char]'\', ($slashes * 2))) }
        [void]$sb.Append('"')
        return $sb.ToString()
    }

    static [string] Join([string[]]$parts) {
        $out = [System.Collections.Generic.List[string]]::new()
        foreach ($p in $parts) {
            if ($p -match '^-[A-Za-z]+$') { $out.Add($p) } else { $out.Add([ArgLine]::Quote($p)) }
        }
        return ($out.ToArray() -join ' ')
    }
}

class EventData {
    static [string] Text([hashtable]$h, [string]$key) {
        if ($null -eq $h -or -not $h.ContainsKey($key)) { return '' }
        $v = $h[$key]
        if ($null -eq $v) { return '' }
        if (($v -is [System.Collections.IEnumerable]) -and ($v -isnot [string])) {
            $parts = [System.Collections.Generic.List[string]]::new()
            foreach ($x in $v) { $parts.Add([string]$x) }
            return ($parts.ToArray() -join ', ')
        }
        return [string]$v
    }

    static [double] Number([hashtable]$h, [string]$key) {
        if ($null -eq $h -or -not $h.ContainsKey($key) -or $null -eq $h[$key]) { return 0.0 }
        try { return [double]$h[$key] } catch { return 0.0 }
        return 0.0   # not reached; keeps every code path returning
    }

    static [bool] Flag([hashtable]$h, [string]$key) {
        if ($null -eq $h -or -not $h.ContainsKey($key) -or $null -eq $h[$key]) { return $false }
        try { return [bool]$h[$key] } catch { return $false }
        return $false   # not reached; keeps every code path returning
    }

    static [object[]] List([hashtable]$h, [string]$key) {
        if ($null -eq $h -or -not $h.ContainsKey($key) -or $null -eq $h[$key]) { return @() }
        $v = $h[$key]
        if (($v -is [System.Collections.IEnumerable]) -and ($v -isnot [string]) -and ($v -isnot [hashtable])) { return [object[]]@($v) }
        return [object[]]@($v)
    }
}

class EventLine {
    static [object] Plain([object]$v) {
        if ($null -eq $v) { return $null }
        if ($v -is [System.Management.Automation.PSCustomObject]) {
            $h = @{}
            foreach ($p in $v.PSObject.Properties) { $h[[string]$p.Name] = [EventLine]::Plain($p.Value) }
            return $h
        }
        if ($v -is [string]) { return $v }
        if ($v -is [System.Collections.IDictionary]) {
            $h = @{}
            foreach ($k in $v.Keys) { $h[[string]$k] = [EventLine]::Plain($v[$k]) }
            return $h
        }
        if ($v -is [System.Collections.IEnumerable]) {
            $l = [System.Collections.Generic.List[object]]::new()
            foreach ($x in $v) { $l.Add([EventLine]::Plain($x)) }
            return $l.ToArray()
        }
        return $v
    }

    # A hashtable for a line that carries an engine event, otherwise $null.
    static [hashtable] Parse([string]$line) {
        if ([string]::IsNullOrEmpty($line)) { return $null }
        $prefix = [EventBus]::Prefix
        if (-not $line.StartsWith($prefix, [System.StringComparison]::Ordinal)) { return $null }
        try {
            $obj = ConvertFrom-Json -InputObject $line.Substring($prefix.Length)
            $h = [EventLine]::Plain($obj)
            if (($h -is [hashtable]) -and $h.ContainsKey('t')) { return [hashtable]$h }
        }
        catch { }
        return $null
    }
}

class StepRow {
    [string] $Id = ''
    [string] $Title = ''
    [string] $State = 'pending'
    [string] $Note = ''
}

class FindingRow {
    [string] $Id = ''
    [string] $Severity = 'Warn'
    [string] $Title = ''
    [string] $Detail = ''
    [string] $Fix = ''
    [bool] $Blocking = $false
}

class CauseRow {
    [string] $Id = ''
    [int] $Strength = 1
    [string] $Title = ''
    [string] $Detail = ''
    [string] $Fix = ''
    [bool] $NoRetry = $false
    [bool] $Restart = $false

    [string] StrengthText() {
        if ($this.Strength -ge 3) { return 'shown by evidence from this run' }
        if ($this.Strength -eq 2) { return 'likely' }
        return 'possible'
    }
}

class LogRow {
    [string] $Level = 'info'
    [string] $Text = ''
}

# What the liveness badge should say right now.
class LiveInfo {
    [string] $Key = 'starting'
    [string] $Headline = 'STARTING'
    [string] $Detail = ''
    [string] $Tone = 'idle'
    [double] $Amplitude = 0.3
    [double] $Speed = 1.0
}

# Everything the run page shows, built only from engine events. No window code in here,
# so the whole thing can be tested without a screen.
class RunModel {
    [string] $Title = ''
    [string] $Action = ''
    [bool] $Demo = $false
    [bool] $Elevated = $false
    [bool] $Finished = $false
    [bool] $Ok = $false
    [bool] $Restart = $false
    [string] $Outcome = ''
    [int] $ExitCode = 0
    [string] $Message = ''
    [datetime] $StartedAt = [datetime]::Now
    [datetime] $FinishedAt = [datetime]::MinValue
    [datetime] $LastEventAt = [datetime]::Now
    [int] $EventCount = 0
    [bool] $CancelAsked = $false
    [string] $EngineVersion = ''
    [string] $WorkDir = ''
    [string] $OutDir = ''

    [System.Collections.Generic.List[StepRow]] $Steps
    [System.Collections.Generic.List[FindingRow]] $Findings
    [System.Collections.Generic.List[CauseRow]] $Causes
    [System.Collections.Generic.List[LogRow]] $Log
    [int] $LogSeq = 0

    [string] $PhaseId = ''
    [string] $PhaseTitle = ''
    [string] $PhaseNote = ''
    [string] $ProgressText = ''
    [double] $ProgressDone = 0
    [double] $ProgressTotal = 0

    [bool] $HasPulse = $false
    [int] $PulseCount = 0
    [string] $PulseLabel = ''
    [string] $PulseState = ''
    [string] $PulseText = ''
    [string] $PulseWhy = ''
    [double] $PulseElapsed = 0
    [double] $PulseBytes = 0
    [double] $PulseFiles = 0
    [double] $PulseRate = 0
    [double] $PulseIo = 0
    [double] $PulseIdle = 0
    [datetime] $PulseAt = [datetime]::Now

    [string] $Product = ''
    [string] $ProductId = ''
    [string] $AppsText = ''
    [string] $Edition = ''
    [string] $Channel = ''
    [string] $Language = ''

    [bool] $HasCounts = $false
    [int] $CountCritical = 0
    [int] $CountFail = 0
    [int] $CountWarn = 0
    [int] $CountPass = 0

    [string] $ReportTxt = ''
    [string] $ReportJson = ''
    [string[]] $EngineErrors = @()

    [int] $Version = 0
    [bool] $DirtyHeader = $true
    [bool] $DirtySteps = $true
    [bool] $DirtyFindings = $true
    [bool] $DirtyCauses = $true
    [bool] $DirtyLog = $true

    RunModel() {
        $this.Steps = [System.Collections.Generic.List[StepRow]]::new()
        $this.Findings = [System.Collections.Generic.List[FindingRow]]::new()
        $this.Causes = [System.Collections.Generic.List[CauseRow]]::new()
        $this.Log = [System.Collections.Generic.List[LogRow]]::new()
    }

    hidden [void] Touch() { $this.Version = $this.Version + 1 }

    hidden [void] AddLog([string]$level, [string]$text) {
        $row = [LogRow]::new()
        $row.Level = $level
        $row.Text = $text
        $this.Log.Add($row)
        $this.LogSeq = $this.LogSeq + 1
        if ($this.Log.Count -gt 3000) { $this.Log.RemoveRange(0, 500) }
        $this.DirtyLog = $true
    }

    # The newest $count log rows (fewer when older ones were dropped).
    [LogRow[]] LogTail([int]$count) {
        if ($count -le 0) { return [LogRow[]]@() }
        $n = [Math]::Min($count, $this.Log.Count)
        $out = [System.Collections.Generic.List[LogRow]]::new()
        for ($i = $this.Log.Count - $n; $i -lt $this.Log.Count; $i++) { $out.Add($this.Log[$i]) }
        return $out.ToArray()
    }

    # Title of a step the plan did not announce (a step the engine adds on its own).
    hidden [string] TitleFor([string]$id) {
        switch ($id) {
            'preflight' { return 'Check this PC' }
            'clean' { return 'Remove old Office' }
            'download' { return 'Download Office' }
            'install' { return 'Install Office' }
            'verify' { return 'Check the result' }
            'scan' { return 'Read the Excel file' }
            'diagnose' {
                if ($this.Action -eq 'Diagnose') { return 'Check this PC' }
                return 'Look for the reason'
            }
        }
        return $id
    }

    hidden [StepRow] FindStep([string]$id) {
        foreach ($s in $this.Steps) { if ($s.Id -eq $id) { return $s } }
        return $null
    }

    hidden [void] OnPlan([hashtable]$e) {
        $this.Steps.Clear()
        foreach ($p in [EventData]::List($e, 'phases')) {
            if ($p -isnot [hashtable]) { continue }
            $row = [StepRow]::new()
            $row.Id = [EventData]::Text($p, 'id')
            $row.Title = [EventData]::Text($p, 'title')
            $this.Steps.Add($row)
        }
        $this.DirtySteps = $true
    }

    hidden [void] OnPhase([hashtable]$e) {
        $id = [EventData]::Text($e, 'id')
        $state = [EventData]::Text($e, 'state')
        $note = [EventData]::Text($e, 'note')
        $row = $this.FindStep($id)
        if ($null -eq $row) {
            $row = [StepRow]::new()
            $row.Id = $id
            $row.Title = $this.TitleFor($id)
            $this.Steps.Add($row)
        }
        if ($state -eq 'note') {
            $row.Note = $note
            if ($this.PhaseId -eq $id) { $this.PhaseNote = $note }
        }
        else {
            $row.State = $state
            if ($note.Length -gt 0) { $row.Note = $note }
            if ($state -eq 'start') {
                $this.PhaseId = $id
                $this.PhaseTitle = $row.Title
                $this.PhaseNote = $note
                $this.HasPulse = $false
                $this.ProgressText = ''
                $this.ProgressDone = 0
                $this.ProgressTotal = 0
            }
        }
        $this.DirtySteps = $true
        $this.DirtyHeader = $true
    }

    hidden [void] OnPulse([hashtable]$e, [datetime]$now) {
        $this.HasPulse = $true
        $this.PulseCount++
        $this.PulseLabel = [EventData]::Text($e, 'label')
        $this.PulseState = [EventData]::Text($e, 'state')
        $this.PulseText = [EventData]::Text($e, 'text')
        $this.PulseWhy = [EventData]::Text($e, 'why')
        $this.PulseElapsed = [EventData]::Number($e, 'elapsed')
        $this.PulseBytes = [EventData]::Number($e, 'bytes')
        $this.PulseFiles = [EventData]::Number($e, 'files')
        $this.PulseRate = [EventData]::Number($e, 'rate')
        $this.PulseIo = [EventData]::Number($e, 'io')
        $this.PulseIdle = [EventData]::Number($e, 'idle')
        $this.PulseAt = $now
        $this.DirtyHeader = $true
    }

    hidden [void] OnFinding([hashtable]$e) {
        $row = [FindingRow]::new()
        $row.Id = [EventData]::Text($e, 'id')
        $row.Severity = [EventData]::Text($e, 'severity')
        $row.Title = [EventData]::Text($e, 'title')
        $row.Detail = [EventData]::Text($e, 'detail')
        $row.Fix = [EventData]::Text($e, 'fix')
        $row.Blocking = [EventData]::Flag($e, 'blocking')
        for ($i = 0; $i -lt $this.Findings.Count; $i++) {
            if ($this.Findings[$i].Id -eq $row.Id -and $row.Id.Length -gt 0) { $this.Findings[$i] = $row; $this.DirtyFindings = $true; return }
        }
        $this.Findings.Add($row)
        $this.DirtyFindings = $true
    }

    hidden [void] OnCause([hashtable]$e) {
        $row = [CauseRow]::new()
        $row.Id = [EventData]::Text($e, 'id')
        $row.Strength = [int][EventData]::Number($e, 'strength')
        $row.Title = [EventData]::Text($e, 'title')
        $row.Detail = [EventData]::Text($e, 'detail')
        $row.Fix = [EventData]::Text($e, 'fix')
        $row.NoRetry = [EventData]::Flag($e, 'noRetry')
        $row.Restart = [EventData]::Flag($e, 'restart')
        for ($i = 0; $i -lt $this.Causes.Count; $i++) {
            if ($this.Causes[$i].Id -eq $row.Id) { $this.Causes[$i] = $row; $this.DirtyCauses = $true; return }
        }
        $this.Causes.Add($row)
        $this.DirtyCauses = $true
    }

    hidden [void] OnDone([hashtable]$e, [datetime]$now) {
        $this.ExitCode = [int][EventData]::Number($e, 'code')
        $this.Ok = [EventData]::Flag($e, 'ok')
        $this.Restart = [EventData]::Flag($e, 'restart')
        $this.Message = [EventData]::Text($e, 'message')
        $this.Finish($now)
        if ($this.ExitCode -eq 3) { $this.Outcome = 'cancelled' }
        elseif ($this.Ok -and $this.Restart) { $this.Outcome = 'restart' }
        elseif ($this.Ok) { $this.Outcome = 'ok' }
        else { $this.Outcome = 'failed' }
        $this.CloseSteps()
    }

    hidden [void] Finish([datetime]$now) {
        $this.Finished = $true
        $this.FinishedAt = $now
        $this.DirtyHeader = $true
    }

    # A step that was running or never reached when the run ends must not stay "running".
    hidden [void] CloseSteps() {
        foreach ($s in $this.Steps) {
            if ($s.State -eq 'start') {
                if ($this.Ok) { $s.State = 'ok' } elseif ($this.Outcome -eq 'cancelled') { $s.State = 'skip' } else { $s.State = 'fail' }
            }
            elseif ($s.State -eq 'pending') {
                $s.State = 'skip'
                if ($s.Note.Length -eq 0) { $s.Note = 'not run' }
            }
        }
        $this.DirtySteps = $true
    }

    [void] Apply([hashtable]$e, [datetime]$now) {
        if ($null -eq $e) { return }
        $this.LastEventAt = $now
        $this.EventCount = $this.EventCount + 1
        $t = [EventData]::Text($e, 't')
        switch ($t) {
            'hello' {
                $this.EngineVersion = [EventData]::Text($e, 'version')
                $this.WorkDir = [EventData]::Text($e, 'workDir')
                $this.OutDir = [EventData]::Text($e, 'outDir')
                $this.Elevated = [EventData]::Flag($e, 'elevated')
                if ([EventData]::Flag($e, 'demo')) { $this.Demo = $true }
                $this.DirtyHeader = $true
            }
            'plan' { $this.OnPlan($e) }
            'phase' { $this.OnPhase($e) }
            'log' { $this.AddLog([EventData]::Text($e, 'level'), [EventData]::Text($e, 'text')) }
            'progress' {
                $this.ProgressText = [EventData]::Text($e, 'text')
                $this.ProgressDone = [EventData]::Number($e, 'done')
                $this.ProgressTotal = [EventData]::Number($e, 'total')
                $this.DirtyHeader = $true
            }
            'summary' {
                $this.Product = [EventData]::Text($e, 'product')
                $this.ProductId = [EventData]::Text($e, 'productId')
                $this.AppsText = [EventData]::Text($e, 'apps')
                $this.Edition = [EventData]::Text($e, 'edition')
                $this.Channel = [EventData]::Text($e, 'channel')
                $this.Language = [EventData]::Text($e, 'language')
                $this.DirtyHeader = $true
            }
            'finding' { $this.OnFinding($e) }
            'counts' {
                $this.HasCounts = $true
                $this.CountCritical = [int][EventData]::Number($e, 'critical')
                $this.CountFail = [int][EventData]::Number($e, 'fail')
                $this.CountWarn = [int][EventData]::Number($e, 'warn')
                $this.CountPass = [int][EventData]::Number($e, 'pass')
                $this.DirtyFindings = $true
            }
            'pulse' { $this.OnPulse($e, $now) }
            'cause' { $this.OnCause($e) }
            'report' {
                $this.ReportTxt = [EventData]::Text($e, 'txt')
                $this.ReportJson = [EventData]::Text($e, 'json')
                $this.DirtyHeader = $true
            }
            'done' { $this.OnDone($e, $now) }
        }
        $this.Touch()
    }

    # A line of engine output that is not an event (stray text, an error from the host).
    [void] AddRaw([string]$line, [datetime]$now) {
        if ([string]::IsNullOrWhiteSpace($line)) { return }
        $this.LastEventAt = $now
        $this.AddLog('raw', $line)
        $this.Touch()
    }

    # The engine process ended and never said it was done: say so plainly, with what it printed.
    [void] Crash([string]$why, [int]$code, [string[]]$errors, [datetime]$now) {
        if ($this.Finished) { return }
        $this.Ok = $false
        $this.ExitCode = $code
        $this.Outcome = 'crashed'
        $this.Message = $why
        $this.EngineErrors = $errors
        $this.Finish($now)
        $this.CloseSteps()
        $this.AddLog('fail', $why)
        $this.Touch()
    }

    [void] Cancelled([string]$why, [datetime]$now) {
        if ($this.Finished) { return }
        $this.Ok = $false
        $this.ExitCode = 3
        $this.Outcome = 'cancelled'
        $this.Message = $why
        $this.Finish($now)
        $this.CloseSteps()
        $this.AddLog('warn', $why)
        $this.Touch()
    }

    [void] AskedToStop([datetime]$now) {
        $this.CancelAsked = $true
        $this.AddLog('warn', 'Stop requested. Waiting for the current step to end safely.')
        $this.DirtyHeader = $true
        $this.Touch()
    }

    [double] ElapsedSeconds([datetime]$now) {
        $end = $now
        if ($this.Finished -and $this.FinishedAt -gt [datetime]::MinValue) { $end = $this.FinishedAt }
        $s = ($end - $this.StartedAt).TotalSeconds
        if ($s -lt 0) { return 0.0 }
        return $s
    }

    [double] SilenceSeconds([datetime]$now) {
        $s = ($now - $this.LastEventAt).TotalSeconds
        if ($s -lt 0) { return 0.0 }
        return $s
    }

    # Seconds since setup last showed a sign of life, counting the time since the last report.
    [double] IdleNow([datetime]$now) {
        if (-not $this.HasPulse) { return 0.0 }
        $age = ($now - $this.PulseAt).TotalSeconds
        if ($age -lt 0) { $age = 0 }
        return ($this.PulseIdle + $age)
    }

    [LiveInfo] Live([datetime]$now) {
        $i = [LiveInfo]::new()
        if ($this.Finished) {
            $i.Key = 'finished'
            $i.Amplitude = 0.0
            switch ($this.Outcome) {
                'ok' { $i.Headline = 'DONE'; $i.Tone = 'good'; $i.Detail = 'Finished.' }
                'restart' { $i.Headline = 'RESTART'; $i.Tone = 'warn'; $i.Detail = 'Finished. Windows needs a restart.' }
                'cancelled' { $i.Headline = 'STOPPED'; $i.Tone = 'idle'; $i.Detail = 'Stopped before the end.' }
                default { $i.Headline = 'FAILED'; $i.Tone = 'bad'; $i.Detail = 'It did not finish.' }
            }
            return $i
        }
        if ($this.CancelAsked) {
            $i.Key = 'stopping'
            $i.Headline = 'STOPPING'
            $i.Tone = 'warn'
            $i.Amplitude = 0.15
            $i.Detail = 'Waiting for the current step to end safely.'
            return $i
        }
        $silence = $this.SilenceSeconds($now)
        if ($silence -ge 30) {
            $i.Key = 'silent'
            $i.Headline = 'NO NEWS'
            $i.Tone = 'warn'
            $i.Amplitude = 0.05
            $detail = 'OfficeRescue has heard nothing from its engine for ' + [Fmt]::Dur($silence) + '.'
            if ($this.ProgressText.Length -gt 0) { $detail = $detail + ' It was last doing: ' + $this.ProgressText + '. A slow check can take a minute; if this keeps growing, press Stop.' }
            else { $detail = $detail + ' If this keeps growing, press Stop and look at the details.' }
            $i.Detail = $detail
            return $i
        }
        if (-not $this.HasPulse) {
            $i.Key = 'working'
            $i.Headline = 'WORKING'
            $i.Tone = 'good'
            $i.Amplitude = 0.5
            $i.Speed = 0.8
            if ($this.ProgressText.Length -gt 0) { $i.Detail = $this.ProgressText + '.' }
            elseif ($this.PhaseTitle.Length -gt 0) { $i.Detail = $this.PhaseTitle + '.' }
            else { $i.Detail = 'Starting up.' }
            return $i
        }
        $idle = $this.IdleNow($now)
        $state = $this.PulseState
        $i.Detail = $this.PulseText
        if ($state -eq 'Active') { $i.Key = 'live'; $i.Headline = 'LIVE'; $i.Tone = 'good'; $i.Amplitude = 1.0; $i.Speed = 1.6 }
        elseif ($state -eq 'Busy') { $i.Key = 'working'; $i.Headline = 'WORKING'; $i.Tone = 'good'; $i.Amplitude = 0.6; $i.Speed = 1.1 }
        elseif ($state -eq 'Waiting') { $i.Key = 'waiting'; $i.Headline = 'WAITING'; $i.Tone = 'warn'; $i.Amplitude = 0.3; $i.Speed = 0.6 }
        elseif ($state -eq 'Quiet') { $i.Key = 'quiet'; $i.Headline = 'NO SIGN'; $i.Tone = 'warn'; $i.Amplitude = 0.06; $i.Speed = 0.3 }
        elseif ($state -eq 'Stalled') { $i.Key = 'stalled'; $i.Headline = 'STUCK'; $i.Tone = 'bad'; $i.Amplitude = 0.0; $i.Speed = 0.0 }
        else { $i.Key = 'starting'; $i.Headline = 'STARTING'; $i.Tone = 'idle'; $i.Amplitude = 0.3; $i.Speed = 0.8 }
        if ($this.PulseWhy.Length -gt 0) { $i.Detail = $i.Detail + ' (' + $this.PulseWhy + ')' }
        if ($state -eq 'Waiting' -or $state -eq 'Quiet' -or $state -eq 'Stalled') {
            $i.Detail = $i.Detail + ' Last sign of progress: ' + [Fmt]::Dur($idle) + ' ago.'
        }
        return $i
    }

    [double] ExpectedDownloadBytes() {
        $langs = 1
        if ($this.Language.Length -gt 0) { $langs = [Math]::Max(1, ($this.Language -split ',').Count) }
        return (2.7e9 + 0.45e9 * ($langs - 1))
    }

    # One honest sentence about how long this step usually takes. Only the download gets a number
    # derived from measurements; everything else is a usual range, not a promise.
    [string] Hint([datetime]$now) {
        if ($this.Finished) { return '' }
        switch ($this.PhaseId) {
            'preflight' { return 'The checks take about a minute. Nothing is changed in this step.' }
            'diagnose' { return 'The checks take one to three minutes. Nothing is changed in this step.' }
            'clean' { return 'Removing Office usually takes 5 to 15 minutes. Microsoft''s scrubber can add a few more.' }
            'download' {
                $exp = $this.ExpectedDownloadBytes()
                if ($this.HasPulse -and $this.PulseBytes -gt 0 -and $this.PulseRate -gt 65536) {
                    $left = $exp - $this.PulseBytes
                    if ($left -gt 0) {
                        $mins = [Math]::Max(1, [Math]::Ceiling(($left / $this.PulseRate) / 60.0))
                        return ('About ' + [string]$mins + ' min left at this speed. The usual download is about ' + [Fmt]::Bytes($exp) + '.')
                    }
                    return ('The usual download is about ' + [Fmt]::Bytes($exp) + ', so it should finish any moment.')
                }
                return ('The usual download is about ' + [Fmt]::Bytes($exp) + '. How long it takes depends on your internet speed.')
            }
            'install' { return 'Installing usually takes 10 to 40 minutes. Quiet stretches while setup checks its files are normal; the meter shows if it is really stuck.' }
            'verify' { return 'Almost done: checking that every app is really there.' }
        }
        return ''
    }

    # "Step 2 of 5" for the running step ('' when there is only one step or none is running).
    [string] StepOf() {
        $n = 0
        for ($i = 0; $i -lt $this.Steps.Count; $i++) {
            if ($this.Steps[$i].Id -eq $this.PhaseId) { $n = $i + 1 }
        }
        if ($n -eq 0 -or $this.Steps.Count -le 1) { return '' }
        return ('Step ' + [string]$n + ' of ' + [string]$this.Steps.Count)
    }

    [bool] CauseNeedsRestart() {
        foreach ($c in $this.Causes) { if ($c.Restart) { return $true } }
        return $false
    }

    [bool] CauseForbidsRetry() {
        foreach ($c in $this.Causes) { if ($c.NoRetry) { return $true } }
        return $false
    }

    [bool] HasBlockingFinding() {
        foreach ($f in $this.Findings) { if ($f.Blocking) { return $true } }
        return $false
    }

    # What the person should do now that the run has ended: always one plain next step.
    [string] Next() {
        if (-not $this.Finished) { return '' }
        $fix = ''
        foreach ($c in $this.Causes) {
            if ($fix.Length -eq 0 -and $c.Fix.Length -gt 0) { $fix = $c.Fix }
        }
        switch ($this.Outcome) {
            'ok' {
                if ($this.Action -eq 'Diagnose' -or $this.Action -eq 'ScanTemplate') { return 'Nothing was changed. Open the report to read everything that was found.' }
                if ($this.Action -eq 'Verify') { return 'Everything you asked for is installed. Open the apps once to sign in or activate them.' }
                if ($this.Action -eq 'Clean') { return 'Office is removed. When you are ready, go back and choose "Install Office".' }
                return 'Next: open Word or Excel and sign in or enter your product key to activate Office. OfficeRescue never activates Office for you.'
            }
            'restart' { return 'Windows must restart before Office is ready. Save your work, then press "Restart Windows now".' }
            'cancelled' { return 'Run OfficeRescue again to finish, or to clean up what was left behind.' }
            'crashed' { return 'Press "Copy summary" and send it, together with the details below, to whoever is helping you.' }
        }
        $lead = ''
        if ($this.CauseNeedsRestart()) { $lead = 'Restart Windows first. ' }
        if ($fix.Length -gt 0) {
            if ($this.CauseForbidsRetry()) { return ($lead + 'Do not run it again before this is fixed: ' + $fix) }
            return ($lead + $fix)
        }
        if ($lead.Length -gt 0) { return ($lead + 'Then run OfficeRescue again.') }
        return 'Open the report and send it to whoever is helping you. The details below show what happened.'
    }

    [string] SummaryText() {
        $lines = [System.Collections.Generic.List[string]]::new()
        $lines.Add('OfficeRescue ' + $this.EngineVersion + ' - ' + $this.Title)
        $lines.Add('Result: ' + $this.Outcome + ' (exit code ' + [string]$this.ExitCode + ')')
        if ($this.Message.Length -gt 0) { $lines.Add($this.Message) }
        foreach ($c in $this.Causes) { $lines.Add('Cause (' + $c.StrengthText() + '): ' + $c.Title + ' - ' + $c.Fix) }
        foreach ($f in $this.Findings) { $lines.Add('[' + $f.Severity + '] ' + $f.Title) }
        if ($this.ReportTxt.Length -gt 0) { $lines.Add('Report: ' + $this.ReportTxt) }
        return ($lines.ToArray() -join [Environment]::NewLine)
    }
}
