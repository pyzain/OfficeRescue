enum Severity {
    Info = 0
    Pass = 1
    Warn = 2
    Fail = 3
    Critical = 4
}

enum ExitCode {
    Success = 0
    Failed = 1
    Usage = 2
    Cancelled = 3
    RestartNeeded = 10
}

class Ui {
    static [bool] $Quiet = $false

    static [bool] Muted() { return ([Ui]::Quiet -or [EventBus]::Enabled) }

    static [void] Line([string]$text, [string]$color) {
        if ([Ui]::Muted()) { return }
        if ([string]::IsNullOrEmpty($color)) { Write-Host $text } else { Write-Host $text -ForegroundColor $color }
    }
    static [void] Info([string]$t) { [EventBus]::Log('info', $t); [Ui]::Line('    ' + $t, 'Gray') }
    static [void] Ok([string]$t) { [EventBus]::Log('ok', $t); [Ui]::Line('  [ ok ] ' + $t, 'Green') }
    static [void] Warn([string]$t) { [EventBus]::Log('warn', $t); [Ui]::Line('  [warn] ' + $t, 'Yellow') }
    static [void] Fail([string]$t) { [EventBus]::Log('fail', $t); [Ui]::Line('  [FAIL] ' + $t, 'Red') }
    static [void] Step([string]$t) { [EventBus]::Log('step', $t); [Ui]::Line('>> ' + $t, 'Cyan') }
    # What one of the person's options did in this run: the window lists these under "Your options".
    static [void] Choice([string]$t) { [EventBus]::Emit('choice', @{ text = $t }); [EventBus]::Log('info', $t); [Ui]::Line('  [opt ] ' + $t, 'Cyan') }

    static [int] Width() {
        $w = 110
        try { if ([Console]::WindowWidth -gt 40) { $w = [Console]::WindowWidth - 3 } } catch { }
        return $w
    }

    # Single status line that is rewritten in place.
    static [void] Progress([string]$text) {
        if ([EventBus]::Enabled) {
            [EventBus]::Emit('progress', @{ text = $text; done = 0; total = 0 })
            return
        }
        if ([Ui]::Muted()) { return }
        $w = [Ui]::Width()
        $t = $text
        if ($t.Length -gt ($w - 2)) { $t = $t.Substring(0, $w - 2) }
        Write-Host ("`r  " + $t.PadRight($w - 2)) -NoNewline
    }
    static [void] EndProgress() {
        if (-not [Ui]::Muted()) { Write-Host '' }
    }
    static [void] Head([string]$t) {
        [EventBus]::Log('head', $t)
        $bar = '=' * 72
        [Ui]::Line('', '')
        [Ui]::Line($bar, 'DarkCyan')
        [Ui]::Line('  ' + $t, 'White')
        [Ui]::Line($bar, 'DarkCyan')
    }
    static [bool] Confirm([string]$question, [bool]$assumeYes, [bool]$interactive) {
        if ($assumeYes) { return $true }
        if ((-not $interactive) -or [EventBus]::Enabled) { return $false }
        $answer = Read-Host ($question + ' [y/N]')
        return [bool]($answer -match '^\s*(y|yes)\s*$')
    }
    static [string] Ask([string]$prompt, [string]$default) {
        if ([EventBus]::Enabled) { return $default }
        $answer = Read-Host $prompt
        if ([string]::IsNullOrWhiteSpace($answer)) { return $default }
        return $answer.Trim()
    }
}

class EnvUtil {
    static [string] Get([string]$name) {
        $v = [Environment]::GetEnvironmentVariable($name)
        if ($null -eq $v) { return '' }
        return $v
    }
    static [string] Join([string]$a, [string]$b) {
        if ([string]::IsNullOrEmpty($a)) { return '' }
        return [System.IO.Path]::Combine($a, $b)
    }
    static [bool] OnWindows() {
        return ([Environment]::OSVersion.Platform -eq [PlatformID]::Win32NT)
    }
}

class Fmt {
    static [string] Bytes([double]$b) {
        if ($b -lt 0) { return 'n/a' }
        $units = @('B', 'KB', 'MB', 'GB', 'TB')
        $i = 0
        while ($b -ge 1024 -and $i -lt 4) { $b = $b / 1024; $i++ }
        return [string]::Format([Globalization.CultureInfo]::InvariantCulture, '{0:N1} {1}', $b, $units[$i])
    }
    static [string] Dur([double]$sec) {
        if ($sec -lt 0) { $sec = 0 }
        $t = [TimeSpan]::FromSeconds($sec)
        if ($t.TotalHours -ge 1) { return ([string][int][Math]::Floor($t.TotalHours)) + 'h ' + $t.Minutes.ToString('00') + 'm ' + $t.Seconds.ToString('00') + 's' }
        if ($t.TotalMinutes -ge 1) { return ([string]$t.Minutes) + 'm ' + $t.Seconds.ToString('00') + 's' }
        return ([string][int]$t.TotalSeconds) + 's'
    }
    static [string] Trunc([string]$s, [int]$max) {
        if ($null -eq $s) { return '' }
        $s = $s.Replace("`r", ' ').Replace("`n", ' ').Trim()
        if ($s.Length -le $max) { return $s }
        return $s.Substring(0, $max - 3) + '...'
    }
    static [string] Stamp() { return [datetime]::Now.ToString('yyyyMMdd-HHmmss', [Globalization.CultureInfo]::InvariantCulture) }
    static [string] Iso([datetime]$d) { return $d.ToString('yyyy-MM-dd HH:mm:ss', [Globalization.CultureInfo]::InvariantCulture) }
}

# Redaction
class RedactRule {
    [regex] $Rx
    [string] $Rep
    RedactRule([string]$pattern, [string]$replacement) {
        $this.Rx = [regex]::new($pattern, [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
        $this.Rep = $replacement
    }
}

# Two levels: Redact() = identity data only (safe for typed facts such as versions),
# RedactText() = Redact() + IPv4/IPv6 (for free text: log lines, event messages, command output).
class Redactor {
    hidden [System.Collections.Generic.List[object]] $Strict
    hidden [System.Collections.Generic.List[object]] $Net

    Redactor() {
        $users = [string[]]@([Environment]::UserName)
        $hostNames = [string[]]@([Environment]::MachineName, [EnvUtil]::Get('COMPUTERNAME'))
        $domains = [string[]]@([EnvUtil]::Get('USERDOMAIN'), [EnvUtil]::Get('USERDNSDOMAIN'))
        $this.Init($users, $hostNames, $domains)
    }
    Redactor([string[]]$users, [string[]]$hostNames) {
        $this.Init($users, $hostNames, [string[]]@())
    }

    hidden [void] Init([string[]]$users, [string[]]$hostNames, [string[]]$domains) {
        $this.Strict = [System.Collections.Generic.List[object]]::new()
        $this.Net = [System.Collections.Generic.List[object]]::new()
        $s = $this.Strict
        # credentials inside a URL must go first, otherwise the e-mail rule would eat "pass@host" and leave "user:" behind
        $s.Add([RedactRule]::new('(?<=://)[^/@\s:]+(?::[^/@\s]*)?@', '<CRED>@'))
        $s.Add([RedactRule]::new('[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}', '<EMAIL>'))
        $s.Add([RedactRule]::new('S-1-5-21-\d+-\d+-\d+(?:-\d+)?', '<SID>'))
        $s.Add([RedactRule]::new('\b[A-Z0-9]{5}(?:-[A-Z0-9]{5}){4}\b', '<KEY>'))
        $s.Add([RedactRule]::new('\\\\(?![?.])[A-Za-z0-9._$-]+\\[^\s"''<>|]+', '\\<SERVER>\<SHARE>'))
        $s.Add([RedactRule]::new('(\\Users\\)(?!Public\b|Default\b|All Users\b|Default User\b)[^\\\s"''<>|:*?/]+', '${1}<USER>'))
        foreach ($u in $users) { $this.AddWord($u, '<USER>', 2) }
        foreach ($h in $hostNames) { $this.AddWord($h, '<HOST>', 2) }
        foreach ($d in $domains) { if ($d -ne 'WORKGROUP') { $this.AddWord($d, '<DOMAIN>', 3) } }
        $s.Add([RedactRule]::new('\b(?:[0-9A-Fa-f]{2}[:-]){5}[0-9A-Fa-f]{2}\b', '<MAC>'))
        $n = $this.Net
        $n.Add([RedactRule]::new('(?<![\d.])(?:(?:25[0-5]|2[0-4]\d|1?\d?\d)\.){3}(?:25[0-5]|2[0-4]\d|1?\d?\d)(?![\d.])', '<IP>'))
        $n.Add([RedactRule]::new('(?<![0-9A-Fa-f:])(?:[0-9A-Fa-f]{1,4}:){4,7}[0-9A-Fa-f]{1,4}(?![0-9A-Fa-f:])', '<IP6>'))
        $n.Add([RedactRule]::new('\bfe80::[0-9A-Fa-f:%.]+', '<IP6>'))
    }

    hidden [void] AddWord([string]$word, [string]$token, [int]$minLen) {
        if ([string]::IsNullOrWhiteSpace($word)) { return }
        $w = $word.Trim()
        if ($w.Length -lt $minLen) { return }
        if ($w -ieq 'SYSTEM') { return }
        $pattern = '(?<![A-Za-z0-9_])' + [regex]::Escape($w) + '(?![A-Za-z0-9_])'
        $this.Strict.Add([RedactRule]::new($pattern, $token))
    }

    [string] Redact([string]$text) {
        if ([string]::IsNullOrEmpty($text)) { return $text }
        $t = $text
        foreach ($r in $this.Strict) { $t = $r.Rx.Replace($t, $r.Rep) }
        return $t
    }

    [string] RedactText([string]$text) {
        $t = $this.Redact($text)
        if ([string]::IsNullOrEmpty($t)) { return $t }
        foreach ($r in $this.Net) { $t = $r.Rx.Replace($t, $r.Rep) }
        return $t
    }
}

class Logger {
    [string] $Path
    hidden [Redactor] $Red

    Logger([string]$path, [Redactor]$red) {
        $this.Path = $path
        $this.Red = $red
        try {
            $dir = [System.IO.Path]::GetDirectoryName($path)
            if ($dir -and -not [System.IO.Directory]::Exists($dir)) { [void][System.IO.Directory]::CreateDirectory($dir) }
        }
        catch { }
    }

    [void] Write([string]$level, [string]$message) {
        try {
            $ts = [datetime]::Now.ToString('yyyy-MM-dd HH:mm:ss', [Globalization.CultureInfo]::InvariantCulture)
            $safe = $message
            if ($null -ne $this.Red) { $safe = $this.Red.RedactText($message) }
            [System.IO.File]::AppendAllText($this.Path, ($ts + ' [' + $level + '] ' + $safe + [Environment]::NewLine))
        }
        catch { }
    }
    [void] Info([string]$m) { $this.Write('INFO', $m) }
    [void] Warn([string]$m) { $this.Write('WARN', $m) }
    [void] Error([string]$m) { $this.Write('ERROR', $m) }
}

# Findings and report
class Finding {
    [string] $Id
    [string] $Category
    [Severity] $Severity
    [string] $Title
    [string] $Detail
    [string] $Remedy
    [bool] $Blocking

    Finding([string]$id, [string]$category, [Severity]$severity, [string]$title, [string]$detail, [string]$remedy, [bool]$blocking) {
        $this.Id = $id
        $this.Category = $category
        $this.Severity = $severity
        $this.Title = $title
        $this.Detail = $detail
        $this.Remedy = $remedy
        $this.Blocking = $blocking
    }

    [string] Tag() {
        switch ([int]$this.Severity) {
            0 { return 'info' }
            1 { return ' ok ' }
            2 { return 'WARN' }
            3 { return 'FAIL' }
            default { return 'CRIT' }
        }
        return 'info'
    }
}

class Report {
    [object] $Findings
    [object] $Facts
    [object] $Excerpts
    # the repairs OfficeRescue can make for these findings (RepairInfo)
    [object] $Offers
    [datetime] $Started
    hidden [Redactor] $Red

    Report([Redactor]$redactor) {
        $this.Red = $redactor
        $this.Findings = [System.Collections.Generic.List[object]]::new()
        $this.Facts = [ordered]@{}
        $this.Excerpts = [ordered]@{}
        $this.Offers = @()
        $this.Started = [datetime]::Now
    }

    # typed fact (identity redaction only)
    [void] AddFact([string]$section, [string]$key, [object]$value) { $this.Put($section, $key, $value, $false) }
    # free-text fact (identity + IP redaction)
    [void] AddText([string]$section, [string]$key, [object]$value) { $this.Put($section, $key, $value, $true) }

    hidden [void] Put([string]$section, [string]$key, [object]$value, [bool]$net) {
        if (-not $this.Facts.Contains($section)) { $this.Facts[$section] = [ordered]@{} }
        $this.Facts[$section][$key] = $this.Scrub($value, $net)
    }

    hidden [object] Scrub([object]$v, [bool]$net) {
        if ($null -eq $v) { return $null }
        if ($v -is [string]) {
            if ($net) { return $this.Red.RedactText([string]$v) }
            return $this.Red.Redact([string]$v)
        }
        if ($v -is [bool] -or $v -is [int] -or $v -is [long] -or $v -is [double] -or $v -is [decimal]) { return $v }
        if ($v -is [datetime]) { return [Fmt]::Iso([datetime]$v) }
        if ($v -is [System.Collections.IEnumerable]) {
            $out = [System.Collections.Generic.List[object]]::new()
            foreach ($i in $v) { $out.Add($this.Scrub($i, $net)) }
            return $out.ToArray()
        }
        $s = [string]$v
        if ($net) { return $this.Red.RedactText($s) }
        return $this.Red.Redact($s)
    }

    [void] AddExcerpt([string]$name, [string[]]$lines) {
        $safe = [System.Collections.Generic.List[string]]::new()
        foreach ($l in $lines) { $safe.Add($this.Red.RedactText([Fmt]::Trunc($l, 240))) }
        $this.Excerpts[$name] = $safe.ToArray()
    }

    [object] Add([string]$id, [string]$category, [Severity]$severity, [string]$title, [string]$detail, [string]$remedy, [bool]$blocking) {
        $f = [Finding]::new($id, $category, $severity, $this.Red.RedactText($title), $this.Red.RedactText($detail), $this.Red.RedactText($remedy), $blocking)
        $this.Findings.Add($f)
        return $f
    }
    [object] Add([string]$id, [string]$category, [Severity]$severity, [string]$title, [string]$detail, [string]$remedy) {
        return $this.Add($id, $category, $severity, $title, $detail, $remedy, $false)
    }

    [bool] Has([string]$idPrefix) {
        foreach ($f in $this.Findings) { if ($f.Id -like ($idPrefix + '*')) { return $true } }
        return $false
    }

    [int] Count([Severity]$sev) {
        $n = 0
        foreach ($f in $this.Findings) { if ($f.Severity -eq $sev) { $n++ } }
        return $n
    }

    [object] Blockers() {
        $b = [System.Collections.Generic.List[object]]::new()
        foreach ($f in $this.Findings) { if ($f.Blocking -and [int]$f.Severity -ge 3) { $b.Add($f) } }
        return $b.ToArray()
    }

    hidden [string] Render([object]$v) {
        if ($null -eq $v) { return '' }
        if ($v -is [bool]) { if ($v) { return 'true' } else { return 'false' } }
        if ($v -is [System.Collections.IEnumerable] -and -not ($v -is [string])) {
            $parts = [System.Collections.Generic.List[string]]::new()
            foreach ($i in $v) { $parts.Add([string]$i) }
            return ($parts.ToArray() -join '; ')
        }
        return [string]$v
    }

    # most severe first, insertion order kept inside a severity
    hidden [object] Sorted() {
        $out = [System.Collections.Generic.List[object]]::new()
        for ($s = 4; $s -ge 0; $s--) {
            foreach ($f in $this.Findings) { if ([int]$f.Severity -eq $s) { $out.Add($f) } }
        }
        return $out.ToArray()
    }

    [string] ToText([object]$hypotheses, [string]$toolVersion, [object]$meta) {
        $sb = [System.Text.StringBuilder]::new()
        [void]$sb.AppendLine('OfficeRescue diagnostic report  v' + $toolVersion)
        [void]$sb.AppendLine('generated: ' + [Fmt]::Iso([datetime]::Now))
        if ($null -ne $meta) { foreach ($k in $meta.Keys) { [void]$sb.AppendLine($k + ': ' + $this.Render($meta[$k])) } }
        [void]$sb.AppendLine('All identity data (user, host, SID, e-mail, IP, MAC, keys) is redacted. Review before sharing.')
        [void]$sb.AppendLine('')
        [void]$sb.AppendLine('SUMMARY  critical=' + $this.Count([Severity]::Critical) + '  fail=' + $this.Count([Severity]::Fail) + '  warn=' + $this.Count([Severity]::Warn) + '  ok=' + $this.Count([Severity]::Pass))
        [void]$sb.AppendLine('------------------------------------------------------------------------')
        $sorted = $this.Sorted()
        $passes = [System.Collections.Generic.List[string]]::new()
        foreach ($f in $sorted) {
            if ($f.Severity -eq [Severity]::Pass) { $passes.Add($f.Title); continue }
            $flag = ''
            if ($f.Blocking) { $flag = '  [blocks install]' }
            [void]$sb.AppendLine('[' + $f.Tag() + '] ' + $f.Id + $flag)
            [void]$sb.AppendLine('       ' + $f.Title)
            if ($f.Detail) { [void]$sb.AppendLine('       why: ' + $f.Detail) }
            if ($f.Remedy) { [void]$sb.AppendLine('       fix: ' + $f.Remedy) }
        }
        if ($passes.Count -gt 0) {
            [void]$sb.AppendLine('')
            [void]$sb.AppendLine('CHECKED AND FINE')
            foreach ($p in $passes) { [void]$sb.AppendLine('  [ ok ] ' + $p) }
        }
        if ($null -ne $hypotheses -and @($hypotheses).Count -gt 0) {
            [void]$sb.AppendLine('')
            [void]$sb.AppendLine('LIKELY ROOT CAUSES (ranked)')
            [void]$sb.AppendLine('------------------------------------------------------------------------')
            $rank = 1
            foreach ($h in $hypotheses) {
                [void]$sb.AppendLine([string]$rank + '. ' + $h.Title + '  (' + $h.Strength() + ')')
                foreach ($e in $h.Evidence) { [void]$sb.AppendLine('     - ' + $e) }
                [void]$sb.AppendLine('     plan: ' + $h.Plan)
                $rank++
            }
        }
        if (@($this.Offers).Count -gt 0) {
            [void]$sb.AppendLine('')
            [void]$sb.AppendLine('WHAT OFFICERESCUE CAN FIX')
            [void]$sb.AppendLine('------------------------------------------------------------------------')
            $ids = [System.Collections.Generic.List[string]]::new()
            foreach ($o in $this.Offers) {
                $mark = '[ ]'
                if ($o.Ticked) { $mark = '[x]'; $ids.Add($o.Id) }
                [void]$sb.AppendLine($mark + ' ' + $o.Id + '  ' + $o.Title + '  (' + $o.Time + ')')
                if ($o.Reason) { [void]$sb.AppendLine('       for: ' + $this.Red.RedactText($o.Reason)) }
                [void]$sb.AppendLine('       what: ' + $o.What)
            }
            [void]$sb.AppendLine('In the window: tick them and press "Fix the ticked problems". From PowerShell, as administrator:')
            if ($ids.Count -eq 0) { foreach ($o in $this.Offers) { $ids.Add($o.Id) } }
            [void]$sb.AppendLine('  .\OfficeRescue.ps1 -Mode Repair -Fix ' + ($ids.ToArray() -join ','))
        }
        [void]$sb.AppendLine('')
        [void]$sb.AppendLine('FACTS')
        [void]$sb.AppendLine('------------------------------------------------------------------------')
        foreach ($sec in $this.Facts.Keys) {
            [void]$sb.AppendLine('[' + $sec + ']')
            $d = $this.Facts[$sec]
            foreach ($k in $d.Keys) { [void]$sb.AppendLine('  ' + $k + ' = ' + $this.Render($d[$k])) }
        }
        if ($this.Excerpts.Count -gt 0) {
            [void]$sb.AppendLine('')
            [void]$sb.AppendLine('LOG / EVENT EXCERPTS (redacted, trimmed)')
            [void]$sb.AppendLine('------------------------------------------------------------------------')
            foreach ($name in $this.Excerpts.Keys) {
                [void]$sb.AppendLine('[' + $name + ']')
                foreach ($l in $this.Excerpts[$name]) { [void]$sb.AppendLine('  ' + $l) }
            }
        }
        return $sb.ToString()
    }

    [string] ToJson([object]$hypotheses, [string]$toolVersion, [object]$meta) {
        $f = [System.Collections.Generic.List[object]]::new()
        foreach ($x in $this.Findings) {
            $f.Add([ordered]@{ id = $x.Id; category = $x.Category; severity = $x.Severity.ToString(); blocking = $x.Blocking; title = $x.Title; detail = $x.Detail; remedy = $x.Remedy })
        }
        $h = [System.Collections.Generic.List[object]]::new()
        if ($null -ne $hypotheses) {
            foreach ($x in $hypotheses) { $h.Add([ordered]@{ id = $x.Id; title = $x.Title; strength = $x.Strength(); score = $x.Score; evidence = @($x.Evidence); plan = $x.Plan }) }
        }
        $fx = [System.Collections.Generic.List[object]]::new()
        foreach ($o in $this.Offers) { $fx.Add([ordered]@{ id = $o.Id; title = $o.Title; ticked = [bool]$o.Ticked; time = $o.Time; restart = [bool]$o.Restart; reason = $this.Red.RedactText([string]$o.Reason) }) }
        $doc = [ordered]@{
            tool       = 'OfficeRescue'
            version    = $toolVersion
            generated  = [Fmt]::Iso([datetime]::Now)
            meta       = $meta
            findings   = $f.ToArray()
            hypotheses = $h.ToArray()
            repairs    = $fx.ToArray()
            facts      = $this.Facts
            excerpts   = $this.Excerpts
        }
        $json = $doc | ConvertTo-Json -Depth 8
        return $json.Replace('\u003c', '<').Replace('\u003e', '>').Replace('\u0027', "'").Replace('\u0026', '&')
    }
}

class Ctx {
    [string] $Mode = 'Diagnose'
    [string] $ScriptDir = ''
    [string] $OutDir = ''
    [string] $WorkDir = ''
    # set when no safe work folder could be made; nothing that runs downloaded programs may start then
    [string] $WorkProblem = ''
    [string] $Stamp = ''
    [string] $Version = ''
    [string] $PSVer = ''
    [string] $PSEdition = ''
    [bool] $IsAdmin = $false
    [bool] $Deep = $false
    [bool] $DryRun = $false
    [bool] $Yes = $false
    [bool] $Force = $false
    [bool] $Interactive = $false
    [bool] $Aggressive = $false
    [bool] $Silent = $false
    [bool] $NoUpdates = $false
    [bool] $NoRestorePoint = $false
    [bool] $NoClipboard = $false
    [bool] $HideConsole = $false
    [bool] $KeepSource = $false
    [bool] $SkipSig = $false
    [string] $OdtPath = ''
    [string] $ProductKey = 'Auto'
    [string] $Arch = 'Auto'
    [string] $Channel = ''
    [string] $Language = 'MatchOS'
    [string] $Apps = 'Word,Excel,PowerPoint'
    [string] $TemplatePath = ''
    # -Mode Repair: the repair ids to run
    [string] $Fix = ''
    # measured by the check: what "Free up disk space" and "Empty the Recycle Bin" would free (-1 = not measured)
    [long] $Freeable = -1
    [long] $Recycle = -1
    [int] $StallMinutes = 12
    [int] $MaxAttempts = 2
    [bool] $EventStream = $false
    [bool] $Escalate = $false
    [string] $Demo = ''
    [bool] $DemoFast = $false
    [string] $CancelFile = ''
    [string] $AddOns = ''
    [string] $ScriptPath = ''
    [int] $ParentPid = 0
    [datetime] $ParentCheckedAt = [datetime]::MinValue
    [bool] $ParentGone = $false
    [string] $ResultMessage = ''
    [Redactor] $Redactor
    [Logger] $Log
    [Report] $Report

    # True when the front end asked for a stop (the cancel file appeared) or has gone away.
    [bool] Cancelled() {
        if (-not [string]::IsNullOrEmpty($this.CancelFile) -and [System.IO.File]::Exists($this.CancelFile)) { return $true }
        if ($this.ParentPid -gt 0) {
            if ($this.ParentGone) { return $true }
            $now = [datetime]::Now
            if (($now - $this.ParentCheckedAt).TotalSeconds -ge 3) {
                $this.ParentCheckedAt = $now
                try { [void][System.Diagnostics.Process]::GetProcessById($this.ParentPid) }
                catch { $this.ParentGone = $true }
            }
            return $this.ParentGone
        }
        return $false
    }
}
