class Json {
    static [string] Esc([string]$s) {
        if ($null -eq $s) { return '' }
        $sb = [System.Text.StringBuilder]::new($s.Length + 8)
        foreach ($ch in $s.ToCharArray()) {
            $n = [int]$ch
            if ($ch -eq [char]'"') { [void]$sb.Append('\"') }
            elseif ($ch -eq [char]'\') { [void]$sb.Append('\\') }
            elseif ($n -eq 10) { [void]$sb.Append('\n') }
            elseif ($n -eq 13) { [void]$sb.Append('\r') }
            elseif ($n -eq 9) { [void]$sb.Append('\t') }
            elseif ($n -lt 32 -or $n -gt 126) { [void]$sb.Append('\u' + $n.ToString('x4')) }
            else { [void]$sb.Append($ch) }
        }
        return $sb.ToString()
    }

    static [string] Value([object]$v) {
        if ($null -eq $v) { return 'null' }
        if ($v -is [bool]) { if ($v) { return 'true' } else { return 'false' } }
        if ($v -is [string]) { return '"' + [Json]::Esc($v) + '"' }
        if ($v -is [char]) { return '"' + [Json]::Esc([string]$v) + '"' }
        if ($v -is [datetime]) { return '"' + [Json]::Esc($v.ToString('yyyy-MM-ddTHH:mm:ss', [Globalization.CultureInfo]::InvariantCulture)) + '"' }
        if ($v -is [enum]) { return '"' + [Json]::Esc($v.ToString()) + '"' }
        if ($v -is [double] -or $v -is [single]) {
            $d = [double]$v
            if ([double]::IsNaN($d) -or [double]::IsInfinity($d)) { return 'null' }
            return $d.ToString('R', [Globalization.CultureInfo]::InvariantCulture)
        }
        if ($v -is [int] -or $v -is [long] -or $v -is [int16] -or $v -is [byte] -or $v -is [uint32] -or $v -is [uint64] -or $v -is [uint16] -or $v -is [decimal]) {
            return ([System.Convert]::ToString($v, [Globalization.CultureInfo]::InvariantCulture))
        }
        if ($v -is [System.Collections.IDictionary]) {
            $parts = [System.Collections.Generic.List[string]]::new()
            foreach ($k in $v.Keys) { $parts.Add('"' + [Json]::Esc([string]$k) + '":' + [Json]::Value($v[$k])) }
            return '{' + ($parts.ToArray() -join ',') + '}'
        }
        if ($v -is [System.Collections.IEnumerable]) {
            $items = [System.Collections.Generic.List[string]]::new()
            foreach ($x in $v) { $items.Add([Json]::Value($x)) }
            return '[' + ($items.ToArray() -join ',') + ']'
        }
        return '"' + [Json]::Esc([string]$v) + '"'
    }
}

# One JSON object per line on stdout, each starting with a fixed prefix, so a parent process
# (the GUI) can follow the engine without scraping console text.
class EventBus {
    static [bool] $Enabled = $false
    static [long] $Count = 0
    static [string] $Prefix = '@@OR@@'

    static [void] Emit([string]$type, [System.Collections.IDictionary]$data) {
        if (-not [EventBus]::Enabled) { return }
        [EventBus]::Count = [EventBus]::Count + 1
        $obj = [ordered]@{ t = $type; n = [EventBus]::Count }
        if ($null -ne $data) { foreach ($k in $data.Keys) { $obj[[string]$k] = $data[$k] } }
        $line = [EventBus]::Prefix + [Json]::Value($obj)
        try {
            [Console]::Out.WriteLine($line)
            [Console]::Out.Flush()
        }
        catch { }
    }

    static [void] Log([string]$level, [string]$text) {
        [EventBus]::Emit('log', @{ level = $level; text = $text })
    }

    # Declares the steps of the run up front, as 'id|title' pairs, so a front end can draw them.
    static [void] Plan([string[]]$phases) {
        $list = [System.Collections.Generic.List[object]]::new()
        foreach ($p in $phases) {
            $i = $p.IndexOf('|')
            $list.Add(@{ id = $p.Substring(0, $i); title = $p.Substring($i + 1) })
        }
        [EventBus]::Emit('plan', @{ phases = $list.ToArray() })
    }

    # state: start | ok | warn | fail | skip
    static [void] Phase([string]$id, [string]$state, [string]$note) {
        [EventBus]::Emit('phase', @{ id = $id; state = $state; note = $note })
    }

    static [void] Done([int]$code, [bool]$ok, [bool]$restart, [string]$message) {
        [EventBus]::Emit('done', @{ code = $code; ok = $ok; restart = $restart; message = $message })
    }
}
