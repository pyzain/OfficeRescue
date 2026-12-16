# Lines of the Windows hosts file that point Microsoft names somewhere else. Privacy "blocker" tools add
# them. Only the names Office setup, sign-in and Windows repair need are a problem; blocked telemetry is not,
# so the repair leaves those lines alone.
class HostsFile {
    static [string] Path() {
        return [EnvUtil]::Join([EnvUtil]::Join([EnvUtil]::Get('SystemRoot'), 'System32\drivers\etc'), 'hosts')
    }

    static [bool] Needed([string]$name) {
        $n = ([string]$name).Trim().TrimEnd([char]'.').ToLowerInvariant()
        if ($n -match '(^|\.)officecdn\.microsoft\.com(\.edgesuite\.net)?$') { return $true }
        if ($n -match '(^|\.)officeapps\.live\.com$') { return $true }
        if ($n -match '(^|\.)(config\.office\.com|office\.com|officeclient\.microsoft\.com|officeredir\.microsoft\.com)$') { return $true }
        if ($n -match '^(go\.microsoft\.com|download\.microsoft\.com|aka\.ms)$') { return $true }
        if ($n -match '(^|\.)(login\.microsoftonline\.com|login\.live\.com|account\.live\.com)$') { return $true }
        if ($n -match '(^|\.)(windowsupdate\.com|update\.microsoft\.com|delivery\.mp\.microsoft\.com)$') { return $true }
        return $false
    }

    # The address and the names of a line; empty when the line is blank or a comment.
    static [string[]] Tokens([string]$line) {
        $t = ([string]$line).Trim()
        if ($t.Length -eq 0 -or $t.StartsWith('#')) { return [string[]]@() }
        $hash = $t.IndexOf('#')
        if ($hash -ge 0) { $t = $t.Substring(0, $hash).Trim() }
        return [string[]]$t.Split([char[]]@(' ', [char]9), [System.StringSplitOptions]::RemoveEmptyEntries)
    }

    static [bool] IsNullAddress([string]$address) {
        return [bool]($address -match '^(0\.0\.0\.0|127\.\d+\.\d+\.\d+|::1|::)$')
    }

    # 'office' (blocks a name Office needs), 'block' (blocks another Microsoft name), 'map' (sends a Microsoft
    # name to another address) or '' for every other line.
    static [string] Kind([string]$line) {
        $tokens = [HostsFile]::Tokens($line)
        if ($tokens.Length -lt 2) { return '' }
        $names = $tokens[1..($tokens.Length - 1)]
        if ((($names -join ' ')) -notmatch '(?i)microsoft|office|live\.com|windowsupdate|msedge|azureedge|msft|msocdn|sharepoint|onedrive|akamai|aka\.ms') { return '' }
        if (-not [HostsFile]::IsNullAddress($tokens[0])) { return 'map' }
        foreach ($n in $names) { if ([HostsFile]::Needed($n)) { return 'office' } }
        return 'block'
    }

    static [string] Names([string]$line) {
        $tokens = [HostsFile]::Tokens($line)
        if ($tokens.Length -lt 2) { return '' }
        return ($tokens[1..($tokens.Length - 1)] -join ' ')
    }

    # The file with every line that blocks a name Office needs turned into a comment. Other names on the same
    # line stay blocked on a new line of their own, so a privacy choice is kept.
    static [string[]] Unblock([string[]]$lines, [string]$note) {
        $out = [System.Collections.Generic.List[string]]::new()
        foreach ($l in $lines) {
            if ([HostsFile]::Kind($l) -ne 'office') { $out.Add($l); continue }
            $tokens = [HostsFile]::Tokens($l)
            $keep = [System.Collections.Generic.List[string]]::new()
            foreach ($n in $tokens[1..($tokens.Length - 1)]) { if (-not [HostsFile]::Needed($n)) { $keep.Add($n) } }
            $out.Add('# ' + $note + ': ' + $l.Trim())
            if ($keep.Count -gt 0) { $out.Add($tokens[0] + ' ' + ($keep.ToArray() -join ' ')) }
        }
        return $out.ToArray()
    }
}

class NetCheck : DiagCheck {
    NetCheck([Ctx]$ctx) {
        $this.Ctx = $ctx; $this.Name = 'net'; $this.Title = 'Network, proxy, TLS and clock'; $this.Category = 'Network'; $this.Quick = $true
    }

    # First host:port inside a proxy string such as "host:8080" or "http=host:80;https=host:443".
    hidden [hashtable] ParseProxy([string]$text) {
        $r = @{ HostName = ''; Port = 0 }
        if (-not [string]::IsNullOrEmpty($text)) {
            $m = [regex]::Match($text, '(?i)(?:^|[;=\s])(?:https?=)?([a-z0-9][a-z0-9\.\-_]*):(\d{1,5})')
            if ($m.Success) { $r.HostName = $m.Groups[1].Value; $r.Port = [int]$m.Groups[2].Value }
        }
        return $r
    }

    hidden [string] Summarize([hashtable]$tcp, [hashtable]$http) {
        if (-not $tcp.Resolved) { return ('DNS failed: ' + [Fmt]::Trunc([string]$tcp.Error, 80)) }
        if (-not $tcp.Connected) { return ('DNS ok, TCP 443 failed: ' + [Fmt]::Trunc([string]$tcp.Error, 80)) }
        $s = 'DNS ok, TCP ok (' + [string]$tcp.Ms + ' ms)'
        if ($http.Answered) {
            $s = $s + ', HTTPS answered ' + [string]$http.Status
            if ($http.ViaProxy) { $s = $s + ' via proxy' }
        }
        else { $s = $s + ', HTTPS failed: ' + [Fmt]::Trunc([string]$http.Error, 90) }
        return $s
    }

    hidden [double] SkewMinutes([string]$dateHeader) { return [NetUtil]::SkewMinutes($dateHeader) }

    [void] Run() {
        $ie = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Internet Settings'

        # connected adapters (names only, never addresses)
        $up = [System.Collections.Generic.List[string]]::new()
        $vpn = [System.Collections.Generic.List[string]]::new()
        foreach ($a in [CimUtil]::Query('Win32_NetworkAdapter', '', 'NetConnectionStatus=2')) {
            $n = [string]$a.Name
            $up.Add($n)
            if ($n -match '(?i)\bvpn\b|tap-windows|wintun|wireguard|openvpn|anyconnect|fortinet|globalprotect|pulse secure|nordlynx|nordvpn|protonvpn|expressvpn|zerotier|tailscale|hamachi|sophos ssl|check point') { $vpn.Add($n) }
        }
        $this.Text('Connected adapters', $up.ToArray())
        if ($up.Count -eq 0) {
            $this.Note('NET.NOLINK', [Severity]::Warn, 'Windows lists no connected network adapter', 'Either the PC is offline or the adapter query failed; the reachability probes below decide which.', 'Connect to Wi-Fi or a cable.')
        }
        if ($vpn.Count -gt 0) {
            $this.Note('NET.VPN', [Severity]::Warn, ('VPN or tunnel adapter is connected: ' + ($vpn.ToArray() -join ', ')), 'VPN and split-tunnel clients can reroute or block the Office CDN and are a known trigger of Click-to-Run stalls.', 'Disconnect the VPN while installing.')
        }

        # reachability of the hosts Office setup really uses
        $targets = @(
            @('officecdn.microsoft.com', 'cdn'),
            @('c2rsetup.officeapps.live.com', 'aux'),
            @('go.microsoft.com', 'aux'),
            @('download.microsoft.com', 'aux')
        )
        $okCount = 0
        $skew = [double]::NaN
        foreach ($t in $targets) {
            $h = [string]$t[0]
            $isCdn = ([string]$t[1] -eq 'cdn')
            $tcp = [NetUtil]::TcpProbe($h, 443, 6000)
            $http = @{ Answered = $false; Status = 0; Ms = -1; Date = ''; Error = ''; ViaProxy = $false }
            if ($tcp.Connected) { $http = [NetUtil]::HttpProbe(('https://' + $h + '/'), 8000) }
            $this.Fact(('Reach ' + $h), $this.Summarize($tcp, $http))
            if ($tcp.Connected -and $http.Answered) {
                $okCount++
                if ([double]::IsNaN($skew) -and $http.Date) { $skew = $this.SkewMinutes([string]$http.Date) }
            }
            elseif (-not $tcp.Resolved) {
                $this.Note('NET.DNS', [Severity]::Fail, ('Cannot resolve ' + $h), [Fmt]::Trunc([string]$tcp.Error, 120), 'Check DNS (try 1.1.1.1 or 8.8.8.8), the hosts file and VPN software.', $isCdn)
            }
            elseif (-not $tcp.Connected) {
                $this.Note('NET.TCP', [Severity]::Fail, ('Cannot open a connection to ' + $h + ':443'), [Fmt]::Trunc([string]$tcp.Error, 120), 'A firewall, proxy or filter is blocking HTTPS to Microsoft.', $isCdn)
            }
            else {
                $this.Note('NET.TLS', [Severity]::Fail, ('Connected to ' + $h + ' but the HTTPS request failed'), [Fmt]::Trunc([string]$http.Error, 140), 'Usually TLS inspection, a broken proxy or a wrong system clock.', $isCdn)
            }
        }
        if ($okCount -eq 0) {
            $this.Note('NET.NOINTERNET', [Severity]::Fail, 'No Microsoft download host is reachable over HTTPS', 'Setup has nothing to download from.', 'Fix the connection first (see the findings above).', $true)
        }
        elseif ($okCount -eq $targets.Count) { $this.Pass('NET.OK', 'All Microsoft download hosts are reachable over HTTPS') }

        # clock (taken from the HTTP Date header of the first answered probe)
        if (-not [double]::IsNaN($skew)) {
            $this.Fact('Clock difference vs. Microsoft servers (minutes)', [Math]::Round($skew, 1))
            $abs = [Math]::Abs($skew)
            if ($abs -gt 1440) {
                $this.Note('NET.CLOCK', [Severity]::Fail, 'The system clock is more than a day off', 'Certificates and signatures are validated against the clock; setup fails with secure-channel / certificate errors.', 'Set the correct date, time and time zone (Settings > Time & language), then re-run.', $true)
            }
            elseif ($abs -gt 5) {
                $this.Note('NET.CLOCK', [Severity]::Warn, ('The system clock is off by about ' + [Math]::Round($abs, 0) + ' minutes'), 'Small drifts are usually tolerated, large ones break TLS validation.', 'Sync the clock (Settings > Time & language > Sync now).')
            }
            else { $this.Pass('NET.CLOCK.OK', 'System clock agrees with Microsoft servers') }
        }

        # proxies
        $userOn = ([RegUtil]::GetInt('HKCU', '64', $ie, 'ProxyEnable', 0) -eq 1)
        $userProxy = $this.ParseProxy([RegUtil]::GetString('HKCU', '64', $ie, 'ProxyServer'))
        $pac = ([RegUtil]::GetString('HKCU', '64', $ie, 'AutoConfigURL').Length -gt 0)
        $this.Fact('Browser (WinINET) proxy enabled for this user', $userOn)
        if ($userOn -and $userProxy.Port -gt 0) { $this.Fact('Browser proxy port', $userProxy.Port) }
        $this.Fact('Proxy auto-config (PAC) script configured', $pac)

        $blob = [RegUtil]::Get('HKLM', '64', ($ie + '\Connections'), 'WinHttpSettings')
        $winhttp = 'direct'
        $whProxy = @{ HostName = ''; Port = 0 }
        $whExplicit = $false
        if ($blob -is [byte[]] -and $blob.Length -gt 12) {
            $fl = [int]$blob[8]
            $parts = [System.Collections.Generic.List[string]]::new()
            if (($fl -band 2) -ne 0) { $parts.Add('proxy server'); $whExplicit = $true }
            if (($fl -band 4) -ne 0) { $parts.Add('PAC script') }
            if (($fl -band 8) -ne 0) { $parts.Add('auto-detect') }
            if ($parts.Count -gt 0) { $winhttp = ($parts.ToArray() -join ' + ') }
            if ($whExplicit) {
                $len = [BitConverter]::ToInt32($blob, 12)
                if ($len -gt 0 -and $blob.Length -ge (16 + $len)) {
                    $whProxy = $this.ParseProxy([System.Text.Encoding]::ASCII.GetString($blob, 16, $len))
                }
            }
        }
        $this.Fact('System (WinHTTP) proxy - what the Click-to-Run service, which runs as SYSTEM, can use', $winhttp)
        if ($whExplicit -and $whProxy.Port -gt 0) {
            $this.Fact('System proxy port', $whProxy.Port)
            $pt = [NetUtil]::TcpProbe([string]$whProxy.HostName, [int]$whProxy.Port, 4000)
            $this.Fact('System proxy reachable', [bool]$pt.Connected)
            if (-not $pt.Connected) {
                $this.Note('NET.PROXY.DEAD', [Severity]::Fail, 'A system-wide proxy is configured but not reachable', 'If the Click-to-Run service is forced through a dead proxy, downloads stall or fail (the classic hang at about 10%).', 'If this PC is not on that network, clear it: netsh winhttp reset proxy')
            }
            else {
                $this.Note('NET.PROXY.WINHTTP', [Severity]::Info, 'A system-wide proxy is configured and reachable', 'Setup will go through it. If the proxy needs a login, downloads can fail with 407.', '')
            }
        }
        elseif ($userOn -and -not $whExplicit) {
            $this.Note('NET.PROXY.MISMATCH', [Severity]::Info, 'A browser proxy is set but the system (WinHTTP) setting is direct', 'The browser and the Click-to-Run service may take different routes.', 'If downloads fail only in setup, run: netsh winhttp import proxy source=ie')
        }
        $envProxies = [System.Collections.Generic.List[string]]::new()
        foreach ($n in @('HTTP_PROXY', 'HTTPS_PROXY', 'ALL_PROXY')) { if ([EnvUtil]::Get($n).Length -gt 0) { $envProxies.Add($n) } }
        $this.Fact('Proxy environment variables set', $envProxies.ToArray())

        # hosts file: privacy "blockers" often null-route Microsoft domains
        $hostsPath = [HostsFile]::Path()
        $needed = [System.Collections.Generic.List[string]]::new()
        $blocked = [System.Collections.Generic.List[string]]::new()
        $mapped = [System.Collections.Generic.List[string]]::new()
        if ([System.IO.File]::Exists($hostsPath)) {
            foreach ($line in [System.IO.File]::ReadAllLines($hostsPath)) {
                switch ([HostsFile]::Kind($line)) {
                    'office' { $needed.Add([HostsFile]::Names($line)) }
                    'block' { $blocked.Add([HostsFile]::Names($line)) }
                    'map' { $mapped.Add([HostsFile]::Names($line)) }
                }
            }
        }
        $this.Fact('hosts-file entries that null-route names Office needs', $needed.Count)
        $this.Fact('hosts-file entries that null-route other Microsoft names', $blocked.Count)
        $this.Fact('hosts-file entries that redirect Microsoft/Office names', $mapped.Count)
        if ($needed.Count -gt 0 -or $blocked.Count -gt 0) {
            $shown = [System.Collections.Generic.List[string]]::new()
            foreach ($b in $needed) { if ($shown.Count -lt 15) { $shown.Add('blocked, needed by Office: ' + $b) } }
            foreach ($b in $blocked) { if ($shown.Count -lt 15) { $shown.Add('blocked: ' + $b) } }
            $this.Ctx.Report.AddExcerpt('hosts file (Microsoft-related entries, addresses removed)', $shown.ToArray())
        }
        if ($needed.Count -gt 0) {
            $this.Note('NET.HOSTS.BLOCK', [Severity]::Fail, ([string]$needed.Count + ' hosts-file entries block servers Office needs'), 'Privacy or "blocker" tools write these lines. They stop Office from downloading its files, signing in, or Windows from getting repair files.', 'Let OfficeRescue turn those lines off (it keeps a copy of the file and leaves your other blocks alone), or remove them from the hosts file yourself.')
        }
        elseif ($mapped.Count -gt 0) {
            $this.Note('NET.HOSTS.MAP', [Severity]::Warn, ([string]$mapped.Count + ' hosts-file entries redirect Microsoft/Office names'), 'Unexpected redirects can send downloads to the wrong server.', 'Review the hosts file.')
        }
        if ($blocked.Count -gt 0) {
            $this.Note('NET.HOSTS.PRIVACY', [Severity]::Info, ([string]$blocked.Count + ' hosts-file entries block other Microsoft services (usually telemetry)'), 'A privacy tool added them. They do not affect installing or repairing Office.', '')
        }

        # TLS 1.2 must not be switched off for the client side
        $tls = 'SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols\TLS 1.2\Client'
        $tlsEnabled = [RegUtil]::GetInt('HKLM', '64', $tls, 'Enabled', -99)
        $this.Fact('TLS 1.2 client Enabled value (-99 = not set)', $tlsEnabled)
        if ($tlsEnabled -eq 0) {
            $this.Note('NET.TLS12', [Severity]::Fail, 'TLS 1.2 is disabled for client connections', 'Microsoft download servers require TLS 1.2 or newer, so every download fails.', 'Remove the SCHANNEL override (or set Enabled to 1), then restart.', $true)
        }
    }
}

class TempCheck : DiagCheck {
    TempCheck([Ctx]$ctx) {
        $this.Ctx = $ctx; $this.Name = 'temp'; $this.Title = 'Temp folder, long paths and file-system basics'; $this.Category = 'Filesystem'; $this.Quick = $true
    }
    [void] Run() {
        $tmp = [EnvUtil]::Get('TEMP')
        $exists = [System.IO.Directory]::Exists($tmp)
        $writable = $false
        if ($exists) { $writable = ([FsUtil]::FirstWritable([string[]]@($tmp)).Length -gt 0) }
        $this.Fact('TEMP folder exists', $exists)
        $this.Fact('TEMP folder writable', $writable)
        $this.Fact('TEMP path length', $tmp.Length)
        if (-not $writable) {
            $this.Note('FS.TEMP', [Severity]::Fail, 'The TEMP folder is missing or not writable', 'Setup extracts and logs into TEMP and cannot continue without it.', 'Recreate the folder or fix its permissions (also check TEMP/TMP environment variables).', $true)
        }
        else { $this.Pass('FS.TEMP.OK', 'TEMP folder is writable') }
        if ($tmp -cmatch '[^\u0000-\u007F]') {
            $this.Note('FS.TEMP.NONASCII', [Severity]::Warn, 'The TEMP path contains non-ASCII characters', 'Some installers mishandle such paths (the profile folder name is the usual source).', 'Point -WorkDir at a plain ASCII folder such as C:\OfficeRescue.')
        }
        try {
            $root = [System.IO.Path]::GetPathRoot($tmp)
            if ($root -and $root.Length -ge 2 -and $root[1] -eq [char]':') {
                $di = [System.IO.DriveInfo]::new($root)
                $this.Fact('TEMP drive free', [Fmt]::Bytes([double]$di.AvailableFreeSpace))
                if ($di.AvailableFreeSpace -lt 2147483648) {
                    $this.Note('FS.TEMP.SPACE', [Severity]::Warn, 'Less than 2 GB free on the drive holding TEMP', 'Setup unpacks its engine and logs there.', 'Free space or move TEMP.')
                }
            }
        }
        catch { }
        $this.Fact('Win32 long paths enabled', ([RegUtil]::GetInt('HKLM', '64', 'SYSTEM\CurrentControlSet\Control\FileSystem', 'LongPathsEnabled', 0) -eq 1))
        $sysTemp = [EnvUtil]::Join([EnvUtil]::Get('SystemRoot'), 'Temp')
        $this.Fact('Windows\Temp exists', [System.IO.Directory]::Exists($sysTemp))
        # what "Free up disk space" would free; only for a full check, it reads a few folders for some seconds
        if ($this.Ctx.Mode -eq 'Diagnose' -and $this.Ctx.IsAdmin) {
            $this.Ctx.Freeable = [TempSweep]::Freeable()
            $this.Fact('Temporary files OfficeRescue can clear', [Fmt]::Bytes([double]$this.Ctx.Freeable))
            if (-not $this.Ctx.Report.Has('ENV.OTHERUSER')) {
                $this.Ctx.Recycle = [TempSweep]::RecycleBytes()
                if ($this.Ctx.Recycle -ge 0) { $this.Fact('Recycle Bin', [Fmt]::Bytes([double]$this.Ctx.Recycle)) }
            }
        }
    }
}

class OfficeCheck : DiagCheck {
    [OfficeState] $State

    OfficeCheck([Ctx]$ctx, [OfficeState]$state) {
        $this.Ctx = $ctx; $this.State = $state
        $this.Name = 'office'; $this.Title = 'Installed Office, leftovers and Click-to-Run health'; $this.Category = 'Office'; $this.Quick = $true
    }

    hidden [string] ChannelName([string]$url) {
        if ([string]::IsNullOrEmpty($url)) { return '' }
        $map = @{
            '492350f6-3a01-4f97-b9c0-c7c6ddf67d60' = 'Current Channel'
            '55336b82-a18d-4dd6-b5f6-9e5095c314a6' = 'Monthly Enterprise Channel'
            '7ffbc6bf-bc32-4f92-8982-f9dd17fd3114' = 'Semi-Annual Enterprise Channel'
            'f2e724c1-748f-4b47-8fb8-8e0d210e9208' = 'Office 2019 volume (PerpetualVL2019)'
            '5030841d-c919-4594-8d2d-84ae4f96e58e' = 'Office 2021 volume (PerpetualVL2021)'
            '7983bac0-e531-40cf-be00-fd24fe66619c' = 'Office 2024 volume (PerpetualVL2024)'
        }
        $low = $url.ToLower()
        foreach ($k in $map.Keys) { if ($low.Contains($k)) { return [string]$map[$k] } }
        return 'other / unrecognised channel'
    }

    # True when the value is a local drive path (we never probe UNC paths: SMB timeouts can hang for minutes).
    hidden [bool] IsLocalPath([string]$p) {
        if ([string]::IsNullOrEmpty($p)) { return $false }
        return [bool]($p -match '^[A-Za-z]:\\')
    }

    [void] Run() {
        $s = $this.State
        $s.Refresh()
        $svcText = 'not registered'
        if ($s.SvcExists) { $svcText = $s.SvcState + ' / start: ' + $s.SvcStart }
        $this.Fact('Probe warnings', $s.Errors.ToArray())
        $this.Fact('Any Office trace found', $s.HasOffice())
        $this.Fact('Office apps on disk', ($s.Apps.Keys | ForEach-Object { [string]$_ + ' ' + [string]$s.Apps[$_].Version }))
        $this.Fact('Click-to-Run registry key present', $s.C2RPresent)
        $this.Fact('Click-to-Run products registered', $s.C2RProducts)
        $this.Fact('Click-to-Run version', $s.C2RVersion)
        $this.Fact('Click-to-Run platform', $s.C2RPlatform)
        $this.Fact('Click-to-Run language', $s.C2RCulture)
        $this.Fact('Update channel', $this.ChannelName($s.C2RChannelUrl))
        $this.Fact('Last Click-to-Run operation', ($s.LastScenario + ' -> ' + $s.LastScenarioResult))
        $this.Fact('Click-to-Run scenario keys', $s.ScenarioKeys)
        $this.Fact('OfficeClickToRun.exe present', $s.ClientExeExists)
        $this.Fact('Click-to-Run service', $svcText)
        $this.Fact('Office scheduled tasks', $s.Tasks.ToArray())
        $this.Fact('Store / Desktop Bridge Office packages', $s.AppX.ToArray())
        $this.Fact('Old Office registry roots (2010/2013)', $s.OldVersions)
        $this.Fact('Office folders present', $s.Folders.ToArray())

        $arpRows = [System.Collections.Generic.List[string]]::new()
        foreach ($a in $s.Arp) {
            $flags = ''
            if ($a.IsC2R) { $flags = $flags + ' [Click-to-Run]' }
            if ($a.IsC2R -and $a.ExeKnown -and -not $a.ExeExists) { $flags = $flags + ' [UNINSTALLER FILE MISSING]' }
            $arpRows.Add([string]$a.Name + ' ' + [string]$a.Version + $flags)
        }
        $this.Fact('Programs-and-Features entries', $arpRows.ToArray())
        $msiRows = [System.Collections.Generic.List[string]]::new()
        $orphans = $s.OrphanMsi()
        foreach ($m in $s.Msi) {
            $flag = ''
            if ((-not $m.HasInstallProps) -or ($m.LocalPackage -and -not $m.LocalPackageExists)) { $flag = ' [ORPHANED: cached package missing]' }
            $msiRows.Add([string]$m.Name + ' ' + [string]$m.Guid + $flag)
        }
        $this.Fact('Windows Installer Office registrations', $msiRows.ToArray())

        if (-not $s.HasOffice()) {
            $this.Pass('OFFICE.CLEAN', 'No Office traces found (clean slate)')
            return
        }
        $this.Note('OFFICE.PRESENT', [Severity]::Info, ('Office traces: ' + [string]$s.Apps.Count + ' app file(s), ' + [string]$s.Arp.Count + ' uninstall entr(ies), ' + [string]$s.Msi.Count + ' Windows Installer registration(s), ' + [string]$s.Folders.Count + ' folder(s)'), '', '')

        foreach ($b in $s.BrokenUninstalls()) {
            $this.Note('OFFICE.ARP.BROKEN', [Severity]::Fail, ('Uninstall entry points to a missing file: ' + [string]$b.Name), 'The entry calls OfficeClickToRun.exe, which is gone, so Settings / Control Panel "Uninstall" appears to do nothing.', 'Run -Mode Clean: it removes the registration with Microsoft''s own cleanup instead of the broken uninstaller.')
        }
        if ($s.HasC2RArp() -and -not $s.ClientExeExists) {
            $this.Note('OFFICE.C2R.CLIENT.MISSING', [Severity]::Fail, 'OfficeClickToRun.exe is missing but Click-to-Run Office is still registered', 'Repair, update and uninstall all go through that file. This is the typical cause of an uninstall that does nothing.', 'Run -Mode Clean.')
        }
        if (($s.HasC2RArp() -or $s.C2RProducts.Count -gt 0) -and -not $s.SvcExists) {
            $this.Note('OFFICE.C2R.SVC.MISSING', [Severity]::Fail, 'Click-to-Run Office is registered but its service is not', 'Without ClickToRunSvc nothing can modify or remove the installation.', 'Run -Mode Clean.')
        }
        if ($orphans.Count -gt 0) {
            $this.Note('OFFICE.MSI.ORPHAN', [Severity]::Warn, ([string]$orphans.Count + ' orphaned Windows Installer Office registration(s)'), 'The registration exists but its cached .msi is gone; Windows Installer cannot repair or remove it, and a new install can trip over it.', 'Run -Mode Clean (uses Microsoft''s Support and Recovery Assistant scrubber for these).')
        }
        if ($s.HasMsiOffice() -and ($s.C2RProducts.Count -gt 0 -or $s.HasC2RArp())) {
            $this.Note('OFFICE.MIXED', [Severity]::Warn, 'Both Windows Installer (MSI) and Click-to-Run Office registrations exist', 'Click-to-Run setup refuses or misbehaves when an MSI-based Office is still present.', 'Run -Mode Clean, then install.')
        }
        if ($s.LastScenarioResult -and ($s.LastScenarioResult -notmatch '(?i)^(success|succeeded|ok)$')) {
            $this.Note('OFFICE.C2R.LASTFAIL', [Severity]::Warn, ('The last Click-to-Run operation did not succeed: ' + $s.LastScenario + ' / ' + $s.LastScenarioResult), 'Recorded by the Click-to-Run client itself.', 'Run -Mode Clean before trying again.')
        }
        if ($s.AppX.Count -gt 0) {
            $hasDesktop = $false
            foreach ($p in $s.AppX) { if ($p -match '^Microsoft\.Office\.Desktop') { $hasDesktop = $true } }
            if ($hasDesktop) {
                $this.Note('OFFICE.APPX', [Severity]::Warn, 'A Microsoft Store (Desktop Bridge) Office is installed', 'It can conflict with a Click-to-Run install.', 'Run -Mode Clean (removes the package for all users when run as administrator).')
            }
        }
        if ($s.OldVersions.Count -gt 0) {
            $this.Note('OFFICE.OLDVER', [Severity]::Info, 'Registry roots of Office 2010/2013 exist', 'Normally harmless leftovers.', '')
        }
        if ($s.C2RUpdateUrl -and $this.IsLocalPath($s.C2RUpdateUrl) -and -not [System.IO.Directory]::Exists($s.C2RUpdateUrl)) {
            $this.Note('OFFICE.UPDATEURL', [Severity]::Warn, 'The Click-to-Run update source is a local folder that no longer exists', 'Updates and repairs would look for their files there and fail.', 'The Verify step can clear it after a fresh install (-Mode Verify).')
        }

        # Office update policy (read-only)
        $pol = 'SOFTWARE\Policies\Microsoft\Office\16.0\Common\OfficeUpdate'
        $upath = [RegUtil]::GetString('HKLM', '64', $pol, 'UpdatePath')
        $ubranch = [RegUtil]::GetString('HKLM', '64', $pol, 'UpdateBranch')
        $uauto = [RegUtil]::GetInt('HKLM', '64', $pol, 'EnableAutomaticUpdates', -1)
        $this.Fact('Policy: update path set', ($upath.Length -gt 0))
        $this.Fact('Policy: update branch', $ubranch)
        $this.Fact('Policy: automatic updates (-1 = not set)', $uauto)
        if ($upath.Length -gt 0) {
            $isUnc = $upath.StartsWith('\\')
            if ($this.IsLocalPath($upath) -and -not [System.IO.Directory]::Exists($upath)) {
                $this.Note('OFFICE.POLICY.UPDATEPATH', [Severity]::Warn, 'An Office update-path policy points to a folder that does not exist', 'Setup and updates may try that source first.', 'Remove or fix the policy value.')
            }
            elseif ($isUnc) {
                $this.Note('OFFICE.POLICY.UPDATEPATH', [Severity]::Info, 'An Office update-path policy points to a network share (not probed)', 'Setup and updates will try that share.', '')
            }
        }
    }
}
