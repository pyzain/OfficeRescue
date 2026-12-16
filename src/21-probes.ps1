class NativeProbe {
    static [object] $Api = $null
    static [bool] $Tried = $false
    static [string] $LastError = ''

    # One small C# helper (kernel32, advapi32, rstrtmgr, user32). Compiled on first use, only on Windows.
    # The source must stay C# 5 (what Add-Type in Windows PowerShell 5.1 understands).
    static [object] Load() {
        if ([NativeProbe]::Tried) { return [NativeProbe]::Api }
        [NativeProbe]::Tried = $true
        try {
            $existing = 'OfficeRescueNative.Probe' -as [type]
            if ($null -ne $existing) {
                [NativeProbe]::Api = $existing
                return $existing
            }
            $src = @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;

namespace OfficeRescueNative
{
    public static class Probe
    {
        [StructLayout(LayoutKind.Sequential)]
        private struct RM_UNIQUE_PROCESS
        {
            public int dwProcessId;
            public System.Runtime.InteropServices.ComTypes.FILETIME ProcessStartTime;
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct RM_PROCESS_INFO
        {
            public RM_UNIQUE_PROCESS Process;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 256)]
            public string strAppName;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 64)]
            public string strServiceShortName;
            public int ApplicationType;
            public uint AppStatus;
            public uint TSSessionId;
            [MarshalAs(UnmanagedType.Bool)]
            public bool bRestartable;
        }

        [DllImport("rstrtmgr.dll", CharSet = CharSet.Unicode)]
        private static extern int RmStartSession(out uint pSessionHandle, int dwSessionFlags, StringBuilder strSessionKey);

        [DllImport("rstrtmgr.dll")]
        private static extern int RmEndSession(uint pSessionHandle);

        [DllImport("rstrtmgr.dll", CharSet = CharSet.Unicode)]
        private static extern int RmRegisterResources(uint pSessionHandle, uint nFiles, string[] rgsFilenames, uint nApplications, RM_UNIQUE_PROCESS[] rgApplications, uint nServices, string[] rgsServiceNames);

        [DllImport("rstrtmgr.dll")]
        private static extern int RmGetList(uint dwSessionHandle, out uint pnProcInfoNeeded, ref uint pnProcInfo, [In, Out] RM_PROCESS_INFO[] rgAffectedApps, ref uint lpdwRebootReasons);

        [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
        private static extern IntPtr OpenSCManager(string machineName, string databaseName, uint access);

        [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
        private static extern IntPtr OpenService(IntPtr hSCManager, string serviceName, uint access);

        [DllImport("advapi32.dll", SetLastError = true)]
        private static extern bool CloseServiceHandle(IntPtr hSCObject);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern IntPtr OpenProcess(uint access, bool inherit, int pid);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool CloseHandle(IntPtr handle);

        [DllImport("kernel32.dll")]
        private static extern IntPtr GetConsoleWindow();

        [DllImport("user32.dll")]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        // One line per process that holds at least one of the files open: pid|name|service|type|restartable
        public static string[] Holders(string[] files)
        {
            List<string> result = new List<string>();
            uint handle = 0;
            StringBuilder key = new StringBuilder(64);
            int res = RmStartSession(out handle, 0, key);
            if (res != 0) { throw new InvalidOperationException("RmStartSession failed: " + res.ToString()); }
            try
            {
                res = RmRegisterResources(handle, (uint)files.Length, files, 0, null, 0, null);
                if (res != 0) { throw new InvalidOperationException("RmRegisterResources failed: " + res.ToString()); }
                uint needed = 0;
                uint count = 0;
                uint reasons = 0;
                res = RmGetList(handle, out needed, ref count, null, ref reasons);
                if (res == 234 && needed > 0)
                {
                    RM_PROCESS_INFO[] info = new RM_PROCESS_INFO[needed];
                    count = needed;
                    res = RmGetList(handle, out needed, ref count, info, ref reasons);
                    if (res != 0) { throw new InvalidOperationException("RmGetList failed: " + res.ToString()); }
                    for (int i = 0; i < count; i++)
                    {
                        string line = info[i].Process.dwProcessId.ToString() + "|" + info[i].strAppName + "|" + info[i].strServiceShortName + "|" + info[i].ApplicationType.ToString() + "|" + (info[i].bRestartable ? "1" : "0");
                        result.Add(line);
                    }
                }
                else if (res != 0) { throw new InvalidOperationException("RmGetList (size) failed: " + res.ToString()); }
            }
            finally { RmEndSession(handle); }
            return result.ToArray();
        }

        // 0 = a handle with the right to stop the service could be opened, otherwise the Win32 error
        // (5 = access denied even for an administrator, 1060 = no such service).
        public static int ServiceStopAccess(string name)
        {
            IntPtr scm = OpenSCManager(null, null, 0x0001);
            if (scm == IntPtr.Zero) { return Marshal.GetLastWin32Error(); }
            try
            {
                IntPtr svc = OpenService(scm, name, 0x0020 | 0x0004);
                if (svc == IntPtr.Zero) { return Marshal.GetLastWin32Error(); }
                CloseServiceHandle(svc);
                return 0;
            }
            finally { CloseServiceHandle(scm); }
        }

        // 0 = the process could be opened with the right to end it, otherwise the Win32 error.
        public static int ProcessTerminateAccess(int pid)
        {
            IntPtr h = OpenProcess(0x0001, false, pid);
            if (h == IntPtr.Zero) { return Marshal.GetLastWin32Error(); }
            CloseHandle(h);
            return 0;
        }

        public static bool ConsoleVisible(bool show)
        {
            IntPtr w = GetConsoleWindow();
            if (w == IntPtr.Zero) { return false; }
            ShowWindow(w, show ? 9 : 0);
            return true;
        }
    }
}
'@
            $types = @(Add-Type -TypeDefinition $src -Language CSharp -PassThru -ErrorAction Stop)
            foreach ($t in $types) {
                if ($t.Name -eq 'Probe') { [NativeProbe]::Api = $t }
            }
        }
        catch { [NativeProbe]::LastError = $_.Exception.Message }
        return [NativeProbe]::Api
    }

    static [string[]] Holders([string[]]$files) {
        $out = [string[]]@()
        if ($files.Length -eq 0) { return $out }
        $native = [NativeProbe]::Load()
        if ($null -eq $native) { return $out }
        try { $out = [string[]]$native::Holders($files) }
        catch { [NativeProbe]::LastError = $_.Exception.Message }
        return $out
    }

    # -1 when the probe is unavailable.
    static [int] ServiceStopAccess([string]$name) {
        $native = [NativeProbe]::Load()
        if ($null -eq $native) { return -1 }
        try { return [int]$native::ServiceStopAccess($name) }
        catch { [NativeProbe]::LastError = $_.Exception.Message }
        return -1
    }

    static [int] ProcessTerminateAccess([int]$processId) {
        $native = [NativeProbe]::Load()
        if ($null -eq $native) { return -1 }
        try { return [int]$native::ProcessTerminateAccess($processId) }
        catch { [NativeProbe]::LastError = $_.Exception.Message }
        return -1
    }

    static [bool] ShowConsole([bool]$show) {
        $native = [NativeProbe]::Load()
        if ($null -eq $native) { return $false }
        try { return [bool]$native::ConsoleVisible($show) }
        catch { [NativeProbe]::LastError = $_.Exception.Message }
        return $false
    }
}

class LockHolder {
    [int] $ProcessId = 0
    [string] $App = ''
    [string] $Service = ''
    [string] $Path = ''
    [bool] $Restartable = $false
    [int] $Files = 0

    [string] Label() {
        $n = $this.App
        if ([string]::IsNullOrEmpty($n)) { $n = 'process ' + [string]$this.ProcessId }
        if ($this.Service) { $n = $n + ' (service ' + $this.Service + ')' }
        return $n
    }
}

# Asks the Windows Restart Manager which programs hold files open. This is the real answer to
# "(32) = a sharing violation": it names the program that is in the way.
class LockFinder {
    static [LockHolder[]] Find([string[]]$roots, [int]$maxFiles) {
        $list = [System.Collections.Generic.List[LockHolder]]::new()
        $files = [System.Collections.Generic.List[string]]::new()
        foreach ($f in [FsUtil]::Newest($roots, $maxFiles, 30000, 4)) { $files.Add($f) }
        $byPid = @{}
        $me = [System.Diagnostics.Process]::GetCurrentProcess().Id
        for ($i = 0; $i -lt $files.Count; $i += 100) {
            $n = [Math]::Min(100, $files.Count - $i)
            $batch = [string[]]$files.GetRange($i, $n).ToArray()
            foreach ($line in [NativeProbe]::Holders($batch)) {
                $p = $line.Split('|')
                if ($p.Length -lt 5) { continue }
                $id = 0
                if (-not [int]::TryParse($p[0], [ref]$id)) { continue }
                if ($id -eq $me) { continue }
                if ($byPid.ContainsKey($id)) { $byPid[$id].Files += $n; continue }
                $h = [LockHolder]::new()
                $h.ProcessId = $id
                $h.App = $p[1]
                $h.Service = $p[2]
                $h.Restartable = ($p[4] -eq '1')
                $h.Files = $n
                try {
                    $proc = Get-Process -Id $id -ErrorAction Stop
                    if ([string]::IsNullOrEmpty($h.App)) { $h.App = [string]$proc.ProcessName }
                    try { $h.Path = [string]$proc.Path } catch { }
                }
                catch { }
                $byPid[$id] = $h
                $list.Add($h)
            }
        }
        return $list.ToArray()
    }
}

class SecuritySig {
    [string] $Name
    [string] $Match
    [string] $Proc
    [string] $Svc
    [bool] $Unwanted = $false
    [bool] $Microsoft = $false
    [string] $Note = ''

    SecuritySig([string]$name, [string]$match, [string]$proc, [string]$svc, [bool]$unwanted, [string]$note) {
        $this.Name = $name
        $this.Match = $match
        $this.Proc = $proc
        $this.Svc = $svc
        $this.Unwanted = $unwanted
        $this.Note = $note
    }
}

# Process, service and program-name patterns of security software. A pattern that does not match
# changes nothing; the scan also reports unknown security-style services so this list is a head start,
# not a limit.
class SecurityCatalog {
    static [SecuritySig[]] All() {
        $l = [System.Collections.Generic.List[SecuritySig]]::new()
        $l.Add([SecuritySig]::new('Segurazo', 'Segurazo', '^Segurazo', '^Segurazo', $true, 'Reported as a potentially unwanted program (PUP) by Malwarebytes. It protects itself from being stopped, even by an administrator, and held Office files open during a real failed install. Remove it with its own uninstaller (SegurazoUninstaller.exe: tick both boxes), restart, then install.'))
        $l.Add([SecuritySig]::new('Windows Defender', 'Defender|Windows Security', '^(MsMpEng|NisSrv|MpDefenderCoreService)$', '^(WinDefend|WdNisSvc|Sense)$', $false, ''))
        $l[$l.Count - 1].Microsoft = $true
        $l.Add([SecuritySig]::new('Norton / Symantec', 'Norton|Symantec', '^(NortonSecurity|NortonUI|ccSvcHst|NortonLifeLock|nsWscSvc|SepMasterService|smc)$', '^(NortonSecurity|Norton|N360|ccSetMgr|ccEvtMgr|SepMasterService|SmcService)', $false, ''))
        $l.Add([SecuritySig]::new('McAfee', 'McAfee', '^(mcshield|mfemms|mfevtps|McUICnt|mcapexe|McAfee)', '^(McShield|mfefire|mfevtp|mfemms|McAPExe|masvc|macmnsvc|mcpltui)', $false, ''))
        $l.Add([SecuritySig]::new('Kaspersky', 'Kaspersky', '^(avp|avpui|kavtray)$', '^(AVP|klif|KSDE)', $false, ''))
        $l.Add([SecuritySig]::new('Avast / AVG', '^(Avast|AVG)', '^(AvastSvc|AvastUI|avast|AVGSvc|AVGUI|avgnt)', '^(avast|Avast|AVG|avgwd)', $false, ''))
        $l.Add([SecuritySig]::new('Bitdefender', 'Bitdefender', '^(bdagent|vsserv|bdservicehost|bdntwrk)$', '^(vsserv|bdredline|BDAuxSrv|bdservicehost)', $false, ''))
        $l.Add([SecuritySig]::new('ESET', '^ESET', '^(ekrn|egui|eguiProxy)$', '^(ekrn|EsetService)$', $false, ''))
        $l.Add([SecuritySig]::new('Trend Micro', 'Trend Micro', '^(uiSeAgnt|coreServiceShell|PccNTMon|TmPfw|ntrtscan|TMBMSRV)$', '^(Amsp|TmCCSF|TmPfw|ntrtscan|TMBMServer|tmlisten)', $false, ''))
        $l.Add([SecuritySig]::new('Sophos', 'Sophos', '^(SAVService|SophosUI|SophosFS|ALsvc|swi_service|SophosHealth)', '^(Sophos|SAVService|SAVAdminService|swi_)', $false, ''))
        $l.Add([SecuritySig]::new('Malwarebytes', 'Malwarebytes', '^(mbam|MBAMService|mbamtray)$', '^(MBAMService)$', $false, ''))
        $l.Add([SecuritySig]::new('Webroot', 'Webroot', '^WRSA$', '^WRSVC$', $false, ''))
        $l.Add([SecuritySig]::new('Comodo', 'Comodo', '^(cmdagent|cis|cavwp)$', '^(CmdAgent|cmdvirth)$', $false, ''))
        $l.Add([SecuritySig]::new('Avira', 'Avira', '^(avguard|avgnt|Avira\.ServiceHost|avshadow)', '^(AntiVirService|Avira)', $false, ''))
        $l.Add([SecuritySig]::new('Panda', 'Panda', '^(PSANHost|PavFnSvr|PavSrv|PSUAMain)', '^(PandaAgent|PAVSRV|PSANHost)', $false, ''))
        $l.Add([SecuritySig]::new('F-Secure', 'F-Secure', '^(fshoster|fsulprothoster|fsgk32|fsav32|fsorsp)', '^(F-Secure|FSMA|fshoster)', $false, ''))
        $l.Add([SecuritySig]::new('G DATA', 'G DATA', '^(AVKService|AVKWCtl|GDScan)', '^(AVKService|AVKProxy)', $false, ''))
        $l.Add([SecuritySig]::new('Dr.Web', 'Dr\.?\s?Web', '^(dwengine|dwservice|spideragent|dwarkdaemon)', '^(DrWebEngine|DrWebService|dwservice)', $false, ''))
        $l.Add([SecuritySig]::new('Emsisoft', 'Emsisoft', '^(a2service|a2guard)', '^(a2AntiMalware|a2start)', $false, ''))
        $l.Add([SecuritySig]::new('Quick Heal / Seqrite', 'Quick Heal|Seqrite', '^(QHActiveDefense|QHWatchdog|QHONLINE)', '^(QHActiveDefense|Quick Update)', $false, ''))
        $l.Add([SecuritySig]::new('CrowdStrike Falcon', 'CrowdStrike', '^CSFalcon', '^CSFalconService$', $false, 'Managed endpoint protection: only the PC owner or IT team can pause it.'))
        $l.Add([SecuritySig]::new('SentinelOne', 'Sentinel Agent', '^Sentinel(Agent|ServiceHost|StaticEngine)', '^SentinelAgent$', $false, 'Managed endpoint protection: only the PC owner or IT team can pause it.'))
        $l.Add([SecuritySig]::new('Carbon Black', 'Carbon Black', '^(RepMgr|CbDefense)$', '^CbDefense$', $false, 'Managed endpoint protection: only the PC owner or IT team can pause it.'))
        $l.Add([SecuritySig]::new('Cortex XDR', 'Cortex XDR', '^(cyserver|cytray|cyveraservice)', '^(cyserver|CyveraService)$', $false, 'Managed endpoint protection: only the PC owner or IT team can pause it.'))
        return $l.ToArray()
    }
}

class SecurityProduct {
    [string] $Name = ''
    [bool] $Registered = $false
    [bool] $Active = $false
    [bool] $Running = $false
    [bool] $SelfProtected = $false
    [bool] $Unwanted = $false
    [bool] $Microsoft = $false
    [bool] $Generic = $false
    [string] $SignaturesNote = ''
    [string[]] $Processes = @()
    [string[]] $Services = @()
    [string] $Note = ''

    [string] Describe() {
        $bits = [System.Collections.Generic.List[string]]::new()
        if ($this.Running) { $bits.Add('running') } else { $bits.Add('not running') }
        if ($this.Registered) { $bits.Add('listed in Windows Security Center') } else { $bits.Add('NOT listed in Windows Security Center') }
        if ($this.SelfProtected) { $bits.Add('cannot be stopped even as administrator') }
        if ($this.Unwanted) { $bits.Add('known as potentially unwanted software') }
        return $this.Name + ' - ' + ($bits.ToArray() -join ', ')
    }
}

class SecurityScan {
    [Ctx] $Ctx

    SecurityScan([Ctx]$ctx) { $this.Ctx = $ctx }

    hidden [string[]] ProgramNames() {
        $names = [System.Collections.Generic.List[string]]::new()
        foreach ($view in @('64', '32')) {
            $base = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall'
            foreach ($sub in [RegUtil]::SubKeyNames('HKLM', $view, $base)) {
                $n = [RegUtil]::GetString('HKLM', $view, ($base + '\' + $sub), 'DisplayName')
                if ($n.Length -gt 0) { $names.Add($n) }
            }
        }
        return $names.ToArray()
    }

    [SecurityProduct[]] Run() {
        $products = [System.Collections.Generic.List[SecurityProduct]]::new()
        $registered = @{}
        foreach ($av in [CimUtil]::Query('AntiVirusProduct', 'root\SecurityCenter2')) {
            $p = [SecurityProduct]::new()
            $p.Name = [string]$av.displayName
            $p.Registered = $true
            $st = [int64]$av.productState
            $p.Active = (($st -band 0xF000) -eq 0x1000)
            if (($st -band 0xF0) -ne 0) { $p.SignaturesNote = 'signatures out of date' }
            $products.Add($p)
            $registered[$p.Name] = $p
        }

        $procNames = [System.Collections.Generic.List[string]]::new()
        $procIds = @{}
        foreach ($q in @(Get-Process -ErrorAction SilentlyContinue)) {
            $procNames.Add([string]$q.ProcessName)
            if (-not $procIds.ContainsKey([string]$q.ProcessName)) { $procIds[[string]$q.ProcessName] = [int]$q.Id }
        }
        $services = [CimUtil]::Query('Win32_Service')
        $programs = $this.ProgramNames()
        $claimedServices = @{}

        foreach ($sig in [SecurityCatalog]::All()) {
            $hitProcs = [System.Collections.Generic.List[string]]::new()
            foreach ($n in $procNames) {
                if (($n -match $sig.Proc) -and -not $hitProcs.Contains($n)) { $hitProcs.Add($n) }
            }
            $hitSvcs = [System.Collections.Generic.List[string]]::new()
            $svcRunning = $false
            foreach ($s in $services) {
                if (([string]$s.Name -match $sig.Svc) -or ([string]$s.DisplayName -match $sig.Match)) {
                    if (-not $hitSvcs.Contains([string]$s.Name)) { $hitSvcs.Add([string]$s.Name) }
                    $claimedServices[[string]$s.Name] = $true
                    if ([string]$s.State -eq 'Running') { $svcRunning = $true }
                }
            }
            $installed = $false
            foreach ($pn in $programs) { if ($pn -match $sig.Match) { $installed = $true; break } }
            $reg = $null
            foreach ($k in $registered.Keys) { if ($k -match $sig.Match) { $reg = $registered[$k]; break } }

            if ($hitProcs.Count -eq 0 -and $hitSvcs.Count -eq 0 -and -not $installed -and $null -eq $reg) { continue }

            $p = $reg
            if ($null -eq $p) {
                $p = [SecurityProduct]::new()
                $p.Name = $sig.Name
                $products.Add($p)
            }
            $p.Unwanted = $sig.Unwanted
            $p.Microsoft = $sig.Microsoft
            $p.Note = $sig.Note
            $p.Processes = $hitProcs.ToArray()
            $p.Services = $hitSvcs.ToArray()
            $p.Running = ($hitProcs.Count -gt 0 -or $svcRunning)
            if (-not $p.Registered) { $p.Active = $p.Running }
        }

        $generic = '(?i)anti-?virus|anti-?malware|endpoint (security|protection)|internet security|total security|real-?time protection'
        foreach ($s in $services) {
            $n = [string]$s.Name
            if ($claimedServices.ContainsKey($n)) { continue }
            $disp = [string]$s.DisplayName
            $path = [string]$s.PathName
            if ($disp -notmatch $generic) { continue }
            if ($path -match '(?i)\\Windows\\|\\Windows Defender\\|\\Microsoft ') { continue }
            $p = [SecurityProduct]::new()
            $p.Name = $disp
            $p.Generic = $true
            $p.Services = [string[]]@($n)
            $p.Running = ([string]$s.State -eq 'Running')
            $p.Active = $p.Running
            $p.Note = 'Not in the built-in list; found because its service name looks like security software.'
            $products.Add($p)
        }

        foreach ($p in $products) {
            if ($p.Microsoft -or -not $p.Running) { continue }
            foreach ($svc in $p.Services) {
                if ([NativeProbe]::ServiceStopAccess($svc) -eq 5) { $p.SelfProtected = $true }
            }
            if (-not $p.SelfProtected) {
                foreach ($pn in $p.Processes) {
                    if ($procIds.ContainsKey($pn) -and [NativeProbe]::ProcessTerminateAccess([int]$procIds[$pn]) -eq 5) { $p.SelfProtected = $true }
                }
            }
        }
        return $products.ToArray()
    }
}

# What Windows logged since this run started. Disk, file system and hardware events that appear WHILE
# the install runs are far stronger evidence than the 30-day history.
# Which disk a disk event is about. A USB stick or a memory card pulled out without "Eject" fills the System
# log with the same events as a failing drive, so they only count against the drive Windows is on.
class DiskEvents {
    static [int] $SystemCache = -2

    # The disk number an event names: "\Device\Harddisk1\DR1" in its data (any language) or "Disk 1" in its
    # English text. -1 when it names none.
    static [int] DiskOf([string[]]$data, [string]$message) {
        foreach ($d in $data) {
            $m = [regex]::Match([string]$d, '(?i)\\Device\\Harddisk(\d+)\\')
            if ($m.Success) { return [int]$m.Groups[1].Value }
        }
        $m2 = [regex]::Match([string]$message, '(?i)\\Device\\Harddisk(\d+)\\')
        if ($m2.Success) { return [int]$m2.Groups[1].Value }
        $m3 = [regex]::Match([string]$message, '(?i)\bDisk (\d+)\b')
        if ($m3.Success) { return [int]$m3.Groups[1].Value }
        return -1
    }

    # The text of every data field of an event record.
    static [string[]] DataOf([object]$record) {
        $out = [System.Collections.Generic.List[string]]::new()
        try { foreach ($p in $record.Properties) { $out.Add([string]$p.Value) } } catch { }
        return $out.ToArray()
    }

    # Number of the disk that holds a drive letter, -1 when it cannot be told.
    static [int] DiskOfDrive([string]$letter) {
        $l = ([string]$letter).Trim().TrimEnd([char]':', [char]'\')
        if ($l.Length -ne 1) { return -1 }
        $part = [CimUtil]::First('MSFT_Partition', 'root\Microsoft\Windows\Storage', ("DriveLetter='" + $l + "'"))
        if ($null -eq $part) { return -1 }
        return [int]$part.DiskNumber
    }

    static [int] SystemDisk() {
        if ([DiskEvents]::SystemCache -lt -1) {
            [DiskEvents]::SystemCache = [DiskEvents]::DiskOfDrive([EnvUtil]::Get('SystemDrive'))
        }
        return [DiskEvents]::SystemCache
    }

    # An event counts when it is about the system disk, or when either side is unknown (better a warning too many).
    static [bool] Counts([int]$disk, [int]$systemDisk) {
        if ($disk -lt 0 -or $systemDisk -lt 0) { return $true }
        return ($disk -eq $systemDisk)
    }
}

class WatchEvent {
    [string] $Kind = ''
    [int] $EventId = 0
    [string] $Provider = ''
    [int] $Disk = -1
    [datetime] $Time = [datetime]::MinValue
    [string] $Text = ''

    [string] Line() { return $this.Time.ToString('HH:mm:ss') + '  ' + $this.Provider + ' ' + [string]$this.EventId + ': ' + $this.Text }
}

class RunWatch {
    [datetime] $Since
    [Ctx] $Ctx

    RunWatch([Ctx]$ctx) {
        $this.Ctx = $ctx
        $this.Since = [datetime]::Now
    }

    static [string] KindOf([string]$provider, [int]$id) {
        if ($provider -eq 'disk' -and (@(7, 11, 15, 51, 52, 153) -contains $id)) { return 'Disk' }
        if ($provider -eq 'Ntfs' -and (@(55, 98, 130, 137, 140, 141) -contains $id)) { return 'FileSystem' }
        if ($provider -eq 'volmgr') { return 'Disk' }
        if ($provider -match '(?i)^(storahci|stornvme|iaStor.*|nvme|storport|stornvme)$' -and $id -eq 129) { return 'Disk' }
        if ($provider -eq 'Microsoft-Windows-WHEA-Logger') { return 'Hardware' }
        if ($provider -eq 'Microsoft-Windows-Kernel-Power' -and $id -eq 41) { return 'PowerLoss' }
        if ($provider -eq 'Service Control Manager' -and (@(7031, 7034) -contains $id)) { return 'Service' }
        return ''
    }

    [WatchEvent[]] Events() {
        $out = [System.Collections.Generic.List[WatchEvent]]::new()
        try {
            $rows = @(Get-WinEvent -FilterHashtable @{ LogName = 'System'; StartTime = $this.Since } -MaxEvents 400 -ErrorAction SilentlyContinue)
            foreach ($e in $rows) {
                $kind = [RunWatch]::KindOf([string]$e.ProviderName, [int]$e.Id)
                if ($kind.Length -eq 0) { continue }
                if ($kind -eq 'Service' -and ([string]$e.Message -notmatch '(?i)click-?to-?run|office')) { continue }
                $w = [WatchEvent]::new()
                $w.Kind = $kind
                $w.EventId = [int]$e.Id
                $w.Provider = [string]$e.ProviderName
                if ($kind -eq 'Disk') { $w.Disk = [DiskEvents]::DiskOf([DiskEvents]::DataOf($e), [string]$e.Message) }
                $w.Time = [datetime]$e.TimeCreated
                $first = ([string]$e.Message -split "`r?`n")[0]
                $w.Text = [Fmt]::Trunc($first, 160)
                $out.Add($w)
            }
        }
        catch { $this.Ctx.Log.Warn('RunWatch: ' + $_.Exception.Message) }
        try {
            $apps = @(Get-WinEvent -FilterHashtable @{ LogName = 'Application'; ProviderName = 'Application Error'; Id = 1000; StartTime = $this.Since } -MaxEvents 50 -ErrorAction SilentlyContinue)
            foreach ($e in $apps) {
                if ([string]$e.Message -notmatch '(?i)setup\.exe|officeclicktorun|integratedoffice|msiexec') { continue }
                $w = [WatchEvent]::new()
                $w.Kind = 'Crash'
                $w.EventId = 1000
                $w.Provider = 'Application Error'
                $w.Time = [datetime]$e.TimeCreated
                $first = ([string]$e.Message -split "`r?`n")[0]
                $w.Text = [Fmt]::Trunc($first, 160)
                $out.Add($w)
            }
        }
        catch { }
        return $out.ToArray()
    }
}

class SetupIssue {
    [string] $Code = ''
    [string] $Text = ''
    [string] $Line = ''
}

# Finds the Click-to-Run / ODT log of this run and turns its error lines into plain explanations.
# The real file lives in %TEMP% (or %WINDIR%\Temp), named <COMPUTERNAME>-<date>-<time>.log, not in the
# folder given in the XML, so every candidate folder is searched.
class SetupLog {
    static [string[]] Dirs([string]$extra) {
        $l = [System.Collections.Generic.List[string]]::new()
        if ($extra) { $l.Add($extra) }
        $t = [EnvUtil]::Get('TEMP')
        if ($t) { $l.Add($t) }
        $w = [EnvUtil]::Get('SystemRoot')
        if ($w) { $l.Add([EnvUtil]::Join($w, 'Temp')) }
        return $l.ToArray()
    }

    static [bool] LooksLikeSetupLog([string]$name) {
        return [bool]($name -match '(?i)-\d{8}-\d{4,6}\.log$|OfficeClickToRun|ClickToRun|SaRA|OfficeScrub|^setup')
    }

    static [string] Newest([string[]]$dirs, [datetime]$since, [string]$own) {
        $best = ''
        $bestTicks = [long]0
        $cut = $since.ToUniversalTime()
        foreach ($d in $dirs) {
            if ([string]::IsNullOrEmpty($d) -or -not [System.IO.Directory]::Exists($d)) { continue }
            $n = 0
            try {
                foreach ($f in [System.IO.Directory]::EnumerateFiles($d, '*.log')) {
                    $n++
                    if ($n -gt 4000) { break }
                    try {
                        $fi = [System.IO.FileInfo]::new($f)
                        if ($fi.LastWriteTimeUtc -lt $cut) { continue }
                        if ($d -ne $own -and -not [SetupLog]::LooksLikeSetupLog($fi.Name)) { continue }
                        $tk = $fi.LastWriteTimeUtc.Ticks
                        if ($tk -gt $bestTicks) { $bestTicks = $tk; $best = $f }
                    }
                    catch { }
                }
            }
            catch { }
        }
        return $best
    }

    # Distinct error codes with a plain-language explanation, newest last.
    static [SetupIssue[]] Issues([string]$path, [int]$maxIssues) {
        $out = [System.Collections.Generic.List[SetupIssue]]::new()
        if ([string]::IsNullOrEmpty($path)) { return $out.ToArray() }
        $seen = @{}
        foreach ($line in [FsUtil]::Tail($path, 800, 600000)) {
            if ($line -notmatch '(?i)unexpected|\berror\b|exception|\bfailed\b|failure|0x8[0-9a-f]{7}|\b[1-9]\d{4}-\d{1,4}\b') { continue }
            $codes = [System.Collections.Generic.List[string]]::new()
            foreach ($m in [regex]::Matches($line, '\b[1-9]\d{4}-\d{1,4}\s*\(\d{1,10}\)|0x[0-9A-Fa-f]{8}|\b[1-9]\d{4}-\d{1,4}\b')) { $codes.Add($m.Value) }
            foreach ($code in $codes) {
                if ($seen.ContainsKey($code)) { continue }
                $text = [Hresult]::Describe($code)
                if ([string]::IsNullOrEmpty($text) -or $text -match 'not in the local table') { continue }
                $seen[$code] = $true
                $i = [SetupIssue]::new()
                $i.Code = $code
                $i.Text = $text
                $i.Line = [Fmt]::Trunc($line.Trim(), 220)
                $out.Add($i)
            }
        }
        $keep = $out.ToArray()
        if ($keep.Length -gt $maxIssues) { $keep = $keep[($keep.Length - $maxIssues)..($keep.Length - 1)] }
        return $keep
    }

    # The last few raw error-looking lines, for the report.
    static [string[]] ErrorLines([string]$path, [int]$count) {
        $res = [System.Collections.Generic.List[string]]::new()
        if ([string]::IsNullOrEmpty($path)) { return $res.ToArray() }
        foreach ($line in [FsUtil]::Tail($path, 800, 600000)) {
            if ($line -match '(?i)unexpected|\berror\b|exception|\bfailed\b|failure') { $res.Add([Fmt]::Trunc($line.Trim(), 240)) }
        }
        $a = $res.ToArray()
        if ($a.Length -gt $count) { $a = $a[($a.Length - $count)..($a.Length - 1)] }
        return $a
    }
}

class DiskSpeed {
    # Writes up to $mb megabytes through the cache and returns MB/s, or -1 when it cannot be measured.
    static [double] Measure([string]$dir, [int]$mb) {
        $speed = [double]-1
        if (-not [System.IO.Directory]::Exists($dir)) { return $speed }
        $path = [System.IO.Path]::Combine($dir, 'speedtest-' + [Guid]::NewGuid().ToString('N') + '.tmp')
        $fs = $null
        try {
            $buf = New-Object byte[] 1048576
            $fs = [System.IO.FileStream]::new($path, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None, 1048576, [System.IO.FileOptions]::WriteThrough)
            $sw = [System.Diagnostics.Stopwatch]::StartNew()
            $written = 0
            while ($written -lt $mb -and $sw.Elapsed.TotalSeconds -lt 8) {
                $fs.Write($buf, 0, $buf.Length)
                $written++
            }
            $fs.Flush($true)
            $sw.Stop()
            if ($sw.Elapsed.TotalSeconds -gt 0 -and $written -gt 0) { $speed = [Math]::Round($written / $sw.Elapsed.TotalSeconds, 1) }
        }
        catch { $speed = [double]-1 }
        finally {
            if ($null -ne $fs) { $fs.Dispose() }
            try { [System.IO.File]::Delete($path) } catch { }
        }
        return $speed
    }
}
