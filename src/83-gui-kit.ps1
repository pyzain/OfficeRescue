# Small helpers for the window. Nothing in here names a WPF type directly (Windows PowerShell 5.1 cannot
# parse a script whose classes mention a type that is not loaded yet), so WPF objects travel as [object]
# and types are looked up by name at run time.
class WpfKit {
    static [hashtable] $BrushCache = @{}
    static [bool] $Loaded = $false
    static [string] $LoadError = ''

    static [bool] Load() {
        if ([WpfKit]::Loaded) { return $true }
        try {
            Add-Type -AssemblyName PresentationFramework -ErrorAction Stop
            Add-Type -AssemblyName PresentationCore -ErrorAction Stop
            Add-Type -AssemblyName WindowsBase -ErrorAction Stop
            Add-Type -AssemblyName System.Xaml -ErrorAction Stop
            [WpfKit]::Loaded = $true
            return $true
        }
        catch {
            [WpfKit]::LoadError = $_.Exception.Message
            return $false
        }
        return $false   # not reached; keeps every code path returning
    }

    static [bool] IsSta() {
        return ([System.Threading.Thread]::CurrentThread.GetApartmentState() -eq [System.Threading.ApartmentState]::STA)
    }

    static [object] TypeOf([string]$name) { return ($name -as [type]) }

    # A frozen brush from "#RRGGBB" (cached).
    static [object] Brush([string]$hex) {
        if ([WpfKit]::BrushCache.ContainsKey($hex)) { return [WpfKit]::BrushCache[$hex] }
        $conv = New-Object System.Windows.Media.BrushConverter
        $b = $conv.ConvertFromString($hex)
        try { $b.Freeze() } catch { }
        [WpfKit]::BrushCache[$hex] = $b
        return $b
    }

    static [object] Parse([string]$xaml) {
        $t = [WpfKit]::TypeOf('System.Windows.Markup.XamlReader')
        return $t::Parse($xaml)
    }

    static [object] ImageFromPng([byte[]]$png) {
        $bi = New-Object System.Windows.Media.Imaging.BitmapImage
        $ms = [System.IO.MemoryStream]::new($png)
        $bi.BeginInit()
        $bi.CacheOption = 'OnLoad'
        $bi.StreamSource = $ms
        $bi.EndInit()
        $bi.Freeze()
        return $bi
    }

    static [object] PointsFrom([string]$text) {
        $t = [WpfKit]::TypeOf('System.Windows.Media.PointCollection')
        return $t::Parse($text)
    }

    static [string] Tone([string]$tone, [string]$part) {
        # part: ink (text and line), bg (banner background)
        $ink = '#3E6A99'
        $bg = '#E8F1FA'
        switch ($tone) {
            'good' { $ink = '#1E8E4E'; $bg = '#E6F4EA' }
            'warn' { $ink = '#B26A00'; $bg = '#FFF4DB' }
            'bad' { $ink = '#C73E31'; $bg = '#FDECEA' }
            'idle' { $ink = '#5B6B7B'; $bg = '#EEF2F6' }
        }
        if ($part -eq 'bg') { return $bg }
        return $ink
    }
}

# The moving trace beside the status word. Pure arithmetic, so it can be tested without a window:
# the taller and faster the beat, the more the engine is really doing; a flat line means nothing is happening.
class Heartbeat {
    static [double] Gauss([double]$u, [double]$center, [double]$sigma, [double]$height) {
        $d = ($u - $center) / $sigma
        return ($height * [Math]::Exp(-0.5 * $d * $d))
    }

    # One beat, u from 0 to 1: P wave, Q, R (the spike), S, T wave.
    static [double] Signal([double]$u) {
        $x = $u - [Math]::Floor($u)
        $v = 0.0
        $v = $v + [Heartbeat]::Gauss($x, 0.18, 0.030, 0.14)
        $v = $v + [Heartbeat]::Gauss($x, 0.385, 0.010, -0.16)
        $v = $v + [Heartbeat]::Gauss($x, 0.42, 0.012, 1.0)
        $v = $v + [Heartbeat]::Gauss($x, 0.465, 0.013, -0.30)
        $v = $v + [Heartbeat]::Gauss($x, 0.70, 0.045, 0.26)
        return $v
    }

    # "x,y x,y ..." for a Polyline. Two beats fit across the width; phase moves the trace to the left.
    static [string] Points([double]$phase, [double]$amplitude, [double]$width, [double]$height, [int]$samples) {
        if ($samples -lt 2) { $samples = 2 }
        $inv = [System.Globalization.CultureInfo]::InvariantCulture
        $mid = $height * 0.62
        $scale = $height * 0.5
        $sb = [System.Text.StringBuilder]::new()
        for ($i = 0; $i -le $samples; $i++) {
            $f = $i / [double]$samples
            $x = $f * $width
            $y = $mid - ($amplitude * [Heartbeat]::Signal(($f * 2.0) + $phase) * $scale)
            if ($i -gt 0) { [void]$sb.Append(' ') }
            [void]$sb.Append($x.ToString('0.0', $inv))
            [void]$sb.Append(',')
            [void]$sb.Append($y.ToString('0.0', $inv))
        }
        return $sb.ToString()
    }
}

# Desktop shortcut that opens the window. Next to an installed copy it points at OfficeRescue.exe (the launcher with the
# loading screen). Otherwise it points at Windows PowerShell directly, so it works from any folder the script was copied
# to, and its icon is written next to the user's profile so it survives moving the script.
class ShortcutMaker {
    static [string] $LastError = ''

    static [string] IconPath() {
        $base = [Environment]::GetFolderPath('LocalApplicationData')
        if ([string]::IsNullOrEmpty($base)) { $base = [System.IO.Path]::GetTempPath() }
        return [EnvUtil]::Join([EnvUtil]::Join($base, 'OfficeRescue'), 'officerescue.ico')
    }

    static [string] EnsureIcon() {
        try {
            $path = [ShortcutMaker]::IconPath()
            $dir = [System.IO.Path]::GetDirectoryName($path)
            if (-not [System.IO.Directory]::Exists($dir)) { [void][System.IO.Directory]::CreateDirectory($dir) }
            $bytes = [BrandIcon]::Ico()
            $write = $true
            if ([System.IO.File]::Exists($path)) {
                if ((New-Object System.IO.FileInfo($path)).Length -eq $bytes.Length) { $write = $false }
            }
            if ($write) { [System.IO.File]::WriteAllBytes($path, $bytes) }
            return $path
        }
        catch {
            [ShortcutMaker]::LastError = $_.Exception.Message
            return ''
        }
        return ''   # not reached; keeps every code path returning
    }

    # The launcher that sits next to the script once OfficeRescue is installed, or '' when there is none.
    static [string] LauncherExe([string]$scriptPath) {
        if ([string]::IsNullOrEmpty($scriptPath)) { return '' }
        $dir = [System.IO.Path]::GetDirectoryName($scriptPath)
        if ([string]::IsNullOrEmpty($dir)) { return '' }
        $exe = [EnvUtil]::Join($dir, 'OfficeRescue.exe')
        if ([System.IO.File]::Exists($exe)) { return $exe }
        return ''
    }

    static [string] PowerShellExe() {
        $win = [Environment]::GetFolderPath('Windows')
        if (-not [string]::IsNullOrEmpty($win)) {
            $p = [EnvUtil]::Join($win, 'System32\WindowsPowerShell\v1.0\powershell.exe')
            if ([System.IO.File]::Exists($p)) { return $p }
        }
        return [EngineRunner]::HostExe()
    }

    # Arguments the shortcut passes to PowerShell.
    static [string] Arguments([string]$scriptPath) {
        return ('-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File ' + [ArgLine]::Quote($scriptPath) + ' -Mode Gui -HideConsole')
    }

    # Returns the path of the shortcut, or '' (see LastError).
    static [string] Create([Ctx]$ctx) {
        [ShortcutMaker]::LastError = ''
        try {
            $script = [string]$ctx.ScriptPath
            if ([string]::IsNullOrEmpty($script) -or -not [System.IO.File]::Exists($script)) {
                throw 'OfficeRescue was not started from a saved .ps1 file, so there is nothing to point the shortcut at.'
            }
            $desktop = [Environment]::GetFolderPath('Desktop')
            if ([string]::IsNullOrEmpty($desktop) -or -not [System.IO.Directory]::Exists($desktop)) {
                throw 'The desktop folder was not found.'
            }
            $lnkPath = [EnvUtil]::Join($desktop, 'OfficeRescue.lnk')
            $launcher = [ShortcutMaker]::LauncherExe($script)
            $shell = New-Object -ComObject WScript.Shell
            $lnk = $shell.CreateShortcut($lnkPath)
            if ($launcher.Length -gt 0) {
                $lnk.TargetPath = $launcher
                $lnk.IconLocation = ($launcher + ',0')
            }
            else {
                $icon = [ShortcutMaker]::EnsureIcon()
                $lnk.TargetPath = [ShortcutMaker]::PowerShellExe()
                $lnk.Arguments = [ShortcutMaker]::Arguments($script)
                $lnk.WindowStyle = 7
                if ($icon.Length -gt 0) { $lnk.IconLocation = ($icon + ',0') }
            }
            $lnk.WorkingDirectory = [System.IO.Path]::GetDirectoryName($script)
            $lnk.Description = 'OfficeRescue: diagnose, clean and install Microsoft Office the official way'
            $lnk.Save()
            try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($lnk) } catch { }
            try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($shell) } catch { }
            if (-not [System.IO.File]::Exists($lnkPath)) { throw 'Windows did not create the shortcut file.' }
            return $lnkPath
        }
        catch {
            [ShortcutMaker]::LastError = $_.Exception.Message
            return ''
        }
        return ''   # not reached; keeps every code path returning
    }
}

# Gives OfficeRescue's window a taskbar button of its own. Without this the window belongs to Windows
# PowerShell: the taskbar shows PowerShell's icon, and "Pin to taskbar" pins PowerShell. The installer puts
# the same id on its shortcuts, so the running window also joins a pinned OfficeRescue button.
class TaskbarIdentity {
    static [string] $LastError = ''
    static [bool] $Ready = $false

    static [string] Id() { return 'pyzain.OfficeRescue' }

    static [string] Source() {
        return @'
using System;
using System.Runtime.InteropServices;

namespace OfficeRescueShell
{
    public static class AppId
    {
        [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
        private static extern int SetCurrentProcessExplicitAppUserModelID(string appId);

        [DllImport("shell32.dll")]
        private static extern int SHGetPropertyStoreForWindow(IntPtr window, ref Guid riid, [MarshalAs(UnmanagedType.Interface)] out IPropertyStore store);

        [DllImport("ole32.dll")]
        private static extern int PropVariantClear(ref PropVariant value);

        [StructLayout(LayoutKind.Sequential, Pack = 4)]
        private struct PropertyKey
        {
            public Guid Format;
            public uint Id;

            public PropertyKey(Guid format, uint id)
            {
                Format = format;
                Id = id;
            }
        }

        // PROPVARIANT: 16 bytes on 32-bit Windows, 24 on 64-bit; only the type and a string pointer are used.
        [StructLayout(LayoutKind.Explicit, Size = 24)]
        private struct PropVariant
        {
            [FieldOffset(0)] public ushort Type;
            [FieldOffset(8)] public IntPtr Pointer;
        }

        [ComImport, Guid("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IPropertyStore
        {
            [PreserveSig] int GetCount(out uint count);
            [PreserveSig] int GetAt(uint index, out PropertyKey key);
            [PreserveSig] int GetValue(ref PropertyKey key, out PropVariant value);
            [PreserveSig] int SetValue(ref PropertyKey key, ref PropVariant value);
            [PreserveSig] int Commit();
        }

        private const ushort StringType = 31;
        private const uint RelaunchCommand = 2;
        private const uint RelaunchIcon = 3;
        private const uint RelaunchName = 4;
        private const uint AppUserModelId = 5;
        private static readonly Guid AppUserModel = new Guid("9F4C2855-9F79-4B39-A8D0-E1D42DE1D5F3");

        public static int ForProcess(string id)
        {
            return SetCurrentProcessExplicitAppUserModelID(id);
        }

        // The id of one window, and what "Pin to taskbar" should start and show for it. The relaunch details
        // are set before the id, because the taskbar reads them when the id changes.
        public static int ForWindow(IntPtr window, string id, string command, string name, string icon)
        {
            Guid iid = new Guid("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99");
            IPropertyStore store;
            int hr = SHGetPropertyStoreForWindow(window, ref iid, out store);
            if (hr != 0) return hr;
            try
            {
                if (!string.IsNullOrEmpty(command))
                {
                    hr = Set(store, RelaunchCommand, command);
                    if (hr == 0) hr = Set(store, RelaunchName, name);
                    if (hr == 0 && !string.IsNullOrEmpty(icon)) hr = Set(store, RelaunchIcon, icon);
                    if (hr != 0) return hr;
                }
                hr = Set(store, AppUserModelId, id);
                if (hr == 0) hr = store.Commit();
                return hr;
            }
            finally
            {
                Marshal.ReleaseComObject(store);
            }
        }

        private static int Set(IPropertyStore store, uint pid, string text)
        {
            PropertyKey key = new PropertyKey(AppUserModel, pid);
            PropVariant value = new PropVariant();
            value.Type = StringType;
            value.Pointer = Marshal.StringToCoTaskMemUni(text);
            try
            {
                return store.SetValue(ref key, ref value);
            }
            finally
            {
                PropVariantClear(ref value);
            }
        }
    }
}
'@
    }

    static [bool] Load() {
        if ([TaskbarIdentity]::Ready) { return $true }
        try {
            if (-not ('OfficeRescueShell.AppId' -as [type])) { Add-Type -TypeDefinition ([TaskbarIdentity]::Source()) -Language CSharp -ErrorAction Stop }
            [TaskbarIdentity]::Ready = $true
        }
        catch { [TaskbarIdentity]::LastError = $_.Exception.Message }
        return [TaskbarIdentity]::Ready
    }

    # What a pinned OfficeRescue button starts: the launcher when OfficeRescue is installed, else the script.
    static [string] RelaunchCommand([string]$scriptPath) {
        $exe = [ShortcutMaker]::LauncherExe($scriptPath)
        if ($exe.Length -gt 0) { return ('"' + $exe + '"') }
        if ([string]::IsNullOrEmpty($scriptPath)) { return '' }
        return ('"' + [ShortcutMaker]::PowerShellExe() + '" ' + [ShortcutMaker]::Arguments($scriptPath))
    }

    static [string] RelaunchIcon([string]$scriptPath) {
        $exe = [ShortcutMaker]::LauncherExe($scriptPath)
        if ($exe.Length -gt 0) { return ($exe + ',0') }
        $ico = [ShortcutMaker]::EnsureIcon()
        if ($ico.Length -gt 0) { return ($ico + ',0') }
        return ''
    }

    # Must run before the first window of the process exists.
    static [bool] ForProcess() {
        if (-not [TaskbarIdentity]::Load()) { return $false }
        try {
            $t = 'OfficeRescueShell.AppId' -as [type]
            $hr = [int]$t::ForProcess([TaskbarIdentity]::Id())
            if ($hr -eq 0) { return $true }
            [TaskbarIdentity]::LastError = 'HRESULT 0x' + ('{0:X8}' -f $hr)
        }
        catch { [TaskbarIdentity]::LastError = $_.Exception.Message }
        return $false
    }

    static [bool] ForWindow([object]$window, [string]$scriptPath) {
        if (-not [TaskbarIdentity]::Load()) { return $false }
        try {
            $helper = New-Object System.Windows.Interop.WindowInteropHelper($window)
            $hwnd = $helper.EnsureHandle()
            $t = 'OfficeRescueShell.AppId' -as [type]
            $hr = [int]$t::ForWindow($hwnd, [TaskbarIdentity]::Id(), [TaskbarIdentity]::RelaunchCommand($scriptPath), 'OfficeRescue', [TaskbarIdentity]::RelaunchIcon($scriptPath))
            if ($hr -eq 0) { return $true }
            [TaskbarIdentity]::LastError = 'HRESULT 0x' + ('{0:X8}' -f $hr)
        }
        catch { [TaskbarIdentity]::LastError = $_.Exception.Message }
        return $false
    }
}
