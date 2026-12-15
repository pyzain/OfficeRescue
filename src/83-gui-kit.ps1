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
