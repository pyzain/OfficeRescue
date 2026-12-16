# The real window. It only draws what the RunModel says and forwards button presses to the GuiController;
# every WPF object is held as [object] (see WpfKit for why).
class WpfView : GuiView {
    [Ctx] $Ctx
    [object] $Win = $null
    [hashtable] $N
    [GuiController] $Ctl = $null
    [hashtable] $AppBoxes
    [string[]] $AppOrder = @()
    [string] $Page = 'home'
    [bool] $Shown = $false
    [bool] $Quiet = $false
    [string] $LastProduct = '?'
    [int] $LogShown = 0
    [int] $CauseCount = 0
    [double] $BeatPhase = 0.0
    [datetime] $BeatAt = [datetime]::MinValue
    [string] $BeatTone = ''
    [double] $BarValue = -1.0
    [object] $Taskbar = $null
    [object] $ToolsMenu = $null
    [object] $DemoMenu = $null
    [bool] $RelaunchRequested = $false
    [string] $LastFault = ''
    [datetime] $LastFaultAt = [datetime]::MinValue
    [OwnedOffice] $Owned = $null
    # whether Office is on this PC, looked at each time the start page opens
    [bool] $OfficeHere = $true
    # the tick boxes of the "can fix" list, by repair id, and the run they were drawn for
    [hashtable] $FixBoxes
    [object] $OffersModel = $null
    [int] $OffersCount = -1
    # the note left before a restart ("next: Fix Office for me"), read once when the window opens
    [bool] $ResumeChecked = $false
    [string] $ResumeAction = ''
    [string] $BackStyle = 'BtnPrimary'

    WpfView([Ctx]$ctx) {
        $this.Ctx = $ctx
        $this.N = @{}
        $this.AppBoxes = @{}
        $this.FixBoxes = @{}
    }

    [object] El([string]$name) { return $this.N[$name] }

    hidden [void] Vis([string]$name, [bool]$on) {
        $el = $this.N[$name]
        if ($on) { $el.Visibility = 'Visible' } else { $el.Visibility = 'Collapsed' }
    }

    hidden [void] SetText([string]$name, [string]$text) {
        $el = $this.N[$name]
        if ($el.Text -ne $text) { $el.Text = $text }
    }

    hidden [void] Paint([string]$name, [string]$hex) {
        $this.N[$name].Foreground = [WpfKit]::Brush($hex)
    }

    # building the window

    [void] Build() {
        if (-not [WpfKit]::Load()) { throw ('The window toolkit (WPF) could not be loaded: ' + [WpfKit]::LoadError) }
        if (-not [WpfKit]::IsSta()) { throw 'The window needs a single-threaded PowerShell session. Start PowerShell with the -STA option.' }
        $this.Quiet = $true
        $this.Win = [WpfKit]::Parse([GuiXaml]::Window())
        $missing = [System.Collections.Generic.List[string]]::new()
        foreach ($n in [GuiXaml]::Names()) {
            $el = $this.Win.FindName($n)
            if ($null -eq $el) { $missing.Add($n) } else { $this.N[$n] = $el }
        }
        if ($missing.Count -gt 0) { throw ('The window layout is missing: ' + ($missing.ToArray() -join ', ')) }
        $this.FitToScreen()
        $this.Decorate()
        $this.FillChoices()
        $this.BuildMenus()
        $this.Wire()
        $this.N['VersionText'].Text = ('v' + [string]$this.Ctx.Version)
        $this.ShowAdmin()
        $this.Quiet = $false
    }

    [void] Attach([GuiController]$controller) { $this.Ctl = $controller }

    hidden [void] FitToScreen() {
        try {
            $sp = [WpfKit]::TypeOf('System.Windows.SystemParameters')
            $wa = $sp::WorkArea
            $w = [Math]::Min([double]$this.Win.Width, [double]$wa.Width - 24.0)
            $h = [Math]::Min([double]$this.Win.Height, [double]$wa.Height - 24.0)
            $this.Win.MinWidth = [Math]::Min([double]$this.Win.MinWidth, $w)
            $this.Win.MinHeight = [Math]::Min([double]$this.Win.MinHeight, $h)
            $this.Win.Width = $w
            $this.Win.Height = $h
        }
        catch { }
    }

    # Icon, taskbar progress: nice to have, so a failure here never stops the window.
    hidden [void] Decorate() {
        try {
            $img = [WpfKit]::ImageFromPng([BrandIcon]::Png())
            $this.N['Logo'].Source = $img
            $this.Win.Icon = $img
        }
        catch { }
        try {
            $ti = New-Object System.Windows.Shell.TaskbarItemInfo
            $this.Win.TaskbarItemInfo = $ti
            $this.Taskbar = $ti
        }
        catch { $this.Taskbar = $null }
    }

    hidden [object] MakeItem([string]$text, [string]$tag, [bool]$enabled) {
        $it = New-Object System.Windows.Controls.ComboBoxItem
        $it.Content = $text
        $it.Tag = $tag
        $it.IsEnabled = $enabled
        return $it
    }

    # Office apps on the disk, or Click-to-Run products registered: either means Office is here.
    [void] SenseOffice() {
        $apps = @()
        try { $apps = @([OfficeState]::AppsOnDisk()) } catch { }
        $this.OfficeHere = ($apps.Count -gt 0) -or ($null -ne $this.Owned -and @($this.Owned.Installed).Count -gt 0)
    }

    hidden [void] FillChoices() {
        # products, grouped
        $box = $this.N['ProductBox']
        $this.Owned = [OwnedOffice]::Read($this.Ctx.WorkDir)
        [void]$box.Items.Add($this.MakeItem([WpfView]::AutoLabel($this.Owned), 'Auto', $true))
        $group = ''
        foreach ($p in [Catalog]::All()) {
            if ($p.Group -ne $group) {
                $group = $p.Group
                [void]$box.Items.Add($this.MakeItem(('  ' + $group.ToUpper()), '', $false))
            }
            [void]$box.Items.Add($this.MakeItem(('    ' + $p.Label), $p.Key, $true))
        }
        $box.SelectedIndex = 0

        # apps
        $order = [System.Collections.Generic.List[string]]::new()
        foreach ($a in [AppCatalog]::All()) {
            $cb = New-Object System.Windows.Controls.CheckBox
            $cb.Content = $a.Label
            $cb.Tag = $a.Key
            $cb.Margin = (New-Object System.Windows.Thickness(0, 3, 18, 3))
            if ($a.Note.Length -gt 0) { $cb.ToolTip = $a.Note }
            if ($a.Group -eq 'Core') { $cb.IsChecked = $true }
            [void]$this.N['AppsPanel'].Children.Add($cb)
            $this.AppBoxes[$a.Key] = $cb
            $order.Add($a.Key)
        }
        $this.AppOrder = $order.ToArray()

        # language: any id can be typed, these are the common ones
        $lb = $this.N['LangBox']
        foreach ($l in @([WpfView]::SameAsWindows(), 'en-us', 'en-gb', 'fr-fr', 'de-de', 'es-es', 'es-mx', 'it-it', 'pt-br', 'pt-pt', 'nl-nl', 'pl-pl', 'sv-se', 'tr-tr', 'ru-ru', 'ar-sa', 'he-il', 'hi-in', 'ur-pk', 'ja-jp', 'ko-kr', 'zh-cn', 'zh-tw')) {
            [void]$lb.Items.Add($l)
        }
        $lb.Text = [WpfView]::SameAsWindows()

        # version (bitness)
        $ab = $this.N['ArchBox']
        [void]$ab.Items.Add($this.MakeItem('Choose for me (recommended)', 'Auto', $true))
        [void]$ab.Items.Add($this.MakeItem('64-bit', 'x64', $true))
        [void]$ab.Items.Add($this.MakeItem('32-bit', 'x86', $true))
        $ab.SelectedIndex = 0
    }

    # The first entry of the product list says what "Choose for me" will install on this PC.
    static [string] AutoLabel([OwnedOffice]$owned) {
        if ($null -eq $owned) { return 'Choose for me: Microsoft 365 apps (recommended)' }
        $src = $owned.ChoiceSource()
        if (-not $src) { return 'Choose for me: Microsoft 365 apps (recommended)' }
        $label = [string]([Catalog]::Find($owned.Choice())).Label
        if ($src -eq 'installed') { return ('Choose for me: ' + $label + ', the Office on this PC') }
        return ('Choose for me: ' + $label + ', the Office this PC had')
    }

    # What the language box shows for MatchOS, the Office Deployment Tool's word for "same as Windows".
    static [string] SameAsWindows() { return 'Same as Windows' }

    static [string] LanguageId([string]$shown) {
        $t = ([string]$shown).Trim()
        if ($t -ieq [WpfView]::SameAsWindows() -or $t -ieq 'Same as Windows (recommended)') { return 'MatchOS' }
        return $t
    }

    hidden [object] MenuEntry([string]$header, [string]$key) {
        $mi = New-Object System.Windows.Controls.MenuItem
        $mi.Header = $header
        $self = $this
        $k = $key
        $h = {
            param($sender, $e)
            try { $self.MenuAction($k) } catch { $self.Fault($_.Exception.Message) }
        }.GetNewClosure()
        $mi.Add_Click($h)
        return $mi
    }

    hidden [void] BuildMenus() {
        $tools = New-Object System.Windows.Controls.ContextMenu
        [void]$tools.Items.Add($this.MenuEntry('Create a desktop shortcut', 'shortcut'))
        [void]$tools.Items.Add($this.MenuEntry('Check which Office an Excel file needs...', 'excel'))
        [void]$tools.Items.Add($this.MenuEntry('Open the reports folder', 'reports'))
        [void]$tools.Items.Add((New-Object System.Windows.Controls.Separator))
        [void]$tools.Items.Add($this.MenuEntry('About OfficeRescue', 'about'))
        $this.ToolsMenu = $tools

        $demo = New-Object System.Windows.Controls.ContextMenu
        [void]$demo.Items.Add($this.MenuEntry('Everything works (about 1 minute)', 'demo:Success'))
        [void]$demo.Items.Add($this.MenuEntry('Security program blocks the download', 'demo:Quiet'))
        [void]$demo.Items.Add($this.MenuEntry('The disk has errors', 'demo:DiskErrors'))
        [void]$demo.Items.Add($this.MenuEntry('A blocking problem is found before anything changes', 'demo:Locked'))
        [void]$demo.Items.Add($this.MenuEntry('OfficeRescue repairs the PC (about 1 minute)', 'demo:Fixes'))
        $this.DemoMenu = $demo
    }

    # Connects a control's event to a method of this class by name.
    hidden [void] Hook([string]$name, [string]$evt, [string]$method) {
        $self = $this
        $m = $method
        $h = {
            param($sender, $e)
            try { $self.$m() } catch { $self.Fault($_.Exception.Message) }
        }.GetNewClosure()
        $el = $this.N[$name]
        switch ($evt) {
            'click' { $el.Add_Click($h) }
            'checked' { $el.Add_Checked($h); $el.Add_Unchecked($h) }
            'selected' { $el.Add_SelectionChanged($h) }
        }
    }

    hidden [void] Wire() {
        foreach ($n in @('ActAuto', 'ActDiagnose', 'ActClean', 'ActInstall', 'ActVerify')) { $this.Hook($n, 'checked', 'SyncHome') }
        foreach ($n in @('AddVisio', 'AddProject', 'OptPreview', 'OptKeep', 'OptDeep', 'OptNoRestore', 'OptNoEscalate', 'OptSilent')) { $this.Hook($n, 'checked', 'SyncHome') }
        foreach ($k in $this.AppOrder) {
            $self = $this
            $h = { param($sender, $e) try { $self.SyncHome() } catch { $self.Fault($_.Exception.Message) } }.GetNewClosure()
            $this.AppBoxes[$k].Add_Checked($h)
            $this.AppBoxes[$k].Add_Unchecked($h)
        }
        $this.Hook('ProductBox', 'selected', 'SyncHome')
        $this.Hook('LangBox', 'selected', 'SyncHome')
        $this.Hook('ArchBox', 'selected', 'SyncHome')
        $this.Hook('AppsEss', 'click', 'PresetEssentials')
        $this.Hook('AppsAll', 'click', 'PresetAll')
        $this.Hook('AppsNone', 'click', 'PresetNone')
        $this.Hook('TemplateBrowse', 'click', 'BrowseTemplate')
        $this.Hook('ElevateBtn', 'click', 'Elevate')
        $this.Hook('StartBtn', 'click', 'OnStart')
        $this.Hook('ToolsBtn', 'click', 'OpenTools')
        $this.Hook('DemoBtn', 'click', 'OpenDemo')
        $this.Hook('StopBtn', 'click', 'OnStop')
        $this.Hook('ReportBtn', 'click', 'OnReport')
        $this.Hook('FolderBtn', 'click', 'OnFolder')
        $this.Hook('CopyBtn', 'click', 'OnCopy')
        $this.Hook('RestartBtn', 'click', 'OnRestart')
        $this.Hook('AgainBtn', 'click', 'OnAgain')
        $this.Hook('ForceBtn', 'click', 'OnForce')
        $this.Hook('NextBtn', 'click', 'OnNext')
        $this.Hook('BackBtn', 'click', 'OnBack')
        $this.Hook('FixBtn', 'click', 'OnFix')
        $this.Hook('ResumeBtn', 'click', 'OnResume')
        $this.Hook('ResumeHide', 'click', 'OnResumeHide')

        $self2 = $this
        $closing = {
            param($sender, $e)
            try { $self2.OnClosing($e) } catch { }
        }.GetNewClosure()
        $this.Win.Add_Closing($closing)
        $onShown = {
            param($sender, $e)
            try { $self2.OnShown() } catch { }
        }.GetNewClosure()
        $this.Win.Add_ContentRendered($onShown)
    }

    hidden [void] ShowAdmin() {
        $admin = [bool]$this.Ctx.IsAdmin
        $this.Vis('AdminWarn', (-not $admin))
        if ($admin) {
            $this.N['AdminText'].Text = 'Administrator'
            $this.N['AdminBadge'].Background = [WpfKit]::Brush('#1F6F5C')
        }
        else {
            $this.N['AdminText'].Text = 'Not administrator'
            $this.N['AdminBadge'].Background = [WpfKit]::Brush('#9A6700')
            $this.N['AdminWarnText'].Text = 'OfficeRescue is not running as administrator. It can check this PC, but removing or installing Office needs administrator rights.'
        }
    }

    # home page

    hidden [string] SelectedAction() {
        if ($this.N['ActDiagnose'].IsChecked -eq $true) { return 'Diagnose' }
        if ($this.N['ActClean'].IsChecked -eq $true) { return 'Clean' }
        if ($this.N['ActInstall'].IsChecked -eq $true) { return 'Install' }
        if ($this.N['ActVerify'].IsChecked -eq $true) { return 'Verify' }
        return 'Auto'
    }

    hidden [string] TagOf([string]$boxName, [string]$fallback) {
        $it = $this.N[$boxName].SelectedItem
        if ($null -eq $it) { return $fallback }
        $t = $it.Tag
        if ($null -eq $t) { return $fallback }
        $s = [string]$t
        if ($s.Length -eq 0) { return $fallback }
        return $s
    }

    [LaunchOptions] ReadOptions() {
        $o = [LaunchOptions]::new()
        $o.Action = $this.SelectedAction()
        $o.Product = $this.TagOf('ProductBox', 'Auto')
        $apps = [System.Collections.Generic.List[string]]::new()
        foreach ($k in $this.AppOrder) {
            if ($this.AppBoxes[$k].IsChecked -eq $true) { $apps.Add($k) }
        }
        $o.Apps = $apps.ToArray()
        $add = [System.Collections.Generic.List[string]]::new()
        if ($this.N['AddVisio'].IsChecked -eq $true) { $add.Add('Visio') }
        if ($this.N['AddProject'].IsChecked -eq $true) { $add.Add('Project') }
        $o.AddOns = $add.ToArray()
        $o.Language = [WpfView]::LanguageId([string]$this.N['LangBox'].Text)
        if ($null -ne $this.Owned) {
            $o.AutoProduct = $this.Owned.Choice()
            $o.AutoSource = $this.Owned.ChoiceSource()
            $o.Installed = $this.Owned.Installed
        }
        $o.Architecture = $this.TagOf('ArchBox', 'Auto')
        $o.TemplatePath = ([string]$this.N['TemplateBox'].Text).Trim().Trim([char]'"')
        $o.DryRun = ($this.N['OptPreview'].IsChecked -eq $true)
        $o.KeepSource = ($this.N['OptKeep'].IsChecked -eq $true)
        $o.Deep = ($this.N['OptDeep'].IsChecked -eq $true)
        $o.NoRestorePoint = ($this.N['OptNoRestore'].IsChecked -eq $true)
        $o.NoEscalate = ($this.N['OptNoEscalate'].IsChecked -eq $true)
        $o.Silent = ($this.N['OptSilent'].IsChecked -eq $true)
        $o.OfficeHere = $this.OfficeHere
        $o.DropUnused()
        return $o
    }

    hidden [string] LicenceLine([OfficeProduct]$p) {
        if ($null -eq $p) { return 'Microsoft 365 needs a subscription to stay activated. Every Excel function is included.' }
        $t = ''
        switch ($p.Licensing) {
            'Subscription' { $t = 'Needs a Microsoft 365 subscription to stay activated.' }
            'Retail' { $t = 'One-time purchase: activate it with the product key or the account you bought it with.' }
            'Volume' { $t = 'Volume licence: it only activates with your organisation''s licence.' }
        }
        if ($p.Note.Length -gt 0) { $t = $t + ' ' + $p.Note }
        if (-not $p.Verified) { $t = $t + ' (This product id has not been checked by the author of this tool.)' }
        return $t.Trim()
    }

    # Apps that are not part of the chosen product are switched off, a single-app product ticks its own app.
    hidden [void] ApplyProduct([string]$key) {
        $p = $null
        if ($key -ine 'Auto') { $p = [Catalog]::Find($key) }
        elseif ($null -ne $this.Owned -and $this.Owned.ChoiceSource()) { $p = [Catalog]::Find($this.Owned.Choice()) }
        $this.Quiet = $true
        try {
            foreach ($k in $this.AppOrder) {
                $cb = $this.AppBoxes[$k]
                $has = -1
                if ($null -ne $p) { $has = $p.Has($k) }
                $a = [AppCatalog]::Find($k)
                if ($has -eq 0) {
                    $cb.IsChecked = $false
                    $cb.IsEnabled = $false
                    $cb.ToolTip = 'This product does not include it.'
                }
                elseif ($null -ne $p -and $p.Standalone -and $has -eq 1) {
                    $cb.IsChecked = $true
                    $cb.IsEnabled = $false
                }
                else {
                    $cb.IsEnabled = $true
                    if ($null -ne $a -and $a.Note.Length -gt 0) { $cb.ToolTip = $a.Note } else { $cb.ToolTip = $null }
                }
            }
        }
        finally { $this.Quiet = $false }
        $this.N['ProductNote'].Text = $this.LicenceLine($p)
    }

    [void] SyncHome() {
        if ($this.Quiet -or $null -eq $this.Win -or $this.Page -ne 'home') { return }
        $action = $this.SelectedAction()
        $needsApps = (@('Auto', 'Install') -contains $action) -or ($action -eq 'Verify' -and $this.OfficeHere)
        $this.Vis('InstallCard', $needsApps)
        $full = ($action -ne 'Verify')
        $this.Vis('ProductRow', $full)
        $this.Vis('ExtrasRow', $full)
        $this.Vis('LangRow', $full)
        if ($full) { $this.SetText('InstallHead', 'What to install') } else { $this.SetText('InstallHead', 'Apps to check') }
        $prod = $this.TagOf('ProductBox', 'Auto')
        if ($prod -ne $this.LastProduct) {
            $this.LastProduct = $prod
            $this.ApplyProduct($prod)
        }
        $use = [LaunchOptions]::OptionsFor($action)
        $this.Vis('OptionsCard', ($use.Length -gt 0))
        $this.Vis('OptPreview', ($use -contains 'Preview'))
        $this.Vis('OptKeep', ($use -contains 'Keep'))
        $this.Vis('OptDeep', ($use -contains 'Deep'))
        $this.Vis('OptNoRestore', ($use -contains 'NoRestore'))
        $this.Vis('OptNoEscalate', ($use -contains 'NoEscalate'))
        $this.Vis('OptSilent', ($use -contains 'Silent'))
        $this.Vis('TemplatePanel', ($use -contains 'Template'))

        $o = $this.ReadOptions()
        $label = $o.Headline()
        if ($o.DryRun -and (@('Auto', 'Clean', 'Install') -contains $action)) { $label = 'Preview: ' + $label }
        if ($this.N['StartBtn'].Content -ne $label) { $this.N['StartBtn'].Content = $label }
        $this.SetText('HomeSummary', $o.Summary())

        $problems = $o.Problems()
        $status = ''
        $color = '#5B6B7B'
        if ($problems.Length -gt 0) {
            $status = $problems[0]
            $color = '#C73E31'
        }
        elseif ($o.ChangesSystem() -and (-not $this.Ctx.IsAdmin)) {
            $status = 'Administrator rights are needed for this. Use the "Restart as administrator" button at the top.'
            $color = '#9A6700'
        }
        else {
            $note = $o.OfficeNote()
            if ($note.Length -gt 0) {
                $status = $note
                if ($o.OfficeCaution()) { $color = '#9A6700' }
            }
            if ($o.ChangesSystem() -and (@('Auto', 'Install') -contains $action)) {
                $status = ($status + ' Have about 10 GB of free disk space and a working internet connection ready.').Trim()
            }
            elseif ($o.ChangesSystem() -and $action -eq 'Clean') {
                $status = ($status + ' Keep the internet connected: Microsoft''s removal tool is downloaded first.').Trim()
            }
        }
        $this.SetText('HomeStatus', $status)
        $this.Paint('HomeStatus', $color)
        $ready = ($problems.Length -eq 0) -and ((-not $o.ChangesSystem()) -or $this.Ctx.IsAdmin) -and $o.Possible()
        $this.N['StartBtn'].IsEnabled = $ready
    }

    hidden [void] SetApps([string]$preset) {
        $this.Quiet = $true
        try {
            foreach ($k in $this.AppOrder) {
                $cb = $this.AppBoxes[$k]
                if (-not $cb.IsEnabled) { continue }
                $on = $false
                if ($preset -eq 'all') { $on = $true }
                if ($preset -eq 'essentials') { $on = (@('Word', 'Excel', 'PowerPoint') -contains $k) }
                $cb.IsChecked = $on
            }
        }
        finally { $this.Quiet = $false }
        $this.SyncHome()
    }

    [void] PresetEssentials() { $this.SetApps('essentials') }
    [void] PresetAll() { $this.SetApps('all') }
    [void] PresetNone() { $this.SetApps('none') }

    [void] BrowseTemplate() {
        $f = $this.ChooseExcelFile()
        if ($f.Length -gt 0) { $this.N['TemplateBox'].Text = $f }
    }

    hidden [string] ChooseExcelFile() {
        $dlg = New-Object Microsoft.Win32.OpenFileDialog
        $dlg.Title = 'Choose an Excel file'
        $dlg.Filter = 'Excel files|*.xlsx;*.xlsm;*.xltx;*.xltm|All files|*.*'
        $r = $dlg.ShowDialog($this.Win)
        if ($r -eq $true) { return [string]$dlg.FileName }
        return ''
    }

    [void] OpenTools() { $this.OpenMenu('ToolsBtn', $this.ToolsMenu) }
    [void] OpenDemo() { $this.OpenMenu('DemoBtn', $this.DemoMenu) }

    hidden [void] OpenMenu([string]$anchor, [object]$menu) {
        $menu.PlacementTarget = $this.N[$anchor]
        $menu.Placement = 'Top'
        $menu.IsOpen = $true
    }

    [void] MenuAction([string]$key) {
        if ($key.StartsWith('demo:')) { $this.StartDemo($key.Substring(5)); return }
        switch ($key) {
            'shortcut' { $this.MakeShortcut() }
            'excel' { $this.CheckExcel() }
            'reports' { $this.OpenFolder('') }
            'about' { $this.About() }
        }
    }

    hidden [void] StartDemo([string]$name) {
        if ($this.Ctl.Running()) { return }
        $o = [LaunchOptions]::new()
        $o.Action = 'Auto'
        if ($name -eq 'Fixes') { $o.Action = 'Repair' }
        $o.Demo = $name
        [void]$this.Ctl.Launch($o, [datetime]::Now)
    }

    hidden [void] CheckExcel() {
        if ($this.Ctl.Running()) { return }
        $f = $this.ChooseExcelFile()
        if ($f.Length -eq 0) { return }
        $o = [LaunchOptions]::new()
        $o.Action = 'ScanTemplate'
        $o.TemplatePath = $f
        [void]$this.Ctl.Launch($o, [datetime]::Now)
    }

    hidden [void] MakeShortcut() {
        $made = [ShortcutMaker]::Create($this.Ctx)
        if ($made.Length -gt 0) { $this.Notify('Shortcut created', ('A shortcut named OfficeRescue is now on your desktop.' + [Environment]::NewLine + $made)) }
        else { $this.Notify('The shortcut could not be created', [ShortcutMaker]::LastError) }
    }

    hidden [void] About() {
        $t = 'OfficeRescue ' + [string]$this.Ctx.Version + [Environment]::NewLine + 'Diagnoses, cleans and installs Microsoft Office the official way.' + [Environment]::NewLine + [Environment]::NewLine +
        'It never activates, cracks or licenses Office; you do that yourself with your own licence.' + [Environment]::NewLine + [Environment]::NewLine +
        'Author: pyzain (github.com/pyzain)   License: MIT'
        $this.Notify('About OfficeRescue', $t)
    }

    # Opens a second, administrator copy of the window and closes this one.
    [void] Elevate() {
        $script = [string]$this.Ctx.ScriptPath
        if ([string]::IsNullOrEmpty($script) -or -not [System.IO.File]::Exists($script)) {
            $this.Notify('Cannot restart', 'OfficeRescue was not started from a saved .ps1 file. Close it, right-click Windows PowerShell, choose "Run as administrator", and start it again.')
            return
        }
        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = [EngineRunner]::HostExe()
        $psi.Arguments = [ArgLine]::Join([string[]]@('-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA', '-WindowStyle', 'Hidden', '-File', $script, '-Mode', 'Gui', '-HideConsole'))
        $psi.UseShellExecute = $true
        $psi.Verb = 'runas'
        $psi.WorkingDirectory = [System.IO.Path]::GetDirectoryName($script)
        try { [void][System.Diagnostics.Process]::Start($psi) }
        catch {
            $this.Notify('Administrator rights were not given', 'Windows did not allow it (the prompt was closed or refused). Checking this PC still works without them.')
            return
        }
        $this.RelaunchRequested = $true
        $this.Win.Close()
    }

    # button actions

    [void] OnStart() {
        $o = $this.ReadOptions()
        if ($this.Ctl.Launch($o, [datetime]::Now)) { $this.ForgetResume() }
    }

    # "Fix the ticked problems" on the result page of a check.
    [void] OnFix() {
        if ($this.Ctl.Running()) { return }
        $ids = [System.Collections.Generic.List[string]]::new()
        foreach ($r in $this.Ctl.Model.Offers) {
            $cb = $this.FixBoxes[$r.Id]
            if ($null -ne $cb -and $cb.IsChecked -eq $true) { $ids.Add($r.Id) }
        }
        if ($ids.Count -eq 0) {
            $this.Notify('Nothing is ticked', 'Tick the problems you want OfficeRescue to fix, then press the button again.')
            return
        }
        # a demo never repairs anything for real: it plays the scripted repair run instead
        if ($this.Ctl.Model.Demo) { $this.StartDemo('Fixes'); return }
        [void]$this.Ctl.LaunchFixes($ids.ToArray(), [datetime]::Now)
    }

    # "Next: ..." after a run: back to the start page with the next action chosen.
    [void] OnNext() {
        if ($this.Ctl.Running()) { return }
        $next = $this.Ctl.Model.NextAction()
        $this.ShowHome()
        $this.Choose($next)
    }

    hidden [void] Choose([string]$action) {
        $name = ''
        switch ($action) {
            'Auto' { $name = 'ActAuto' }
            'Install' { $name = 'ActInstall' }
            'Diagnose' { $name = 'ActDiagnose' }
            'Verify' { $name = 'ActVerify' }
        }
        if ($name.Length -gt 0) { $this.N[$name].IsChecked = $true }
        $this.SyncHome()
    }

    [void] OnResume() {
        $a = $this.ResumeAction
        $this.ForgetResume()
        $this.Choose($a)
    }

    [void] OnResumeHide() { $this.ForgetResume() }

    hidden [void] ForgetResume() {
        $this.ResumeAction = ''
        [ResumeNote]::Clear([string]$this.Ctx.WorkDir)
        $this.Vis('ResumeBar', $false)
    }

    # The first time the start page shows: if OfficeRescue asked for a restart before, say what comes next.
    hidden [void] ShowResume() {
        if ($this.ResumeChecked) { return }
        $this.ResumeChecked = $true
        $note = [ResumeNote]::Read([string]$this.Ctx.WorkDir)
        if ($null -eq $note) { return }
        # the note waits until Windows has really restarted
        if (-not [ResumeNote]::RestartedSince([datetime]$note.When)) { $this.ResumeChecked = $false; return }
        $text = ''
        switch ([string]$note.Action) {
            'Auto' { $text = 'Welcome back. Windows has restarted. Next step: Fix Office for me.' }
            'Install' { $text = 'Welcome back. Windows has restarted. Next step: Install Office.' }
            'Diagnose' { $text = 'Welcome back. Windows has restarted. Next step: check this PC again to see that everything is fixed.' }
        }
        if ($text.Length -eq 0) { [ResumeNote]::Clear([string]$this.Ctx.WorkDir); return }
        $this.ResumeAction = [string]$note.Action
        $this.SetText('ResumeText', $text)
        $this.Vis('ResumeBar', $true)
    }

    [void] OnStop() { $this.Ctl.Stop([datetime]::Now) }
    [void] OnAgain() { [void]$this.Ctl.Retry([datetime]::Now, $false) }
    [void] OnForce() { [void]$this.Ctl.Retry([datetime]::Now, $true) }

    [void] OnBack() {
        if ($this.Ctl.Running()) { return }
        $this.ShowHome()
    }

    [void] OnReport() {
        $p = [string]$this.Ctl.Model.ReportTxt
        if ($p.Length -gt 0 -and [System.IO.File]::Exists($p)) {
            try { Start-Process -FilePath $p }
            catch { $this.Notify('The report could not be opened', ($_.Exception.Message + [Environment]::NewLine + $p)) }
        }
        else { $this.Notify('No report yet', 'This run did not write a report.') }
    }

    [void] OnFolder() {
        $this.OpenFolder([string]$this.Ctl.Model.ReportTxt)
    }

    hidden [void] OpenFolder([string]$file) {
        try {
            if ($file.Length -gt 0 -and [System.IO.File]::Exists($file)) {
                Start-Process -FilePath ([EnvUtil]::Join([EnvUtil]::Get('SystemRoot'), 'explorer.exe')) -ArgumentList ('/select,"' + $file + '"')
                return
            }
            $dir = [string]$this.Ctl.Model.OutDir
            if ($dir.Length -eq 0) { $dir = [string]$this.Ctx.OutDir }
            if ($dir.Length -eq 0 -or -not [System.IO.Directory]::Exists($dir)) {
                $this.Notify('No reports folder yet', 'OfficeRescue has not written a report on this PC yet.')
                return
            }
            Start-Process -FilePath ([EnvUtil]::Join([EnvUtil]::Get('SystemRoot'), 'explorer.exe')) -ArgumentList ('"' + $dir + '"')
        }
        catch { $this.Notify('The folder could not be opened', $_.Exception.Message) }
    }

    [void] OnCopy() {
        $text = $this.Ctl.Model.SummaryText()
        $clip = [WpfKit]::TypeOf('System.Windows.Clipboard')
        $ok = $false
        for ($i = 0; $i -lt 4 -and (-not $ok); $i++) {
            try { $clip::SetText($text); $ok = $true }
            catch { Start-Sleep -Milliseconds 120 }
        }
        if ($ok) { $this.N['CopyBtn'].Content = 'Copied' }
        else { $this.Notify('Could not copy', 'Windows would not let OfficeRescue use the clipboard. Try again in a moment.') }
    }

    [void] OnRestart() {
        $q = 'Windows will restart 15 seconds after you press Yes. Save your work first.' + [Environment]::NewLine + 'To cancel after pressing Yes: press the Windows key and R, type  shutdown /a  and press Enter.'
        if (-not $this.Confirm('Restart Windows now?', $q, 'Restart', 'Not now')) { return }
        # when the window is opened again after the restart, it says what comes next
        $m = $this.Ctl.Model
        $next = $m.NextAction()
        if ($next.Length -eq 0 -and (@('Diagnose', 'Repair') -contains $m.Action)) { $next = 'Diagnose' }
        if ($next.Length -gt 0) { [ResumeNote]::Write([string]$this.Ctx.WorkDir, $next, $m.Title) }
        try { [void][System.Diagnostics.Process]::Start('shutdown.exe', '/r /t 15 /c "OfficeRescue: restarting to finish the changes"') }
        catch { $this.Notify('Windows could not be restarted from here', 'Restart it yourself from the Start menu.') }
    }

    [void] OnClosing([object]$e) {
        if ($null -eq $this.Ctl) { return }
        if (-not $this.Ctl.CanClose([datetime]::Now)) { $e.Cancel = $true }
    }

    # Shown for the first time: bring the window to the front (a window started through a UAC prompt often opens behind others).
    [void] OnShown() {
        $this.Shown = $true
        try {
            $this.Win.Topmost = $true
            [void]$this.Win.Activate()
            $this.Win.Topmost = $false
        }
        catch { }
    }

    [void] Fault([string]$message) {
        $now = [datetime]::Now
        try { $this.Ctx.Log.Error('window: ' + $message) } catch { }
        if ($message -eq $this.LastFault -and ($now - $this.LastFaultAt).TotalSeconds -lt 10) { return }
        $this.LastFault = $message
        $this.LastFaultAt = $now
        try { $this.Notify('Something went wrong in the window', ($message + [Environment]::NewLine + [Environment]::NewLine + 'The work itself is not affected. If this keeps happening, copy this message and send it to the author.')) } catch { }
    }

    # GuiView overrides

    [void] ShowHome() {
        $this.Page = 'home'
        $this.Vis('RunPage', $false)
        $this.Vis('HomePage', $true)
        $this.Win.Title = 'OfficeRescue'
        $this.LastProduct = '?'
        # a run may have removed or installed Office, so look again at what "Choose for me" means now
        try {
            $this.Owned = [OwnedOffice]::Read($this.Ctx.WorkDir)
            $first = $this.N['ProductBox'].Items[0]
            if ($null -ne $first) { $first.Content = [WpfView]::AutoLabel($this.Owned) }
        }
        catch { }
        $this.SenseOffice()
        $this.UpdateTaskbar('None', 0.0)
        $this.SyncHome()
        $this.ShowResume()
    }

    [void] ShowRun([RunModel]$m) {
        $this.Page = 'run'
        $this.Vis('HomePage', $false)
        $this.Vis('RunPage', $true)
        $this.Win.Title = 'OfficeRescue - ' + $m.Title
        $this.LogShown = 0
        $this.CauseCount = 0
        $this.BeatAt = [datetime]::MinValue
        $this.BeatTone = ''
        $this.BarValue = -1.0
        $this.N['LogBox'].Clear()
        $this.N['StepsPanel'].Children.Clear()
        $this.N['CausesPanel'].Children.Clear()
        $this.N['FindingsPanel'].Children.Clear()
        $this.N['FixList'].Children.Clear()
        $this.FixBoxes = @{}
        $this.OffersModel = $null
        $this.OffersCount = -1
        $this.Vis('FixCard', $false)
        $this.Vis('PlanCard', $false)
        $this.Vis('ChoiceCard', $false)
        $this.N['LogExpander'].IsExpanded = $false
        $this.N['CopyBtn'].Content = 'Copy summary'
        $this.N['RightScroll'].ScrollToTop()
        $now = [datetime]::Now
        $this.RenderLive($m, $now)
        $this.RenderButtons($m)
    }

    [void] Render([RunModel]$m, [datetime]$now) {
        if ($this.Page -ne 'run') { return }
        if ($m.DirtySteps) { $this.RenderSteps($m); $m.DirtySteps = $false }
        if ($m.DirtyCauses) { $this.RenderCauses($m); $m.DirtyCauses = $false }
        if ($m.DirtyFindings) { $this.RenderFindings($m); $m.DirtyFindings = $false }
        if ($m.DirtyLog) { $this.RenderLog($m); $m.DirtyLog = $false }
        $this.RenderOffers($m)
        $m.DirtyOffers = $false
        $m.DirtyHeader = $false
        $this.RenderPlan($m)
        if ($m.DirtyChoices) { $this.RenderChoices($m); $m.DirtyChoices = $false }
        $this.RenderButtons($m)
        $this.RenderLive($m, $now)
        $this.RenderNow($m, $now)
    }

    # once a second
    [void] Clock([RunModel]$m, [datetime]$now) {
        if ($this.Page -ne 'run') { return }
        $this.RenderLive($m, $now)
        $this.RenderNow($m, $now)
    }

    # every tick: the trace on the run page, the choices on the home page
    [void] Beat([RunModel]$m, [datetime]$now) {
        if ($this.Page -eq 'home') { $this.SyncHome(); return }
        if ($this.Page -ne 'run') { return }
        $live = $m.Live($now)
        $dt = 0.0
        if ($this.BeatAt -gt [datetime]::MinValue) { $dt = ($now - $this.BeatAt).TotalSeconds }
        $this.BeatAt = $now
        if ($dt -gt 0.5) { $dt = 0.5 }
        $this.BeatPhase = $this.BeatPhase + ($dt * $live.Speed * 0.9)
        $pts = [Heartbeat]::Points($this.BeatPhase, $live.Amplitude, 200.0, 56.0, 100)
        $line = $this.N['BeatLine']
        $line.Points = [WpfKit]::PointsFrom($pts)
        if ($this.BeatTone -ne $live.Tone) {
            $this.BeatTone = $live.Tone
            $line.Stroke = [WpfKit]::Brush([WpfKit]::Tone($live.Tone, 'ink'))
        }
    }

    # The plain four-argument MessageBox: Windows puts it in front of the active window by itself.
    [bool] Confirm([string]$title, [string]$text, [string]$yes, [string]$no) {
        $mb = [WpfKit]::TypeOf('System.Windows.MessageBox')
        $body = $text + [Environment]::NewLine + [Environment]::NewLine + 'Yes = ' + $yes + '      No = ' + $no
        $r = $mb::Show($body, $title, 'YesNo', 'Question')
        return ([string]$r -eq 'Yes')
    }

    [void] Notify([string]$title, [string]$text) {
        $mb = [WpfKit]::TypeOf('System.Windows.MessageBox')
        [void]$mb::Show($text, $title, 'OK', 'Information')
    }

    [void] CloseWindow() {
        if ($null -ne $this.Win) { $this.Win.Close() }
    }

    # drawing the run page

    hidden [void] UpdateTaskbar([string]$state, [double]$value) {
        if ($null -eq $this.Taskbar) { return }
        try {
            $this.Taskbar.ProgressState = $state
            $this.Taskbar.ProgressValue = $value
        }
        catch { $this.Taskbar = $null }
    }

    hidden [void] RenderLive([RunModel]$m, [datetime]$now) {
        $live = $m.Live($now)
        $ink = [WpfKit]::Tone($live.Tone, 'ink')
        $this.N['Banner'].Background = [WpfKit]::Brush([WpfKit]::Tone($live.Tone, 'bg'))
        $this.SetText('LiveHead', $live.Headline)
        $this.Paint('LiveHead', $ink)
        $this.SetText('LiveDetail', $live.Detail)

        $title = ''
        $sub = ''
        if ($m.Finished) {
            switch ($m.Outcome) {
                'ok' {
                    $title = 'All done'
                    if ($m.Action -eq 'Diagnose' -or $m.Action -eq 'ScanTemplate') { $title = 'Check finished' }
                    if ($m.Preview) { $title = 'Preview finished' }
                    $sub = $m.Message
                }
                'restart' { $title = 'Almost done: Windows must restart'; $sub = $m.Message }
                'cancelled' { $title = 'Stopped'; $sub = $m.Message }
                'crashed' { $title = 'The engine stopped unexpectedly'; $sub = $m.Message }
                default {
                    $title = 'It did not finish'
                    if ($m.Preview) { $title = 'Preview: a real run would stop here' }
                    $sub = $m.Message
                }
            }
        }
        else {
            $title = $m.Title
            if ($m.Demo) { $title = $title + ' (demo)' }
            $step = $m.StepOf()
            if ($m.PhaseTitle.Length -gt 0) {
                $sub = $m.PhaseTitle
                if ($step.Length -gt 0) { $sub = $step + ': ' + $sub }
                if ($m.PhaseNote.Length -gt 0) { $sub = $sub + ' - ' + $m.PhaseNote }
            }
            else { $sub = 'Starting up...' }
        }
        $this.SetText('BannerTitle', $title)
        $this.SetText('BannerSub', $sub)
        $this.Vis('BannerSub', ($sub.Length -gt 0))
    }

    hidden [void] RenderNow([RunModel]$m, [datetime]$now) {
        $live = $m.Live($now)
        $this.SetText('TileElapsed', [Fmt]::Dur($m.ElapsedSeconds($now)))
        $data = '-'
        $speed = '-'
        if ($m.HasPulse -and $m.PulseBytes -gt 0) { $data = [Fmt]::Bytes($m.PulseBytes) }
        if ($m.HasPulse -and $m.PulseRate -gt 0 -and (-not $m.Finished)) { $speed = [Fmt]::Bytes($m.PulseRate) + '/s' }
        $this.SetText('TileData', $data)
        $this.SetText('TileSpeed', $speed)
        $sign = '-'
        if (-not $m.Finished) {
            $age = $m.SilenceSeconds($now)
            if ($m.HasPulse) { $age = $m.IdleNow($now) }
            if ($age -lt 5) { $sign = 'just now' } else { $sign = [Fmt]::Dur($age) + ' ago' }
        }
        $this.SetText('TileSign', $sign)

        $now1 = ''
        if ($m.Finished) { $now1 = 'Finished after ' + [Fmt]::Dur($m.ElapsedSeconds($now)) + '.' }
        elseif ($m.HasPulse) {
            $now1 = $m.PulseLabel
            if ($m.PulseText.Length -gt 0) { $now1 = $now1 + ': ' + $m.PulseText }
        }
        elseif ($m.ProgressText.Length -gt 0) {
            $now1 = $m.ProgressText
            # a total of 100 is a percentage, and the text already says it
            if ($m.ProgressTotal -gt 0 -and $m.ProgressTotal -ne 100) { $now1 = $now1 + '  (' + [string][int]$m.ProgressDone + ' of ' + [string][int]$m.ProgressTotal + ')' }
        }
        elseif ($m.PhaseTitle.Length -gt 0) { $now1 = $m.PhaseTitle }
        else { $now1 = 'Starting up...' }
        $this.SetText('NowText', $now1)

        $bar = $this.N['NowBar']
        $value = -1.0
        if ($m.Finished) {
            if ($m.Ok) { $value = 100.0 } else { $value = 0.0 }
        }
        elseif ($m.ProgressTotal -gt 0 -and (-not $m.HasPulse)) {
            $value = [Math]::Min(100.0, (100.0 * $m.ProgressDone / $m.ProgressTotal))
        }
        elseif ($m.PhaseId -eq 'download' -and $m.HasPulse -and $m.PulseBytes -gt 0) {
            $value = [Math]::Min(99.0, (100.0 * $m.PulseBytes / $m.ExpectedDownloadBytes()))
        }
        elseif (@('stalled', 'quiet', 'silent', 'stopping') -contains $live.Key) {
            $value = [Math]::Max(0.0, $this.BarValue)
            if ($value -lt 0) { $value = 0.0 }
        }
        if ($value -lt 0) {
            if (-not $bar.IsIndeterminate) { $bar.IsIndeterminate = $true }
        }
        else {
            if ($bar.IsIndeterminate) { $bar.IsIndeterminate = $false }
            $bar.Value = $value
            $this.BarValue = $value
        }
        $bar.Foreground = [WpfKit]::Brush([WpfKit]::Tone($live.Tone, 'ink'))

        $hint = ''
        if ($m.Finished) { $hint = $m.Next() } else { $hint = $m.Hint($now) }
        $this.SetText('HintText', $hint)

        if ($m.Finished) {
            if ($m.Ok) { $this.UpdateTaskbar('None', 0.0) } else { $this.UpdateTaskbar('Error', 1.0) }
        }
        elseif ($live.Tone -eq 'bad') { $this.UpdateTaskbar('Error', 1.0) }
        elseif ($live.Tone -eq 'warn') { $this.UpdateTaskbar('Paused', 1.0) }
        elseif ($value -ge 0) { $this.UpdateTaskbar('Normal', ($value / 100.0)) }
        else { $this.UpdateTaskbar('Indeterminate', 0.0) }
    }

    # What the person's options did, one line each.
    hidden [void] RenderChoices([RunModel]$m) {
        if ($m.Choices.Count -eq 0) { $this.Vis('ChoiceCard', $false); return }
        $lines = [System.Collections.Generic.List[string]]::new()
        foreach ($c in $m.Choices) { $lines.Add('- ' + $c) }
        $this.SetText('ChoiceText', ($lines.ToArray() -join ([Environment]::NewLine + [Environment]::NewLine)))
        $this.Vis('ChoiceCard', $true)
    }

    hidden [void] RenderPlan([RunModel]$m) {
        if ($m.Product.Length -eq 0) { $this.Vis('PlanCard', $false); return }
        $lines = [System.Collections.Generic.List[string]]::new()
        $lines.Add('Product: ' + $m.Product)
        if ($m.AppsText.Length -gt 0) { $lines.Add('Apps: ' + $m.AppsText) }
        if ($m.Language.Length -gt 0) { $lines.Add('Language: ' + $m.Language) }
        if ($m.Edition.Length -gt 0) { $lines.Add('Version: ' + $m.Edition + '-bit') }
        if ($m.Channel.Length -gt 0) { $lines.Add('Update channel: ' + $m.Channel) }
        $this.SetText('PlanText', ($lines.ToArray() -join [Environment]::NewLine))
        $this.Vis('PlanCard', $true)
    }

    hidden [void] RenderSteps([RunModel]$m) {
        $panel = $this.N['StepsPanel']
        $panel.Children.Clear()
        foreach ($s in $m.Steps) {
            $row = [WpfKit]::Parse([GuiXaml]::StepRow($s.State))
            $texts = $row.Children[1].Children
            $texts[0].Text = $s.Title
            if ($s.Note.Length -gt 0) { $texts[1].Text = $s.Note } else { $texts[1].Visibility = 'Collapsed' }
            [void]$panel.Children.Add($row)
        }
    }

    hidden [void] RenderCauses([RunModel]$m) {
        $panel = $this.N['CausesPanel']
        $panel.Children.Clear()
        foreach ($c in $m.Causes) {
            $card = [WpfKit]::Parse([GuiXaml]::CauseCard())
            $kids = $card.Child.Children
            $kids[0].Text = 'CAUSE - ' + $c.StrengthText().ToUpper()
            $kids[1].Text = $c.Title
            if ($c.Detail.Length -gt 0) { $kids[2].Text = $c.Detail } else { $kids[2].Visibility = 'Collapsed' }
            if ($c.Fix.Length -gt 0) { $kids[3].Text = 'What to do: ' + $c.Fix } else { $kids[3].Visibility = 'Collapsed' }
            $extra = ''
            if ($c.Restart) { $extra = 'Restart Windows first. ' }
            if ($c.NoRetry) { $extra = $extra + 'Running it again will not help until this is fixed.' }
            $extra = $extra.Trim()
            if ($extra.Length -gt 0) { $kids[4].Text = $extra } else { $kids[4].Visibility = 'Collapsed' }
            [void]$panel.Children.Add($card)
        }
        if ($m.Causes.Count -gt $this.CauseCount) { $this.N['RightScroll'].ScrollToTop() }
        $this.CauseCount = $m.Causes.Count
    }

    # The "can fix" list: shown when a check or a run has ended and the engine offered repairs.
    hidden [void] RenderOffers([RunModel]$m) {
        $show = ($m.Finished -and $m.Offers.Count -gt 0 -and $m.Action -ne 'Repair')
        if (-not $show) { $this.Vis('FixCard', $false); return }
        if ([object]::ReferenceEquals($this.OffersModel, $m) -and $this.OffersCount -eq $m.Offers.Count -and -not $m.DirtyOffers) { return }
        $this.OffersModel = $m
        $this.OffersCount = $m.Offers.Count
        $list = $this.N['FixList']
        $list.Children.Clear()
        $this.FixBoxes = @{}
        foreach ($r in $m.Offers) {
            $cb = [WpfKit]::Parse([GuiXaml]::FixRow())
            $texts = $cb.Content.Children
            $texts[0].Text = $r.Title
            $texts[1].Text = $r.What
            $meta = [System.Collections.Generic.List[string]]::new()
            if ($r.Reason) { $meta.Add('For: ' + $r.Reason + '.') }
            $meta.Add('Takes ' + $r.Time + '.')
            if ($r.Restart) { $meta.Add('May need a restart.') }
            if ($r.Internet) { $meta.Add('Needs the internet.') }
            if ($r.Caution) { $meta.Add($r.Caution) }
            $texts[2].Text = ($meta.ToArray() -join ' ')
            $cb.IsChecked = $r.Ticked
            $self = $this
            $h = { param($sender, $e) try { $self.UpdateFixNote() } catch { $self.Fault($_.Exception.Message) } }.GetNewClosure()
            $cb.Add_Checked($h)
            $cb.Add_Unchecked($h)
            $this.FixBoxes[$r.Id] = $cb
            [void]$list.Children.Add($cb)
        }
        $this.SetText('FixIntro', 'Tick what you want fixed. Nothing changes until you press the button below.')
        if ($m.Demo) { $this.SetText('FixIntro', 'This is a demo: pressing the button plays a scripted repair. Nothing on this PC is changed.') }
        $this.Vis('FixCard', $true)
        $this.UpdateFixNote()
    }

    [void] UpdateFixNote() {
        $m = $this.Ctl.Model
        $minutes = 0
        $count = 0
        $restart = $false
        foreach ($r in $m.Offers) {
            $cb = $this.FixBoxes[$r.Id]
            if ($null -eq $cb -or $cb.IsChecked -ne $true) { continue }
            $count++
            $minutes += $r.Minutes
            if ($r.Restart) { $restart = $true }
        }
        $t = 'Nothing is ticked yet.'
        if ($count -gt 0) {
            $t = [string]$count + ' ticked: '
            if ($minutes -le 2) { $t = $t + 'about a minute.' } else { $t = $t + 'up to about ' + [string]$minutes + ' minutes.' }
            if ($restart) { $t = $t + ' Windows may need a restart at the end (OfficeRescue asks first).' }
        }
        $this.SetText('FixNote', $t)
        $this.N['FixBtn'].IsEnabled = ($count -gt 0)
    }

    # What each repair did, after a repair run.
    hidden [void] RenderFixes([RunModel]$m) {
        $panel = $this.N['FindingsPanel']
        $panel.Children.Clear()
        if ($m.Fixes.Count -eq 0) { return }
        $head = New-Object System.Windows.Controls.TextBlock
        $head.Text = 'What was done'
        $head.Style = $this.Win.FindResource('H2')
        [void]$panel.Children.Add($head)
        foreach ($x in $m.Fixes) {
            $card = [WpfKit]::Parse([GuiXaml]::FindingCard($x.Tone()))
            $kids = $card.Child.Children
            $kids[0].Text = $x.Label() + ': ' + $x.Title
            if ($x.Message.Length -gt 0) { $kids[1].Text = $x.Message } else { $kids[1].Visibility = 'Collapsed' }
            if ($x.Restart -and $x.State -ne 'skipped') { $kids[2].Text = 'Restart Windows to finish this one.' } else { $kids[2].Visibility = 'Collapsed' }
            [void]$panel.Children.Add($card)
        }
    }

    hidden [void] RenderFindings([RunModel]$m) {
        if ($m.Action -eq 'Repair') { $this.RenderFixes($m); return }
        $panel = $this.N['FindingsPanel']
        $panel.Children.Clear()
        if ($m.Findings.Count -eq 0 -and (-not $m.HasCounts)) { return }
        $head = New-Object System.Windows.Controls.TextBlock
        $head.Text = 'What was found'
        $head.Style = $this.Win.FindResource('H2')
        [void]$panel.Children.Add($head)
        foreach ($sev in @('Critical', 'Fail', 'Warn', 'Info', 'Pass')) {
            foreach ($f in $m.Findings) {
                if ($f.Severity -ne $sev) { continue }
                $tone = 'info'
                if ($sev -eq 'Critical' -or $sev -eq 'Fail') { $tone = 'bad' }
                elseif ($sev -eq 'Warn') { $tone = 'warn' }
                $card = [WpfKit]::Parse([GuiXaml]::FindingCard($tone))
                $kids = $card.Child.Children
                $title = $f.Title
                if ($f.Blocking) { $title = 'Stops the install: ' + $title }
                $kids[0].Text = $title
                if ($f.Detail.Length -gt 0) { $kids[1].Text = $f.Detail } else { $kids[1].Visibility = 'Collapsed' }
                if ($f.Fix.Length -gt 0) { $kids[2].Text = 'What to do: ' + $f.Fix } else { $kids[2].Visibility = 'Collapsed' }
                [void]$panel.Children.Add($card)
            }
        }
        if ($m.HasCounts) {
            $note = New-Object System.Windows.Controls.TextBlock
            $note.Text = [string]$m.CountPass + ' checks passed, ' + [string]$m.CountWarn + ' warnings, ' + [string]($m.CountFail + $m.CountCritical) + ' failures. The report lists every check.'
            $note.Style = $this.Win.FindResource('Small')
            $note.Margin = (New-Object System.Windows.Thickness(0, 0, 0, 12))
            [void]$panel.Children.Add($note)
        }
        else {
            $gap = New-Object System.Windows.Controls.Border
            $gap.Height = 4
            [void]$panel.Children.Add($gap)
        }
    }

    hidden [void] RenderLog([RunModel]$m) {
        $new = $m.LogSeq - $this.LogShown
        if ($new -le 0) { return }
        $take = [Math]::Min($new, $m.Log.Count)
        $rows = $m.LogTail($take)
        $sb = [System.Text.StringBuilder]::new()
        foreach ($r in $rows) {
            $mark = '   '
            switch ($r.Level) {
                'ok' { $mark = 'OK ' }
                'warn' { $mark = '!  ' }
                'fail' { $mark = 'X  ' }
                'step' { $mark = '>> ' }
                'head' { $mark = '== ' }
                'raw' { $mark = '?  ' }
            }
            [void]$sb.Append($mark)
            [void]$sb.AppendLine($r.Text)
        }
        $this.LogShown = $m.LogSeq
        $box = $this.N['LogBox']
        if ($box.LineCount -gt 6000) {
            $t = [string]$box.Text
            $box.Text = $t.Substring([int]($t.Length / 2))
        }
        $box.AppendText($sb.ToString())
        if ($this.N['LogExpander'].IsExpanded) { $box.ScrollToEnd() }
    }

    hidden [void] RenderButtons([RunModel]$m) {
        $fin = $m.Finished
        $this.Vis('StopBtn', (-not $fin))
        $stop = $this.N['StopBtn']
        if ($m.CancelAsked) { $stop.IsEnabled = $false; $stop.Content = 'Stopping...' }
        else { $stop.IsEnabled = $true; $stop.Content = 'Stop' }
        $hasReport = ($m.ReportTxt.Length -gt 0)
        $this.Vis('ReportBtn', ($fin -and $hasReport))
        $this.Vis('FolderBtn', ($fin -and ($hasReport -or $m.OutDir.Length -gt 0)))
        $this.Vis('CopyBtn', $fin)
        $this.Vis('RestartBtn', ($fin -and $m.NeedsRestart() -and -not $m.Demo))
        $again = ($fin -and ($m.Outcome -ne 'ok') -and ($m.Outcome -ne 'restart') -and (-not $m.CauseForbidsRetry()) -and $m.Action -ne 'Repair')
        $this.Vis('AgainBtn', $again)
        $this.Vis('ForceBtn', ($fin -and $m.Outcome -eq 'failed' -and $m.HasBlockingFinding()))
        $next = $m.NextAction()
        # while Windows must restart, the restart is the next step; the window says what follows when it opens again
        $nextOn = ($fin -and $next.Length -gt 0 -and -not $m.NeedsRestart())
        $this.Vis('NextBtn', $nextOn)
        if ($nextOn) {
            $label = 'Next: Fix Office for me'
            if ($next -eq 'Install') { $label = 'Next: Install Office' }
            if ($this.N['NextBtn'].Content -ne $label) { $this.N['NextBtn'].Content = $label }
        }
        $style = 'BtnPrimary'
        if ($nextOn) { $style = 'BtnGhost' }
        if ($style -ne $this.BackStyle) {
            $this.BackStyle = $style
            $this.N['BackBtn'].Style = $this.Win.FindResource($style)
        }
        $this.Vis('BackBtn', $fin)
    }

    # used by GuiCheck

    # Draws the visible page to a PNG file; returns '' or the error text.
    [string] Snapshot([string]$path, [double]$width, [double]$height) {
        try {
            $root = $this.Win.Content
            $size = New-Object System.Windows.Size($width, $height)
            $root.Measure($size)
            $root.Arrange((New-Object System.Windows.Rect(0, 0, $width, $height)))
            $root.UpdateLayout()
            $fmt = [WpfKit]::TypeOf('System.Windows.Media.PixelFormats')
            $rtb = New-Object System.Windows.Media.Imaging.RenderTargetBitmap([int]$width, [int]$height, 96, 96, $fmt::Pbgra32)
            $rtb.Render($root)
            $enc = New-Object System.Windows.Media.Imaging.PngBitmapEncoder
            $frame = [WpfKit]::TypeOf('System.Windows.Media.Imaging.BitmapFrame')
            $enc.Frames.Add($frame::Create($rtb))
            $fs = [System.IO.File]::Create($path)
            try { $enc.Save($fs) } finally { $fs.Dispose() }
            return ''
        }
        catch { return $_.Exception.Message }
        return ''   # not reached; keeps every code path returning
    }
}
