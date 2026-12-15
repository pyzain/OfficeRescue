class OfficeApp {
    [string] $Key
    [string] $Label
    [string[]] $OdtIds
    [string] $Exe
    [string] $Group
    [string] $Note

    OfficeApp([string]$key, [string]$label, [string[]]$odtIds, [string]$exe, [string]$group, [string]$note) {
        $this.Key = $key
        $this.Label = $label
        $this.OdtIds = $odtIds
        $this.Exe = $exe
        $this.Group = $group
        $this.Note = $note
    }
}

# Every app a person can ask for. OdtIds are the ExcludeApp ids of Microsoft's Office Deployment Tool
# (learn.microsoft.com, "Configuration options for the Office Deployment Tool"); Exe is what the final check looks for.
class AppCatalog {
    static [object] $Cache = $null

    static [OfficeApp[]] All() {
        if ($null -eq [AppCatalog]::Cache) {
            $l = [System.Collections.Generic.List[OfficeApp]]::new()
            $l.Add([OfficeApp]::new('Word', 'Word', [string[]]@('Word'), 'WINWORD.EXE', 'Core', ''))
            $l.Add([OfficeApp]::new('Excel', 'Excel', [string[]]@('Excel'), 'EXCEL.EXE', 'Core', ''))
            $l.Add([OfficeApp]::new('PowerPoint', 'PowerPoint', [string[]]@('PowerPoint'), 'POWERPNT.EXE', 'Core', ''))
            $l.Add([OfficeApp]::new('Outlook', 'Outlook (classic)', [string[]]@('Outlook'), 'OUTLOOK.EXE', 'More', ''))
            $l.Add([OfficeApp]::new('OneNote', 'OneNote', [string[]]@('OneNote'), 'ONENOTE.EXE', 'More', ''))
            $l.Add([OfficeApp]::new('Access', 'Access', [string[]]@('Access'), 'MSACCESS.EXE', 'More', 'Windows only.'))
            $l.Add([OfficeApp]::new('Publisher', 'Publisher', [string[]]@('Publisher'), 'MSPUB.EXE', 'More', 'Microsoft ended support for Publisher in October 2026; newer builds may no longer include it.'))
            $l.Add([OfficeApp]::new('OneDrive', 'OneDrive sync', [string[]]@('OneDrive', 'Groove'), '', 'Extras', 'The OneDrive sync client of the Office package.'))
            $l.Add([OfficeApp]::new('Teams', 'Teams', [string[]]@('Teams'), '', 'Extras', ''))
            $l.Add([OfficeApp]::new('Lync', 'Skype for Business', [string[]]@('Lync'), 'lync.exe', 'Extras', 'Only needed by some employers.'))
            [AppCatalog]::Cache = $l
        }
        return [OfficeApp[]]([AppCatalog]::Cache.ToArray())
    }

    static [OfficeApp] Find([string]$text) {
        $t = $text.Trim()
        if ($t -ieq 'Skype' -or $t -ieq 'SkypeForBusiness' -or $t -ieq 'Skype for Business') { $t = 'Lync' }
        foreach ($a in [AppCatalog]::All()) {
            if ($a.Key -ieq $t -or $a.Label -ieq $t) { return $a }
            foreach ($id in $a.OdtIds) { if ($id -ieq $t) { return $a } }
        }
        return $null
    }

    # Executables whose presence proves an app is installed (used by the state reader and the final check).
    static [string[]] Executables() {
        $l = [System.Collections.Generic.List[string]]::new()
        foreach ($a in [AppCatalog]::All()) { if ($a.Exe) { $l.Add($a.Exe) } }
        foreach ($x in @('VISIO.EXE', 'WINPROJ.EXE')) { $l.Add($x) }
        return $l.ToArray()
    }

    static [string] ExeOf([string]$key) {
        if ($key -ieq 'Visio') { return 'VISIO.EXE' }
        if ($key -ieq 'Project') { return 'WINPROJ.EXE' }
        $a = [AppCatalog]::Find($key)
        if ($null -eq $a) { return '' }
        return $a.Exe
    }
}

class OfficeProduct {
    [string] $Key
    [string] $ProductId
    [string] $Label
    [string] $Family       # '365' | '2024' | '2021' | '2019'  (Excel feature level of the product)
    [string] $Licensing    # Subscription | Retail | Volume
    [string] $Channel
    [bool] $Verified
    [string] $Note
    [string] $Group = ''
    [string[]] $Includes = @()   # apps known to be in the product; empty = not known, so nothing is assumed
    [bool] $Standalone = $false  # a single app (Word 2024 alone, for example)

    OfficeProduct([string]$key, [string]$productId, [string]$label, [string]$family, [string]$licensing, [string]$channel, [bool]$verified, [string]$note) {
        $this.Key = $key
        $this.ProductId = $productId
        $this.Label = $label
        $this.Family = $family
        $this.Licensing = $licensing
        $this.Channel = $channel
        $this.Verified = $verified
        $this.Note = $note
    }

    # 1 = in the product, 0 = not in it, -1 = not known
    [int] Has([string]$app) {
        if ($this.Includes.Length -eq 0) { return -1 }
        foreach ($i in $this.Includes) { if ($i -ieq $app) { return 1 } }
        return 0
    }
}

class Catalog {
    static [object] $Cache = $null

    # Excel feature levels, oldest to newest.
    static [int] LevelRank([string]$level) {
        switch ($level) {
            '2007' { return 0 }
            '2010' { return 1 }
            '2013' { return 2 }
            '2016' { return 3 }
            '2019' { return 4 }
            '2021' { return 5 }
            '2024' { return 6 }
            '365' { return 7 }
        }
        return 0
    }

    hidden static [OfficeProduct] Make([string]$key, [string]$id, [string]$label, [string]$family, [string]$lic, [string]$group, [bool]$verified, [string]$note, [string[]]$includes) {
        $channel = 'Current'
        if ($lic -eq 'Volume') { $channel = 'PerpetualVL' + $family }
        $p = [OfficeProduct]::new($key, $id, $label, $family, $lic, $channel, $verified, $note)
        $p.Group = $group
        $p.Includes = $includes
        return $p
    }

    static [OfficeProduct[]] All() {
        if ($null -eq [Catalog]::Cache) {
            $c = [System.Collections.Generic.List[OfficeProduct]]::new()
            $none = [string[]]@()
            $home3 = [string[]]@('Word', 'Excel', 'PowerPoint', 'OneNote')
            $homeBiz = [string[]]@('Word', 'Excel', 'PowerPoint', 'OneNote', 'Outlook')
            $c.Add([Catalog]::Make('M365-Home', 'O365HomePremRetail', 'Microsoft 365 Family / Personal (subscription)', '365', 'Subscription', 'Microsoft 365 (subscription)', $true, 'Windows 10 and 11. Every Excel function.', $none))
            $c.Add([Catalog]::Make('M365-Business', 'O365BusinessRetail', 'Microsoft 365 Apps for business (subscription)', '365', 'Subscription', 'Microsoft 365 (subscription)', $true, '', $none))
            $c.Add([Catalog]::Make('M365-Enterprise', 'O365ProPlusRetail', 'Microsoft 365 Apps for enterprise (subscription)', '365', 'Subscription', 'Microsoft 365 (subscription)', $true, '', $none))
            $c.Add([Catalog]::Make('M365-Business-NoTeams-EEA', 'O365BusinessEEANoTeamsRetail', 'Microsoft 365 Apps for business, without Teams (EEA)', '365', 'Subscription', 'Microsoft 365 (subscription)', $true, 'For the European Economic Area, where Teams is sold separately.', $none))
            $c.Add([Catalog]::Make('M365-Enterprise-NoTeams-EEA', 'O365ProPlusEEANoTeamsRetail', 'Microsoft 365 Apps for enterprise, without Teams (EEA)', '365', 'Subscription', 'Microsoft 365 (subscription)', $true, 'For the European Economic Area, where Teams is sold separately.', $none))

            $c.Add([Catalog]::Make('2024-Home', 'Home2024Retail', 'Office Home 2024', '2024', 'Retail', 'Office 2024 (one-time purchase)', $true, '', $home3))
            $c.Add([Catalog]::Make('2024-HomeBusiness', 'HomeBusiness2024Retail', 'Office Home & Business 2024', '2024', 'Retail', 'Office 2024 (one-time purchase)', $true, '', $homeBiz))
            $c.Add([Catalog]::Make('2024-Pro', 'Professional2024Retail', 'Office Professional 2024', '2024', 'Retail', 'Office 2024 (one-time purchase)', $true, '', $none))
            $c.Add([Catalog]::Make('2024-ProPlus', 'ProPlus2024Retail', 'Office Professional Plus 2024 (retail)', '2024', 'Retail', 'Office 2024 (one-time purchase)', $true, '', $none))
            foreach ($app in @('Word', 'Excel', 'PowerPoint', 'Outlook', 'Access')) {
                $one = [Catalog]::Make(('2024-' + $app), ($app + '2024Retail'), ($app + ' 2024 (single app)'), '2024', 'Retail', 'Single apps 2024', $true, '', [string[]]@($app))
                $one.Standalone = $true
                $c.Add($one)
            }
            $c.Add([Catalog]::Make('2024-LTSC-ProPlus', 'ProPlus2024Volume', 'Office LTSC Professional Plus 2024 (volume)', '2024', 'Volume', 'Office LTSC 2024 (volume licence)', $true, 'Volume licensing product.', $none))
            $c.Add([Catalog]::Make('2024-LTSC-Standard', 'Standard2024Volume', 'Office LTSC Standard 2024 (volume)', '2024', 'Volume', 'Office LTSC 2024 (volume licence)', $true, 'Volume licensing product.', $none))

            $c.Add([Catalog]::Make('2021-Home', 'HomeStudent2021Retail', 'Office Home & Student 2021', '2021', 'Retail', 'Office 2021 (one-time purchase)', $true, '', $home3))
            $c.Add([Catalog]::Make('2021-HomeBusiness', 'HomeBusiness2021Retail', 'Office Home & Business 2021', '2021', 'Retail', 'Office 2021 (one-time purchase)', $true, '', $homeBiz))
            $c.Add([Catalog]::Make('2021-Pro', 'Professional2021Retail', 'Office Professional 2021', '2021', 'Retail', 'Office 2021 (one-time purchase)', $true, '', $none))
            $c.Add([Catalog]::Make('2021-ProPlus', 'ProPlus2021Retail', 'Office Professional Plus 2021 (retail)', '2021', 'Retail', 'Office 2021 (one-time purchase)', $true, '', $none))
            $c.Add([Catalog]::Make('2021-Personal', 'Personal2021Retail', 'Office Personal 2021', '2021', 'Retail', 'Office 2021 (one-time purchase)', $true, '', $none))
            foreach ($app in @('Word', 'Excel', 'PowerPoint', 'Outlook', 'Access', 'Publisher')) {
                $one = [Catalog]::Make(('2021-' + $app), ($app + '2021Retail'), ($app + ' 2021 (single app)'), '2021', 'Retail', 'Single apps 2021', $true, '', [string[]]@($app))
                $one.Standalone = $true
                $c.Add($one)
            }
            $c.Add([Catalog]::Make('2021-LTSC-ProPlus', 'ProPlus2021Volume', 'Office LTSC Professional Plus 2021 (volume)', '2021', 'Volume', 'Office LTSC 2021 (volume licence)', $true, 'Volume licensing product.', $none))
            $c.Add([Catalog]::Make('2021-LTSC-Standard', 'Standard2021Volume', 'Office LTSC Standard 2021 (volume)', '2021', 'Volume', 'Office LTSC 2021 (volume licence)', $true, 'Volume licensing product.', $none))

            $old = 'Not recommended: no XLOOKUP / dynamic arrays, and support ended on 14 Oct 2025.'
            $c.Add([Catalog]::Make('2019-HomeBusiness', 'HomeBusiness2019Retail', 'Office Home & Business 2019', '2019', 'Retail', 'Office 2019 (not recommended)', $false, $old, $none))
            $c.Add([Catalog]::Make('2019-Pro', 'Professional2019Retail', 'Office Professional 2019', '2019', 'Retail', 'Office 2019 (not recommended)', $false, $old, $none))
            $c.Add([Catalog]::Make('2019-LTSC-ProPlus', 'ProPlus2019Volume', 'Office Professional Plus 2019 (volume)', '2019', 'Volume', 'Office 2019 (not recommended)', $false, $old, $none))
            [Catalog]::Cache = $c
        }
        return [OfficeProduct[]]([Catalog]::Cache.ToArray())
    }

    # Finds by catalog key or ODT product id. Unknown ids that look like ODT ids are accepted (unverified).
    static [OfficeProduct] Find([string]$keyOrId) {
        if ([string]::IsNullOrWhiteSpace($keyOrId)) { return $null }
        $q = $keyOrId.Trim()
        foreach ($p in [Catalog]::All()) {
            if ($p.Key -ieq $q -or $p.ProductId -ieq $q) { return $p }
        }
        if ($q -match '^[A-Za-z0-9]+(Retail|Volume)$') {
            $family = '365'
            $channel = 'Current'
            $m = [regex]::Match($q, '(2019|2021|2024)')
            if ($m.Success) { $family = $m.Groups[1].Value }
            if ($q -match 'Volume$' -and $m.Success) { $channel = 'PerpetualVL' + $m.Groups[1].Value }
            $lic = 'Retail'
            if ($q -match 'Volume$') { $lic = 'Volume' }
            return [OfficeProduct]::new($q, $q, 'Custom product id ' + $q, $family, $lic, $channel, $false, 'Product id typed by the user; not checked against the catalog.')
        }
        return $null
    }

    # The catalog key of the product someone owns, from Click-to-Run product ids such as
    # 'HomeStudent2021Retail,VisioPro2021Retail,LanguagePack'. Suites count before single apps; add-ons,
    # language packs and ids that are not in the catalog are skipped. '' when nothing fits.
    static [string] Owned([string[]]$ids) {
        if ($null -eq $ids) { return '' }
        foreach ($pass in @('suite', 'single')) {
            foreach ($raw in $ids) {
                $id = ([string]$raw).Trim()
                if ($id.Length -eq 0) { continue }
                foreach ($p in [Catalog]::All()) {
                    if ($p.ProductId -ine $id) { continue }
                    if ($pass -eq 'suite' -and $p.Standalone) { continue }
                    if ($pass -eq 'single' -and -not $p.Standalone) { continue }
                    return $p.Key
                }
            }
        }
        return ''
    }

    # Visio and Project are separate products with their own licence; their ids follow the main product.
    static [string] AddOnId([OfficeProduct]$main, [string]$addOn) {
        if ($null -eq $main) { return '' }
        $name = ''
        if ($addOn -ieq 'Visio') { $name = 'VisioPro' }
        elseif ($addOn -ieq 'Project') { $name = 'ProjectPro' }
        else { return '' }
        if ($main.Family -eq '365') { return $name + 'Retail' }
        if ($main.Family -eq '2019') { return '' }
        if ($main.Licensing -eq 'Volume') { return $name + $main.Family + 'Volume' }
        return $name + $main.Family + 'Retail'
    }
}

class OfficePlan {
    [OfficeProduct] $Product
    [string] $Edition = '64'
    [string] $Channel = 'Current'
    [string] $Language = 'MatchOS'
    [string[]] $KeepApps = @('Word', 'Excel', 'PowerPoint')
    [string[]] $AddOns = @()
    [string] $SourcePath = ''
    [string] $LogPath = ''
    [bool] $UpdatesEnabled = $true
    [bool] $Silent = $false
    [bool] $RemoveMsi = $false
    [int] $OdtBuild = 99999

    # The ExcludeApp ids of the ODT.
    static [string[]] KnownApps() {
        return [string[]]@('Access', 'Excel', 'Groove', 'Lync', 'OneDrive', 'OneNote', 'Outlook', 'PowerPoint', 'Publisher', 'Teams', 'Word')
    }

    static [string[]] CoreApps() { return [string[]]@('Word', 'Excel', 'PowerPoint') }

    # Parses "Word, excel ,OneDrive" into ODT ids. Understands the app names of AppCatalog, 'All' and
    # 'Essentials'; unknown names are dropped.
    static [string[]] ParseApps([string]$text) {
        $keep = [System.Collections.Generic.List[string]]::new()
        if ($null -eq $text) { return $keep.ToArray() }
        foreach ($raw in $text.Split(',')) {
            $t = $raw.Trim()
            if (-not $t) { continue }
            if ($t -ieq 'All') {
                foreach ($k in [OfficePlan]::KnownApps()) { if (-not $keep.Contains($k)) { $keep.Add($k) } }
                continue
            }
            if ($t -ieq 'Essentials') {
                foreach ($k in [OfficePlan]::CoreApps()) { if (-not $keep.Contains($k)) { $keep.Add($k) } }
                continue
            }
            $app = [AppCatalog]::Find($t)
            if ($null -eq $app) { continue }
            foreach ($id in $app.OdtIds) { if (-not $keep.Contains($id)) { $keep.Add($id) } }
        }
        return $keep.ToArray()
    }

    static [string[]] ParseAddOns([string]$text) {
        $l = [System.Collections.Generic.List[string]]::new()
        if ($null -eq $text) { return $l.ToArray() }
        foreach ($raw in $text.Split(',')) {
            $t = $raw.Trim()
            if ($t -ieq 'Visio' -and -not $l.Contains('Visio')) { $l.Add('Visio') }
            if ($t -ieq 'Project' -and -not $l.Contains('Project')) { $l.Add('Project') }
        }
        return $l.ToArray()
    }

    # Friendly names of the apps that will be installed (OneDrive/Groove count once).
    [string[]] AppLabels() {
        $l = [System.Collections.Generic.List[string]]::new()
        foreach ($a in [AppCatalog]::All()) {
            $has = $false
            foreach ($id in $a.OdtIds) { if ($this.KeepApps -contains $id) { $has = $true } }
            if ($has) { $l.Add($a.Label) }
        }
        foreach ($x in $this.AddOns) { $l.Add($x) }
        return $l.ToArray()
    }

    [string[]] ExcludedApps() {
        $list = [System.Collections.Generic.List[string]]::new()
        if ($null -ne $this.Product -and $this.Product.Standalone) { return $list.ToArray() }
        foreach ($a in [OfficePlan]::KnownApps()) {
            if (-not ($this.KeepApps -contains $a)) { $list.Add($a) }
        }
        if ($this.OdtBuild -ge 17000) {
            foreach ($a in @('OutlookForWindows', 'Bing')) {
                if (-not ($this.KeepApps -contains $a)) { $list.Add($a) }
            }
        }
        return $list.ToArray()
    }

    static [bool] IsLanguageId([string]$t) { return ($t -match '^(MatchOS|[A-Za-z]{2,3}(-[A-Za-z0-9]{2,8}){0,2})$') }

    [string[]] Languages() {
        $l = [System.Collections.Generic.List[string]]::new()
        foreach ($raw in $this.Language.Split(',')) {
            $t = $raw.Trim()
            if ([OfficePlan]::IsLanguageId($t) -and -not $l.Contains($t)) { $l.Add($t) }
        }
        if ($l.Count -eq 0) { $l.Add('MatchOS') }
        return $l.ToArray()
    }

    # What was typed but is not a language id (it is left out, so say so instead of silently using another).
    [string[]] IgnoredLanguages() {
        $l = [System.Collections.Generic.List[string]]::new()
        foreach ($raw in $this.Language.Split(',')) {
            $t = $raw.Trim()
            if ($t.Length -gt 0 -and -not [OfficePlan]::IsLanguageId($t)) { $l.Add($t) }
        }
        return $l.ToArray()
    }

    hidden static [System.Xml.XmlElement] El([System.Xml.XmlDocument]$doc, [System.Xml.XmlNode]$parent, [string]$name, [string[]]$attrs) {
        $e = $doc.CreateElement($name)
        for ($i = 0; ($i + 1) -lt $attrs.Length; $i += 2) { $e.SetAttribute($attrs[$i], $attrs[$i + 1]) }
        [void]$parent.AppendChild($e)
        return $e
    }

    hidden static [string] ToXml([System.Xml.XmlDocument]$doc) {
        $sw = [System.IO.StringWriter]::new()
        $settings = [System.Xml.XmlWriterSettings]::new()
        $settings.Indent = $true
        $settings.OmitXmlDeclaration = $true
        $xw = [System.Xml.XmlWriter]::Create($sw, $settings)
        try { $doc.Save($xw) } finally { $xw.Close() }
        return $sw.ToString()
    }

    hidden [void] AddLanguages([System.Xml.XmlDocument]$doc, [System.Xml.XmlNode]$prod) {
        foreach ($lang in $this.Languages()) {
            if ($lang -eq 'MatchOS') { [void][OfficePlan]::El($doc, $prod, 'Language', [string[]]@('ID', 'MatchOS', 'Fallback', 'en-us')) }
            else { [void][OfficePlan]::El($doc, $prod, 'Language', [string[]]@('ID', $lang)) }
        }
    }

    [string] BuildInstallXml() {
        $doc = [System.Xml.XmlDocument]::new()
        $cfg = $doc.CreateElement('Configuration')
        [void]$doc.AppendChild($cfg)
        $addAttrs = [System.Collections.Generic.List[string]]::new()
        foreach ($x in @('OfficeClientEdition', $this.Edition, 'Channel', $this.Channel)) { $addAttrs.Add($x) }
        if ($this.SourcePath) { $addAttrs.Add('SourcePath'); $addAttrs.Add($this.SourcePath) }
        $add = [OfficePlan]::El($doc, $cfg, 'Add', $addAttrs.ToArray())
        $prod = [OfficePlan]::El($doc, $add, 'Product', [string[]]@('ID', $this.Product.ProductId))
        $this.AddLanguages($doc, $prod)
        foreach ($app in $this.ExcludedApps()) { [void][OfficePlan]::El($doc, $prod, 'ExcludeApp', [string[]]@('ID', $app)) }
        foreach ($extra in $this.AddOns) {
            $id = [Catalog]::AddOnId($this.Product, $extra)
            if ($id.Length -eq 0) { continue }
            $ep = [OfficePlan]::El($doc, $add, 'Product', [string[]]@('ID', $id))
            $this.AddLanguages($doc, $ep)
        }
        if ($this.RemoveMsi) { [void][OfficePlan]::El($doc, $cfg, 'RemoveMSI', [string[]]@()) }
        $upd = 'FALSE'
        if ($this.UpdatesEnabled) { $upd = 'TRUE' }
        [void][OfficePlan]::El($doc, $cfg, 'Updates', [string[]]@('Enabled', $upd))
        $level = 'Full'
        if ($this.Silent) { $level = 'None' }
        [void][OfficePlan]::El($doc, $cfg, 'Display', [string[]]@('Level', $level, 'AcceptEULA', 'TRUE'))
        [void][OfficePlan]::El($doc, $cfg, 'Property', [string[]]@('Name', 'FORCEAPPSHUTDOWN', 'Value', 'FALSE'))
        [void][OfficePlan]::El($doc, $cfg, 'Property', [string[]]@('Name', 'PinIconsToTaskbar', 'Value', 'FALSE'))
        if ($this.LogPath) { [void][OfficePlan]::El($doc, $cfg, 'Logging', [string[]]@('Level', 'Standard', 'Path', $this.LogPath)) }
        return [OfficePlan]::ToXml($doc)
    }

    static [string] BuildRemoveXml([string]$logPath) {
        $doc = [System.Xml.XmlDocument]::new()
        $cfg = $doc.CreateElement('Configuration')
        [void]$doc.AppendChild($cfg)
        [void][OfficePlan]::El($doc, $cfg, 'Remove', [string[]]@('All', 'TRUE'))
        [void][OfficePlan]::El($doc, $cfg, 'Display', [string[]]@('Level', 'None', 'AcceptEULA', 'TRUE'))
        [void][OfficePlan]::El($doc, $cfg, 'Property', [string[]]@('Name', 'FORCEAPPSHUTDOWN', 'Value', 'TRUE'))
        if ($logPath) { [void][OfficePlan]::El($doc, $cfg, 'Logging', [string[]]@('Level', 'Standard', 'Path', $logPath)) }
        return [OfficePlan]::ToXml($doc)
    }
}
