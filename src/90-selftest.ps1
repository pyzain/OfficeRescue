class SelfTest {
    static [int] $Passed = 0
    static [int] $Failed = 0
    # path of the running script file; the pipeline tests start a second copy of it
    static [string] $ScriptPath = ''

    static [void] Check([string]$name, [bool]$ok, [string]$detail) {
        if ($ok) {
            [SelfTest]::Passed = [SelfTest]::Passed + 1
            [Ui]::Line('  [pass] ' + $name, 'Green')
        }
        else {
            [SelfTest]::Failed = [SelfTest]::Failed + 1
            [Ui]::Line('  [FAIL] ' + $name + '   ' + $detail, 'Red')
        }
    }

    static [void] Eq([string]$name, [object]$actual, [object]$expected) {
        $ok = ([string]$actual -ceq [string]$expected)
        [SelfTest]::Check($name, $ok, 'expected [' + [string]$expected + '] but got [' + [string]$actual + ']')
    }

    static [void] Has([string]$name, [string]$text, [string]$needle) {
        $ok = (($null -ne $text) -and $text.Contains($needle))
        [SelfTest]::Check($name, $ok, 'missing [' + $needle + '] in [' + [Fmt]::Trunc($text, 200) + ']')
    }

    static [void] Lacks([string]$name, [string]$text, [string]$needle) {
        $ok = (($null -eq $text) -or (-not $text.Contains($needle)))
        [SelfTest]::Check($name, $ok, 'unexpected [' + $needle + '] in [' + [Fmt]::Trunc($text, 200) + ']')
    }

    static [Redactor] NewRedactor() {
        return [Redactor]::new([string[]]@('alice'), [string[]]@('DESKTOP-Q7XK2'))
    }

    # redaction
    static [void] TestRedactor() {
        [Ui]::Step('Redactor')
        $r = [SelfTest]::NewRedactor()
        $t = $r.Redact('mail bob@contoso.com now')
        [SelfTest]::Has('e-mail replaced by a token', $t, '<EMAIL>')
        [SelfTest]::Lacks('e-mail address removed', $t, 'bob@')
        [SelfTest]::Has('SID replaced', $r.Redact('owner S-1-5-21-1111111111-2222222222-3333333333-1001 ok'), '<SID>')
        [SelfTest]::Has('product-key shape replaced', $r.Redact('key AAAAA-BBBBB-CCCCC-DDDDD-EEEEE ok'), '<KEY>')
        [SelfTest]::Has('UNC path replaced', $r.Redact('\\fileserver\share\docs\a.txt'), '\\<SERVER>\<SHARE>')
        [SelfTest]::Eq('profile folder name replaced', $r.Redact('C:\Users\alice\Desktop\x.xlsx'), 'C:\Users\<USER>\Desktop\x.xlsx')
        [SelfTest]::Eq('Public profile is kept', $r.Redact('C:\Users\Public\Documents'), 'C:\Users\Public\Documents')
        [SelfTest]::Eq('user name as a word replaced', $r.Redact('logged on as alice here'), 'logged on as <USER> here')
        [SelfTest]::Eq('user name inside another word kept', $r.Redact('malice'), 'malice')
        [SelfTest]::Eq('computer name replaced', $r.Redact('host DESKTOP-Q7XK2 up'), 'host <HOST> up')
        [SelfTest]::Has('MAC address replaced', $r.Redact('nic 00-1A-2B-3C-4D-5E'), '<MAC>')
        [SelfTest]::Has('credentials inside a URL replaced', $r.Redact('http://joe:secret@proxy.example'), '<CRED>@')
        [SelfTest]::Has('typed values keep IP addresses (level 1)', $r.Redact('gateway 192.168.1.1'), '192.168.1.1')
        $ip = $r.RedactText('dns 192.168.1.20 and 8.8.8.8')
        [SelfTest]::Eq('free text: IPv4 replaced', $ip, 'dns <IP> and <IP>')
        [SelfTest]::Eq('free text: Office build number is not an IP', $r.RedactText('Office 16.0.17328.20162'), 'Office 16.0.17328.20162')
        [SelfTest]::Has('free text: link-local IPv6 replaced', $r.RedactText('addr fe80::1c2d:3e4f'), '<IP6>')
        [SelfTest]::Has('free text: full IPv6 replaced', $r.RedactText('addr 2001:0db8:85a3:0000:0000:8a2e:0370:7334'), '<IP6>')
        [SelfTest]::Eq('empty string stays empty', $r.RedactText(''), '')
        $u = [Environment]::UserName
        if ($u.Length -ge 3 -and $u -ine 'SYSTEM') {
            $own = [Redactor]::new()
            [SelfTest]::Eq('default redactor removes the real user name', $own.Redact('hello ' + $u + ' there'), 'hello <USER> there')
        }
    }

    # formatting helpers
    static [void] TestFormatting() {
        [Ui]::Step('Formatting helpers')
        [SelfTest]::Eq('Bytes: KB', [Fmt]::Bytes(1536), '1.5 KB')
        [SelfTest]::Eq('Bytes: zero', [Fmt]::Bytes(0), '0.0 B')
        [SelfTest]::Eq('Bytes: GB', [Fmt]::Bytes(3221225472), '3.0 GB')
        [SelfTest]::Eq('Bytes: unknown', [Fmt]::Bytes(-1), 'n/a')
        [SelfTest]::Eq('Dur: hours', [Fmt]::Dur(3725), '1h 02m 05s')
        [SelfTest]::Eq('Dur: minutes', [Fmt]::Dur(65), '1m 05s')
        [SelfTest]::Eq('Dur: seconds', [Fmt]::Dur(5), '5s')
        [SelfTest]::Eq('Trunc: long text', [Fmt]::Trunc('abcdefghij', 8), 'abcde...')
        [SelfTest]::Eq('Trunc: short text', [Fmt]::Trunc('abc', 8), 'abc')
        [SelfTest]::Eq('Trunc: line breaks flattened', [Fmt]::Trunc(("a`r`nb"), 8), 'a  b')
    }

    # command-line quoting
    static [void] TestQuoting() {
        [Ui]::Step('Command-line quoting')
        [SelfTest]::Eq('plain argument untouched', [NativeProc]::Quote('abc'), 'abc')
        [SelfTest]::Eq('empty argument', [NativeProc]::Quote(''), '""')
        [SelfTest]::Eq('space gets quotes', [NativeProc]::Quote('a b'), '"a b"')
        [SelfTest]::Eq('backslashes in the middle are literal', [NativeProc]::Quote('C:\Program Files\x'), '"C:\Program Files\x"')
        [SelfTest]::Eq('trailing backslash is doubled', [NativeProc]::Quote('C:\my dir\'), '"C:\my dir\\"')
        [SelfTest]::Eq('embedded quotes are escaped', [NativeProc]::Quote('say "hi"'), '"say \"hi\""')
        [SelfTest]::Eq('JoinArgs', [NativeProc]::JoinArgs([string[]]@('/configure', 'C:\a b\install.xml')), '/configure "C:\a b\install.xml"')
        [SelfTest]::Eq('JoinArgs of nothing', [NativeProc]::JoinArgs([string[]]@()), '')
    }

    # GUIDs and error codes
    static [void] TestCodes() {
        [Ui]::Step('Windows Installer GUIDs and error codes')
        [SelfTest]::Eq('packed GUID -> product code', [PackedGuid]::Unpack('00006109110000000000000000F01FEC'), '{90160000-0011-0000-0000-0000000FF1CE}')
        [SelfTest]::Eq('product code -> packed GUID', [PackedGuid]::Pack('{90160000-0011-0000-0000-0000000FF1CE}'), '00006109110000000000000000F01FEC')
        [SelfTest]::Eq('second packed vector', [PackedGuid]::Pack('{90160000-007E-0000-0000-0000000FF1CE}'), '00006109E70000000000000000F01FEC')
        [SelfTest]::Eq('round trip', [PackedGuid]::Unpack([PackedGuid]::Pack('{90160000-0016-0000-1000-0000000FF1CE}')), '{90160000-0016-0000-1000-0000000FF1CE}')
        [SelfTest]::Eq('junk is rejected', [PackedGuid]::Unpack('XYZ'), '')

        $d = [Hresult]::Describe('30015-25 (2147500037)')
        [SelfTest]::Has('30015-25 names the family', $d, '30015-25')
        [SelfTest]::Has('2147500037 is E_FAIL', $d, 'E_FAIL')
        [SelfTest]::Has('hex form', [Hresult]::Describe('0x80070005'), 'Access denied')
        [SelfTest]::Has('Windows Installer 1618', [Hresult]::Describe('1618'), 'another installation')
        [SelfTest]::Has('negative decimal form', [Hresult]::Describe('-2147467259'), 'E_FAIL')
        [SelfTest]::Has('unknown code', [Hresult]::Describe('0x8FFFFFFF'), 'not in the local table')
        [SelfTest]::Eq('empty input', [Hresult]::Describe(''), '')

        [SelfTest]::Has('bug check 0x7A', [BugCheckInfo]::Describe('0x0000007a'), 'KERNEL_DATA_INPAGE_ERROR')
        [SelfTest]::Has('bug check 0x124', [BugCheckInfo]::Describe('0x00000124'), 'WHEA')
        [SelfTest]::Eq('unknown bug check', [BugCheckInfo]::Describe('0x12345678'), '')

        $o = [RunOutcome]::new()
        $o.Started = $true
        $o.ExitCode = 0
        [SelfTest]::Check('run outcome: exit 0 is ok', $o.Ok(), '')
        $o.ExitCode = 3010
        [SelfTest]::Check('run outcome: 3010 is ok and needs a restart', ($o.Ok() -and $o.RebootNeeded()), '')
        $o.ExitCode = 1
        [SelfTest]::Check('run outcome: exit 1 is a failure', (-not $o.Ok()), '')
        $o.ExitCode = 0
        $o.Stalled = $true
        [SelfTest]::Check('run outcome: a stalled run is a failure', (-not $o.Ok()), '')
    }

    # product catalog
    static [void] TestCatalog() {
        [Ui]::Step('Product catalog')
        $all = [Catalog]::All()
        [SelfTest]::Check('catalog has products', ($all.Length -ge 15), 'count ' + [string]$all.Length)
        $keys = @{}
        $idsOk = $true
        $dupes = $false
        foreach ($p in $all) {
            if ($keys.ContainsKey($p.Key)) { $dupes = $true }
            $keys[$p.Key] = $true
            if ($p.ProductId -notmatch '^[A-Za-z0-9]+(Retail|Volume)$') { $idsOk = $false }
        }
        [SelfTest]::Check('catalog keys are unique', (-not $dupes), '')
        [SelfTest]::Check('catalog product ids look like ODT ids', $idsOk, '')
        [SelfTest]::Eq('find by key (case-insensitive)', [Catalog]::Find('m365-home').ProductId, 'O365HomePremRetail')
        [SelfTest]::Eq('find by ODT id', [Catalog]::Find('O365ProPlusRetail').Key, 'M365-Enterprise')
        [SelfTest]::Check('unknown name is not found', ($null -eq [Catalog]::Find('NoSuchThing')), '')
        [SelfTest]::Check('blank is not found', ($null -eq [Catalog]::Find('  ')), '')
        $custom = [Catalog]::Find('FooBar2021Retail')
        [SelfTest]::Eq('custom id: family guessed from the id', $custom.Family, '2021')
        [SelfTest]::Check('custom id is marked unverified', (-not $custom.Verified), '')
        [SelfTest]::Eq('level rank 2016', [Catalog]::LevelRank('2016'), 3)
        [SelfTest]::Eq('level rank 2021', [Catalog]::LevelRank('2021'), 5)
        [SelfTest]::Eq('level rank 365', [Catalog]::LevelRank('365'), 7)
    }

    # ODT configuration builder
    static [void] TestPlan() {
        [Ui]::Step('Office Deployment Tool configuration')
        $p = [OfficePlan]::new()
        $p.Product = [Catalog]::Find('M365-Home')
        $p.SourcePath = 'C:\ProgramData\OfficeRescue\Source'
        $p.LogPath = 'C:\ProgramData\OfficeRescue\logs'
        $xml = $p.BuildInstallXml()
        $doc = [System.Xml.XmlDocument]::new()
        $doc.LoadXml($xml)
        $add = $doc.SelectSingleNode('/Configuration/Add')
        $prod = $doc.SelectSingleNode('/Configuration/Add/Product')
        [SelfTest]::Eq('product id', $prod.GetAttribute('ID'), 'O365HomePremRetail')
        [SelfTest]::Eq('default edition is 64-bit', $add.GetAttribute('OfficeClientEdition'), '64')
        [SelfTest]::Eq('source path', $add.GetAttribute('SourcePath'), 'C:\ProgramData\OfficeRescue\Source')
        [SelfTest]::Eq('language follows the OS', $doc.SelectSingleNode('/Configuration/Add/Product/Language').GetAttribute('ID'), 'MatchOS')
        $ex = [string[]]@($p.ExcludedApps())
        [SelfTest]::Eq('one ExcludeApp element per excluded app', $doc.SelectNodes('/Configuration/Add/Product/ExcludeApp').Count, $ex.Length)
        [SelfTest]::Check('Outlook is excluded', ($ex -contains 'Outlook'), '')
        [SelfTest]::Check('OneNote, Access, Publisher, Teams, OneDrive are excluded', (($ex -contains 'OneNote') -and ($ex -contains 'Access') -and ($ex -contains 'Publisher') -and ($ex -contains 'Teams') -and ($ex -contains 'OneDrive')), '')
        [SelfTest]::Check('Word, Excel, PowerPoint are kept', ((-not ($ex -contains 'Word')) -and (-not ($ex -contains 'Excel')) -and (-not ($ex -contains 'PowerPoint'))), '')
        [SelfTest]::Check('new Outlook is excluded on a recent ODT', ($ex -contains 'OutlookForWindows'), '')
        [SelfTest]::Lacks('no UpdatePath (updates come from Microsoft)', $xml, 'UpdatePath')
        [SelfTest]::Eq('EULA accepted', $doc.SelectSingleNode('/Configuration/Display').GetAttribute('AcceptEULA'), 'TRUE')
        [SelfTest]::Eq('display level is Full by default', $doc.SelectSingleNode('/Configuration/Display').GetAttribute('Level'), 'Full')
        [SelfTest]::Check('no RemoveMSI by default', ($null -eq $doc.SelectSingleNode('/Configuration/RemoveMSI')), '')

        $p.OdtBuild = 16000
        $old = [string[]]@($p.ExcludedApps())
        [SelfTest]::Check('older ODT: no OutlookForWindows / Bing entries', ((-not ($old -contains 'OutlookForWindows')) -and (-not ($old -contains 'Bing'))), '')
        $p.OdtBuild = 99999

        $p.Silent = $true
        $p.Edition = '32'
        $p.UpdatesEnabled = $false
        $p.RemoveMsi = $true
        $p.Language = 'en-us'
        $p.KeepApps = [string[]]@('Excel')
        $doc2 = [System.Xml.XmlDocument]::new()
        $doc2.LoadXml($p.BuildInstallXml())
        [SelfTest]::Eq('silent: display level None', $doc2.SelectSingleNode('/Configuration/Display').GetAttribute('Level'), 'None')
        [SelfTest]::Eq('32-bit edition', $doc2.SelectSingleNode('/Configuration/Add').GetAttribute('OfficeClientEdition'), '32')
        [SelfTest]::Eq('updates disabled', $doc2.SelectSingleNode('/Configuration/Updates').GetAttribute('Enabled'), 'FALSE')
        [SelfTest]::Check('RemoveMSI present when asked', ($null -ne $doc2.SelectSingleNode('/Configuration/RemoveMSI')), '')
        [SelfTest]::Eq('fixed language', $doc2.SelectSingleNode('/Configuration/Add/Product/Language').GetAttribute('ID'), 'en-us')
        [SelfTest]::Check('Word is excluded when only Excel is kept', ($null -ne $doc2.SelectSingleNode('/Configuration/Add/Product/ExcludeApp[@ID="Word"]')), '')

        $rx = [System.Xml.XmlDocument]::new()
        $rx.LoadXml([OfficePlan]::BuildRemoveXml('C:\x\logs'))
        [SelfTest]::Eq('remove: Remove All', $rx.SelectSingleNode('/Configuration/Remove').GetAttribute('All'), 'TRUE')
        [SelfTest]::Check('remove: no Add element', ($null -eq $rx.SelectSingleNode('/Configuration/Add')), '')

        [SelfTest]::Eq('ParseApps: names, case and junk', ([OfficePlan]::ParseApps('word, EXCEL ,Bogus,powerpoint') -join ','), 'Word,Excel,PowerPoint')
        [SelfTest]::Eq('ParseApps: empty', [OfficePlan]::ParseApps('').Length, 0)
        [SelfTest]::Eq('ParseApps: duplicates', ([OfficePlan]::ParseApps('Excel,excel') -join ','), 'Excel')
    }

    # Excel template scanner
    static [void] TestTemplateLogic() {
        [Ui]::Step('Excel template scanner (formula analysis)')
        $f = [string[]]@(
            '_xlfn.XLOOKUP(A1,B:B,C:C)',
            'SUM(A1:A3)',
            '_xlfn.TEXTJOIN(",",TRUE,A1:A9)',
            'IF(A1="XLOOKUP(",1,2)',
            "'Sheet 1'!A1+IFERROR(1,2)",
            '_xlfn._xlws.FILTER(A1:A9,B1:B9&gt;0)',
            '_xlfn.LET(x,1,x+1)',
            "'Totals (XLOOKUP)'!A1+1"
        )
        $a = [TemplateScanner]::AnalyzeFormulas($f)
        [SelfTest]::Eq('highest requirement is Excel 2021', $a.MaxRank, 5)
        [SelfTest]::Eq('XLOOKUP counted once (text and sheet names ignored)', $a.Functions['XLOOKUP'], 1)
        [SelfTest]::Eq('XLOOKUP needs 2021', $a.Needs['XLOOKUP'], 5)
        [SelfTest]::Eq('TEXTJOIN needs 2019', $a.Needs['TEXTJOIN'], 4)
        [SelfTest]::Eq('FILTER found behind _xlfn._xlws. and HTML escapes', $a.Needs['FILTER'], 5)
        [SelfTest]::Eq('LET needs 2021', $a.Needs['LET'], 5)
        [SelfTest]::Check('classic functions never raise the requirement', ((-not $a.Needs.ContainsKey('SUM')) -and (-not $a.Needs.ContainsKey('IF')) -and (-not $a.Needs.ContainsKey('IFERROR'))), '')
        [SelfTest]::Eq('LAMBDA needs 2024', [TemplateScanner]::AnalyzeFormulas([string[]]@('_xlfn.LAMBDA(x,x*2)')).MaxRank, 6)
        [SelfTest]::Eq('GROUPBY needs Microsoft 365', [TemplateScanner]::AnalyzeFormulas([string[]]@('GROUPBY(A:A,B:B,SUM)')).MaxRank, 7)
        [SelfTest]::Eq('IFNA needs 2013', [TemplateScanner]::AnalyzeFormulas([string[]]@('IFNA(VLOOKUP(1,A:B,2,0),0)')).MaxRank, 2)
        [SelfTest]::Eq('dotted function names', [TemplateScanner]::AnalyzeFormulas([string[]]@('CEILING.MATH(1.5)')).MaxRank, 2)
        [SelfTest]::Eq('no formulas', [TemplateScanner]::AnalyzeFormulas([string[]]@()).MaxRank, 0)
        [SelfTest]::Eq('level name 5', [FunctionTable]::LevelName(5), 'Excel 2021')
        [SelfTest]::Eq('level name 7', [FunctionTable]::LevelName(7), 'Microsoft 365 only')
        [SelfTest]::Eq('suggested product for 2021 features', [TemplateScanner]::SuggestProduct(5), '2021-HomeBusiness')
        [SelfTest]::Eq('suggested product for 2024 features', [TemplateScanner]::SuggestProduct(6), '2024-Home')
        [SelfTest]::Eq('suggested product for 365-only features', [TemplateScanner]::SuggestProduct(7), 'M365-Home')
    }

    static [void] AddEntry([object]$archive, [string]$entryName, [string]$content) {
        $e = $archive.CreateEntry($entryName)
        $w = [System.IO.StreamWriter]::new($e.Open(), [System.Text.UTF8Encoding]::new($false))
        try { $w.Write($content) } finally { $w.Dispose() }
    }

    static [void] TestTemplateFile() {
        [Ui]::Step('Excel template scanner (reads a real .xlsx package)')
        $zt = [ZipUtil]::ZipFileType()
        if ($null -eq $zt) {
            [SelfTest]::Check('System.IO.Compression.ZipFile is available', $false, 'could not load the assembly')
            return
        }
        $tmpDir = [System.IO.Path]::GetTempPath()
        $good = [System.IO.Path]::Combine($tmpDir, 'officerescue-selftest-' + [guid]::NewGuid().ToString('N') + '.xlsx')
        $bad = [System.IO.Path]::Combine($tmpDir, 'officerescue-selftest-' + [guid]::NewGuid().ToString('N') + '.xlsx')
        $big = [System.IO.Path]::Combine($tmpDir, 'officerescue-selftest-' + [guid]::NewGuid().ToString('N') + '.xlsx')
        try {
            $za = $zt::Open($good, 'Create')
            try {
                [SelfTest]::AddEntry($za, 'xl/workbook.xml', '<workbook><definedNames><definedName name="fn">_xlfn.LAMBDA(x,x*2)</definedName></definedNames></workbook>')
                [SelfTest]::AddEntry($za, 'xl/worksheets/sheet1.xml', '<worksheet><sheetData><row r="1"><c r="A1" cm="1"><f>_xlfn.XLOOKUP(1,A:A,B:B)</f><v>1</v></c><c r="B1"><f t="array" ref="B1">SUM(A1:A3)</f></c></row></sheetData></worksheet>')
                [SelfTest]::AddEntry($za, 'xl/worksheets/sheet2.xml', '<worksheet><sheetData/><conditionalFormatting><cfRule type="expression"><formula>_xlfn.IFS(A1&gt;1,1,TRUE,2)</formula></cfRule></conditionalFormatting></worksheet>')
                [SelfTest]::AddEntry($za, 'xl/vbaProject.bin', 'x')
            }
            finally { $za.Dispose() }
            $res = [TemplateScanner]::Scan($good)
            [SelfTest]::Check('workbook is read', [bool]$res.Ok, [string]$res.Error)
            [SelfTest]::Eq('worksheets found', $res.Sheets, 2)
            [SelfTest]::Eq('formulas found (sheets, conditional formats, defined names)', $res.Formulas, 4)
            [SelfTest]::Eq('dynamic-array cells found', $res.DynamicCells, 1)
            [SelfTest]::Eq('minimum level is Excel 2024 (LAMBDA)', $res.MaxRank, 6)
            [SelfTest]::Check('macros detected', [bool]$res.Macros, '')
            $lines = [string[]]@([TemplateScanner]::Lines($res, 'sample.xlsx'))
            [SelfTest]::Has('report names the minimum edition', ($lines -join "`n"), 'Excel 2024')

            # a sheet of about 10 million characters is read in pieces: every formula counted once, none lost
            $sb = [System.Text.StringBuilder]::new()
            [void]$sb.Append('<worksheet><sheetData><row r="1">')
            $filler = ('<c r="Z1"><v>123456789</v></c>' * 170)
            for ($i = 0; $i -lt 2000; $i++) { [void]$sb.Append('<c r="A1" cm="1"><f>_xlfn.XLOOKUP(' + [string]$i + ',A:A,B:B)</f><v>1</v></c>').Append($filler) }
            [void]$sb.Append('</row></sheetData></worksheet>')
            $za = $zt::Open($big, 'Create')
            try { [SelfTest]::AddEntry($za, 'xl/worksheets/sheet1.xml', $sb.ToString()) } finally { $za.Dispose() }
            $res4 = [TemplateScanner]::Scan($big)
            [SelfTest]::Check('a large sheet is read', [bool]$res4.Ok, [string]$res4.Error)
            [SelfTest]::Eq('...every formula in it is counted exactly once', $res4.Formulas, 2000)
            [SelfTest]::Eq('...and every dynamic-array cell', $res4.DynamicCells, 2000)
            [SelfTest]::Check('...and it is not reported as cut short', (-not [bool]$res4.Partial), '')

            [System.IO.File]::WriteAllText($bad, 'this is not a zip file')
            $res2 = [TemplateScanner]::Scan($bad)
            [SelfTest]::Check('a corrupt file is reported, not thrown', ((-not [bool]$res2.Ok) -and ([string]$res2.Error).Length -gt 0), '')
            $res3 = [TemplateScanner]::Scan('Z:\definitely\missing\file.xlsx')
            [SelfTest]::Check('a missing file is reported', ((-not [bool]$res3.Ok) -and ([string]$res3.Error).Length -gt 0), '')
        }
        finally {
            foreach ($p in @($good, $bad, $big)) {
                try { if ([System.IO.File]::Exists($p)) { [System.IO.File]::Delete($p) } } catch { }
            }
        }
    }

    # report, redaction at the boundary, hypotheses
    static [Ctx] NewCtx() {
        $c = [Ctx]::new()
        $red = [SelfTest]::NewRedactor()
        $c.Redactor = $red
        $c.Report = [Report]::new($red)
        $c.Version = '9.9.9'
        return $c
    }

    static [void] TestReport() {
        [Ui]::Step('Report and ranking of root causes')
        $c = [SelfTest]::NewCtx()
        $rep = $c.Report
        $rep.AddFact('Sys', 'profile', 'C:\Users\alice\x')
        $rep.AddText('Net', 'dns', 'resolver 10.1.2.3 asked by alice')
        [void]$rep.Add('T.WARN', 'Test', [Severity]::Warn, 'warn title for alice', 'detail', 'remedy')
        [void]$rep.Add('T.BLOCK', 'Test', [Severity]::Fail, 'blocking title', 'detail 10.9.8.7', 'remedy', $true)
        [void]$rep.Add('T.OK', 'Test', [Severity]::Pass, 'fine', '', '')
        $rep.AddExcerpt('log', [string[]]@('error from alice at 10.1.1.1'))
        [SelfTest]::Eq('count of warnings', $rep.Count([Severity]::Warn), 1)
        [SelfTest]::Eq('count of passes', $rep.Count([Severity]::Pass), 1)
        [SelfTest]::Eq('one blocker (a blocking WARN would not count)', @($rep.Blockers()).Count, 1)
        [SelfTest]::Check('Has() matches an id prefix', ($rep.Has('T.') -and (-not $rep.Has('X.'))), '')

        $h = [Hypothesis]::new()
        $h.Id = 'H-TEST'
        $h.Title = 'test cause'
        $h.Score = 77
        $h.Evidence = [string[]]@('evidence line')
        $h.Plan = 'do the thing'
        $meta = [ordered]@{ 'next step' = 'do X' }
        $text = $rep.ToText(@($h), '9.9.9', $meta)
        [SelfTest]::Has('text: version', $text, 'v9.9.9')
        [SelfTest]::Has('text: summary line', $text, 'SUMMARY')
        [SelfTest]::Has('text: blocking flag', $text, '[blocks install]')
        [SelfTest]::Has('text: hypotheses section', $text, 'LIKELY ROOT CAUSES')
        [SelfTest]::Has('text: meta line', $text, 'next step: do X')
        [SelfTest]::Lacks('text: user name is gone everywhere', $text, 'alice')
        [SelfTest]::Check('text: no IP address survives', ((-not $text.Contains('10.1.2.3')) -and (-not $text.Contains('10.9.8.7')) -and (-not $text.Contains('10.1.1.1'))), '')

        $json = $rep.ToJson(@($h), '9.9.9', [ordered]@{ mode = 'SelfTest' })
        $obj = $json | ConvertFrom-Json
        [SelfTest]::Eq('json: tool', $obj.tool, 'OfficeRescue')
        [SelfTest]::Eq('json: number of findings', @($obj.findings).Count, 3)
        [SelfTest]::Eq('json: hypothesis score', $obj.hypotheses[0].score, 77)
        [SelfTest]::Lacks('json: user name is gone', $json, 'alice')
    }

    static [void] TestDiagnoser() {
        [Ui]::Step('Diagnoser')
        $c = [SelfTest]::NewCtx()
        $state = [OfficeState]::new($c)
        $d = [Diagnoser]::new($c, $state)

        $all = @($d.Build($false))
        $quick = @($d.Build($true))
        $names = @{}
        foreach ($k in $all) { $names[[string]$k.Name] = $true }
        [SelfTest]::Eq('number of checks', $all.Count, 15)
        [SelfTest]::Check('check names are unique', ($names.Count -eq $all.Count), '')
        $allQuick = $true
        foreach ($k in $quick) { if (-not $k.Quick) { $allQuick = $false } }
        [SelfTest]::Check('preflight runs only quick checks', ($allQuick -and $quick.Count -ge 2 -and $quick.Count -lt $all.Count), 'quick checks: ' + [string]$quick.Count)

        [void]$c.Report.Add('OFFICE.ARP.BROKEN', 'Office', [Severity]::Fail, 'broken uninstall entry', '', '')
        [void]$c.Report.Add('OFFICE.C2R.CLIENT.MISSING', 'Office', [Severity]::Fail, 'client missing', '', '')
        [void]$c.Report.Add('NET.CLOCK', 'Network', [Severity]::Info, 'informational only', '', '')
        $hyps = @($d.Hypotheses())
        [SelfTest]::Eq('top cause: leftovers', $hyps[0].Id, 'H-REMNANTS')
        [SelfTest]::Eq('score adds the rule weights', $hyps[0].Score, 80)
        $netSeen = $false
        foreach ($x in $hyps) { if ($x.Id -eq 'H-NETWORK') { $netSeen = $true } }
        [SelfTest]::Check('informational findings do not count as evidence', (-not $netSeen), '')
        [SelfTest]::Has('advice without blockers and without Office', $d.Recommend($hyps), 'no Office leftovers were found')

        [void]$c.Report.Add('PEND.REBOOT', 'Pending', [Severity]::Fail, 'restart pending', '', '', $true)
        [SelfTest]::Has('advice with a blocker', $d.Recommend(@($d.Hypotheses())), 'blocks install')
    }

    # the safety allow-lists
    static [void] TestSafety() {
        [Ui]::Step('Deletion allow-lists (the Cleaner must never touch anything else)')
        $reg = [System.Collections.Generic.List[string]]::new()
        $okKeys = [string[]]@(
            'SOFTWARE\Microsoft\Office\ClickToRun',
            'SOFTWARE\Microsoft\Office\ClickToRun\Configuration',
            'SOFTWARE\Microsoft\AppVISV',
            'SOFTWARE\Classes\Installer\Products\00006109110000000000000000F01FEC',
            'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\O365HomePremRetail - en-us'
        )
        foreach ($k in $okKeys) { [SelfTest]::Check('registry allowed: ' + $k, [RegEdit]::Allowed($k), '') }
        $badKeys = [string[]]@(
            '',
            'SOFTWARE',
            'SOFTWARE\Microsoft',
            'SOFTWARE\Microsoft\Windows NT\CurrentVersion',
            'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall',
            'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\',
            'SOFTWARE\Classes\Installer\Products',
            'SOFTWARE\Classes\Installer\Products\',
            'SOFTWARE\Microsoft\Office\ClickToRunEvil',
            'SOFTWARE\Microsoft\Office\ClickToRun\..\..\..\Windows',
            'SOFTWARE\Microsoft\Office\ClickToRun\*'
        )
        foreach ($k in $badKeys) { [SelfTest]::Check('registry refused: [' + $k + ']', (-not [RegEdit]::Allowed($k)), '') }

        if (-not [EnvUtil]::OnWindows()) {
            [Ui]::Info('(folder allow-list tests need Windows paths and are skipped here)')
            return
        }
        $c = [SelfTest]::NewCtx()
        $c.WorkDir = 'C:\ProgramData\OfficeRescue'
        $pf = [EnvUtil]::Get('ProgramFiles')
        [SelfTest]::Check('folder refused: Windows folder', (-not [FsClean]::Allowed('C:\Windows\System32', $c)), '')
        [SelfTest]::Check('folder refused: drive root', (-not [FsClean]::Allowed('C:\', $c)), '')
        [SelfTest]::Check('folder refused: user documents', (-not [FsClean]::Allowed('C:\Users\Public\Documents', $c)), '')
        [SelfTest]::Check('folder refused: look-alike of the work folder', (-not [FsClean]::Allowed('C:\ProgramData\OfficeRescue-Other', $c)), '')
        [SelfTest]::Check('folder refused: path traversal out of the work folder', (-not [FsClean]::Allowed('C:\ProgramData\OfficeRescue\..\..\Windows', $c)), '')
        [SelfTest]::Check('folder allowed: inside the work folder', [FsClean]::Allowed('C:\ProgramData\OfficeRescue\Source', $c), '')
        if ($pf) {
            [SelfTest]::Check('folder allowed: Program Files\Microsoft Office', [FsClean]::Allowed([EnvUtil]::Join($pf, 'Microsoft Office\root'), $c), '')
            [SelfTest]::Check('folder refused: another Program Files vendor', (-not [FsClean]::Allowed([EnvUtil]::Join($pf, 'Some Vendor'), $c)), '')
        }
        $c.WorkDir = 'C:\Temp'
        [SelfTest]::Check('a work folder that is not clearly ours is not trusted', (-not [FsClean]::Allowed('C:\Temp\anything', $c)), '')
    }

    # the work folder: only a folder that no other account can change is used (see WorkFolder)
    static [void] TestWorkFolder() {
        [Ui]::Step('Work folder: only a folder that other accounts cannot change is used')
        $me = 'S-1-5-21-1111111111-2222222222-3333333333-1001'
        $t = [WorkFolder]::TrustedSids($me)
        $admins = 'Allow;S-1-5-32-544;2032127'
        $system = 'Allow;S-1-5-18;2032127'
        [SelfTest]::Eq('owned by Administrators, only Administrators and SYSTEM can change it', [WorkFolder]::Problem('S-1-5-32-544', [string[]]@($admins, $system), $false, $t), '')
        [SelfTest]::Eq('owned by SYSTEM is fine', [WorkFolder]::Problem('S-1-5-18', [string[]]@($admins), $false, $t), '')
        [SelfTest]::Eq('owned by the account OfficeRescue runs as is fine', [WorkFolder]::Problem($me, [string[]]@($admins), $false, $t), '')
        [SelfTest]::Has('owned by another account is refused', [WorkFolder]::Problem('S-1-5-21-9-9-9-1002', [string[]]@($admins), $false, $t), 'belongs to another account')
        [SelfTest]::Eq('Users may read and run', [WorkFolder]::Problem('S-1-5-32-544', [string[]]@($admins, 'Allow;S-1-5-32-545;1179817'), $false, $t), '')
        [SelfTest]::Has('Users may not add files', [WorkFolder]::Problem('S-1-5-32-544', [string[]]@($admins, 'Allow;S-1-5-32-545;2'), $false, $t), 'another account can change it')
        [SelfTest]::Has('Authenticated Users may not add folders (the ProgramData default)', [WorkFolder]::Problem('S-1-5-32-544', [string[]]@('Allow;S-1-5-11;4'), $false, $t), 'S-1-5-11')
        [SelfTest]::Has('CREATOR OWNER with full control is refused', [WorkFolder]::Problem('S-1-5-32-544', [string[]]@('Allow;S-1-3-0;268435456'), $false, $t), 'S-1-3-0')
        [SelfTest]::Has('Everyone with Modify is refused', [WorkFolder]::Problem('S-1-5-32-544', [string[]]@('Allow;S-1-1-0;1245631'), $false, $t), 'S-1-1-0')
        [SelfTest]::Eq('an entry that denies writing is not a problem', [WorkFolder]::Problem('S-1-5-32-544', [string[]]@($admins, 'Deny;S-1-1-0;278'), $false, $t), '')
        [SelfTest]::Has('a link to another place is refused', [WorkFolder]::Problem('S-1-5-32-544', [string[]]@($admins), $true, $t), 'link')
        [SelfTest]::Has('an owner that cannot be read is refused', [WorkFolder]::Problem('', [string[]]@($admins), $false, $t), 'owner')
        [SelfTest]::Has('a permission that cannot be read is refused', [WorkFolder]::Problem('S-1-5-32-544', [string[]]@('garbage'), $false, $t), 'could not be read')

        if (-not ([EnvUtil]::OnWindows() -and [WorkFolder]::IsAdmin())) {
            [Ui]::Info('(the tests on real folders need Windows and administrator rights and are skipped here)')
            return
        }
        $base = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(), 'officerescue-wf-' + [guid]::NewGuid().ToString('N'))
        try {
            [void][System.IO.Directory]::CreateDirectory($base)
            $self = [WorkFolder]::TrustedSids([WorkFolder]::CurrentSid())
            $fresh = [System.IO.Path]::Combine($base, 'OfficeRescue')
            [SelfTest]::Eq('a new folder is made', [WorkFolder]::CreateSecure($fresh), '')
            [SelfTest]::Eq('...and nobody else can change it', [WorkFolder]::Check($fresh, $self), '')
            $sec = [WorkFolder]::Read($fresh)
            [SelfTest]::Eq('...it has exactly two permission entries', $sec.Aces.Length, 2)
            if ([System.IO.Directory]::Exists($fresh)) {
                [System.IO.File]::WriteAllText([System.IO.Path]::Combine($fresh, 'install.xml'), 'x')
                [SelfTest]::Eq('...files made inside it by OfficeRescue are fine', [WorkFolder]::Check($fresh, $self), '')
            }

            $open = [System.IO.Path]::Combine($base, 'Open\OfficeRescue')
            [void][System.IO.Directory]::CreateDirectory($open)
            $r = [NativeProc]::Run([NativeProc]::Sys32('icacls.exe'), @($open, '/grant', '*S-1-5-32-545:(OI)(CI)M'), 30)
            [SelfTest]::Check('a folder that Users can change is recognised', ([WorkFolder]::Check($open, $self)).Contains('S-1-5-32-545'), $r.Combined())
            $res = [WorkFolder]::Prepare($open)
            [SelfTest]::Eq('...it is replaced by a safe one', [string]$res.Problem, '')
            [SelfTest]::Eq('...at the same place', [string]$res.Path, $open)
            [SelfTest]::Eq('...which nobody else can change', [WorkFolder]::Check($open, $self), '')
            $aside = @([System.IO.Directory]::GetDirectories([System.IO.Path]::GetDirectoryName($open), 'OfficeRescue.untrusted-*'))
            [SelfTest]::Eq('...and the old one is kept aside, untouched', $aside.Count, 1)
            [SelfTest]::Check('...and the reason is noted', ($res.Notes.Count -ge 1), '')

            $linked = [System.IO.Path]::Combine($base, 'Linked\OfficeRescue')
            [void][System.IO.Directory]::CreateDirectory($linked)
            $target = [System.IO.Path]::Combine($base, 'Target')
            [void][System.IO.Directory]::CreateDirectory($target)
            $j = [NativeProc]::Run([NativeProc]::Sys32('cmd.exe'), @('/c', 'mklink', '/J', [System.IO.Path]::Combine($linked, 'odt'), $target), 30)
            if ($j.Ok()) {
                [SelfTest]::Has('a link inside the work folder is recognised', [WorkFolder]::Check($linked, $self), 'link')
                try { [System.IO.Directory]::Delete([System.IO.Path]::Combine($linked, 'odt')) } catch { }
            }
            else { [Ui]::Info('(could not make a test link: ' + $j.Combined() + ')') }
            [SelfTest]::Check('...and the folder it pointed to was not touched', [System.IO.Directory]::Exists($target), '')
        }
        finally {
            try { [void][NativeProc]::Run([NativeProc]::Sys32('icacls.exe'), @($base, '/reset', '/t', '/c', '/q'), 60) } catch { }
            try { if ([System.IO.Directory]::Exists($base)) { [System.IO.Directory]::Delete($base, $true) } } catch { }
        }
    }

    # what gets installed when the person lets OfficeRescue choose
    static [void] TestChoices() {
        [Ui]::Step('Choices: product, 32 or 64-bit, app names')
        [SelfTest]::Eq('64-bit on a normal 64-bit PC', [Installer]::ChooseEdition('Auto', $true, 8.0, ''), '64')
        [SelfTest]::Eq('32-bit on 32-bit Windows', [Installer]::ChooseEdition('Auto', $false, 8.0, ''), '32')
        [SelfTest]::Eq('32-bit when the Office still installed is 32-bit', [Installer]::ChooseEdition('Auto', $true, 16.0, 'x86'), '32')
        [SelfTest]::Eq('64-bit when the Office still installed is 64-bit, even with little memory', [Installer]::ChooseEdition('Auto', $true, 2.0, 'x64'), '64')
        [SelfTest]::Eq('32-bit with little memory and no Office', [Installer]::ChooseEdition('Auto', $true, 2.0, ''), '32')
        [SelfTest]::Eq('the person''s choice wins (x86)', [Installer]::ChooseEdition('x86', $true, 16.0, 'x64'), '32')
        [SelfTest]::Eq('the person''s choice wins (x64)', [Installer]::ChooseEdition('x64', $true, 2.0, 'x86'), '64')
        [SelfTest]::Eq('unknown memory counts as enough', [Installer]::ChooseEdition('', $true, 0.0, ''), '64')

        [SelfTest]::Eq('owned: a one-time-purchase suite is found', [Catalog]::Owned([string[]]@('HomeStudent2021Retail')), '2021-Home')
        [SelfTest]::Eq('owned: the suite counts before Visio and language packs', [Catalog]::Owned([string[]]@('VisioPro2021Retail', 'LanguagePack', 'HomeBusiness2024Retail')), '2024-HomeBusiness')
        [SelfTest]::Eq('owned: the suite counts before a single app', [Catalog]::Owned([string[]]@('Excel2021Retail', 'Professional2021Retail')), '2021-Pro')
        [SelfTest]::Eq('owned: a single app alone is found', [Catalog]::Owned([string[]]@('Word2024Retail')), '2024-Word')
        [SelfTest]::Eq('owned: Microsoft 365 is found', [Catalog]::Owned([string[]]@('O365HomePremRetail')), 'M365-Home')
        [SelfTest]::Eq('owned: an id that is not in the catalog is not guessed', [Catalog]::Owned([string[]]@('HomeStudentRetail', 'OneNoteFreeRetail')), '')
        [SelfTest]::Eq('owned: nothing', [Catalog]::Owned([string[]]@()), '')

        [SelfTest]::Eq('ids are read from the registry text', ([OwnedOffice]::Parse('HomeStudent2021Retail, VisioPro2021Retail,,') -join '|'), 'HomeStudent2021Retail|VisioPro2021Retail')
        [SelfTest]::Eq('...a comment line is ignored', ([OwnedOffice]::Parse("# removed on 2026-12-15`r`nHomeBusiness2021Retail`r`n") -join '|'), 'HomeBusiness2021Retail')
        [SelfTest]::Eq('...junk is dropped', ([OwnedOffice]::Parse('Home Student;2021, <x>, Word2024Retail') -join '|'), 'Word2024Retail')
        $o = [OwnedOffice]::new()
        [SelfTest]::Eq('nothing known: Microsoft 365', $o.Choice(), 'M365-Home')
        [SelfTest]::Eq('...and no source', $o.ChoiceSource(), '')
        $o.Removed = [string[]]@('HomeStudent2021Retail')
        [SelfTest]::Eq('after a removal (and a restart): the same product again', $o.Choice(), '2021-Home')
        [SelfTest]::Eq('...from the note OfficeRescue kept', $o.ChoiceSource(), 'removed')
        $o.Installed = [string[]]@('O365HomePremRetail', 'VisioProRetail')
        [SelfTest]::Eq('what is installed now comes first', $o.Choice(), 'M365-Home')
        [SelfTest]::Eq('...and is named as installed', $o.ChoiceSource(), 'installed')
        [SelfTest]::Eq('Visio is noticed among the installed products', ($o.InstalledAddOns() -join ','), 'Visio')
        $dir = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(), 'officerescue-owned-' + [guid]::NewGuid().ToString('N'))
        try {
            [void][System.IO.Directory]::CreateDirectory($dir)
            [OwnedOffice]::Remember($dir, [string[]]@('HomeBusiness2021Retail', 'LanguagePack'))
            $back = [OwnedOffice]::Read($dir)
            [SelfTest]::Eq('the note of removed products is read back', ($back.Removed -join '|'), 'HomeBusiness2021Retail|LanguagePack')
        }
        finally { try { [System.IO.Directory]::Delete($dir, $true) } catch { } }

        $pl = [OfficePlan]::new()
        $pl.Language = 'en-us, english, fr-fr'
        [SelfTest]::Eq('a word that is not a language code is left out', ($pl.Languages() -join ','), 'en-us,fr-fr')
        [SelfTest]::Eq('...and is reported', ($pl.IgnoredLanguages() -join ','), 'english')
        [SelfTest]::Eq('the window accepts the same codes as the engine', ([LaunchOptions]::new()).Problems().Length, 0)
        $lo = [LaunchOptions]::new()
        $lo.Language = 'zh-hans-cn-x'
        [SelfTest]::Check('...and refuses a code the engine would leave out', ($lo.Problems().Length -ge 1), '')

        [SelfTest]::Eq('program names become app names', ([ProcUtil]::Friendly([string[]]@('WINWORD', 'excel', 'POWERPNT', 'ONENOTE', 'ONENOTEM')) -join ', '), 'Word, Excel, PowerPoint, OneNote')
        [SelfTest]::Eq('...an unknown name is kept', ([ProcUtil]::Friendly([string[]]@('Something')) -join ', '), 'Something')
    }

    # the installed layout: reports stay out of Program Files, and the shortcut points at the launcher
    static [void] TestInstalledLayout() {
        [Ui]::Step('Installed layout (Program Files)')
        $names = @('ProgramFiles', 'ProgramFiles(x86)', 'ProgramW6432')
        $saved = @{}
        foreach ($n in $names) { $saved[$n] = [Environment]::GetEnvironmentVariable($n) }
        $tmp = [System.IO.Path]::Combine([System.IO.Path]::GetTempPath(), 'officerescue-layout-test-' + [guid]::NewGuid().ToString('N'))
        try {
            $pf = [System.IO.Path]::Combine($tmp, 'Program Files')
            $pf86 = [System.IO.Path]::Combine($tmp, 'Program Files (x86)')
            [Environment]::SetEnvironmentVariable('ProgramFiles', $pf)
            [Environment]::SetEnvironmentVariable('ProgramFiles(x86)', $pf86)
            [Environment]::SetEnvironmentVariable('ProgramW6432', $null)

            $app = [System.IO.Path]::Combine($pf, 'OfficeRescue')
            [SelfTest]::Check('a folder in Program Files is recognised', [FsUtil]::IsUnderProgramFiles($app), '')
            [SelfTest]::Check('...also in Program Files (x86)', [FsUtil]::IsUnderProgramFiles([System.IO.Path]::Combine($pf86, 'OfficeRescue')), '')
            [SelfTest]::Check('...whatever the capitals', [FsUtil]::IsUnderProgramFiles($app.ToUpperInvariant()), '')
            [SelfTest]::Check('a look-alike folder name is not Program Files', (-not [FsUtil]::IsUnderProgramFiles($pf + ' Tools')), '')
            [SelfTest]::Check('a path that climbs out of Program Files is not Program Files', (-not [FsUtil]::IsUnderProgramFiles([System.IO.Path]::Combine($pf, '..', 'elsewhere'))), '')
            [SelfTest]::Check('a folder somewhere else is not Program Files', (-not [FsUtil]::IsUnderProgramFiles([System.IO.Path]::Combine($tmp, 'Tools', 'OfficeRescue'))), '')
            [SelfTest]::Check('an empty path is not Program Files', (-not [FsUtil]::IsUnderProgramFiles('')), '')

            $c = [SelfTest]::NewCtx()
            $c.ScriptDir = $app
            $inApp = @([App]::OutDirCandidates($c, '') | Where-Object { $_.StartsWith($app, [System.StringComparison]::OrdinalIgnoreCase) })
            [SelfTest]::Eq('installed copy: reports are not written next to the program', $inApp.Count, 0)
            [SelfTest]::Check('installed copy: other folders are still offered', ([App]::OutDirCandidates($c, '').Count -ge 1), '')
            $c.ScriptDir = [System.IO.Path]::Combine($tmp, 'Tools', 'OfficeRescue')
            [SelfTest]::Eq('a copy in an ordinary folder keeps its reports beside itself', [App]::OutDirCandidates($c, '')[0], [System.IO.Path]::Combine($c.ScriptDir, 'OfficeRescue-Reports'))
            $c.ScriptDir = $app
            $asked = [System.IO.Path]::Combine($tmp, 'chosen')
            [SelfTest]::Eq('a folder the person asked for is used as it is', [App]::OutDirCandidates($c, $asked)[0], $asked)

            [void][System.IO.Directory]::CreateDirectory($app)
            $script = [System.IO.Path]::Combine($app, 'OfficeRescue.ps1')
            [System.IO.File]::WriteAllText($script, '# test')
            [SelfTest]::Eq('no launcher next to the script', [ShortcutMaker]::LauncherExe($script), '')
            [System.IO.File]::WriteAllText([System.IO.Path]::Combine($app, 'OfficeRescue.exe'), 'x')
            [SelfTest]::Eq('the launcher next to the script is found', [ShortcutMaker]::LauncherExe($script), [System.IO.Path]::Combine($app, 'OfficeRescue.exe'))
            [SelfTest]::Eq('no script path, no launcher', [ShortcutMaker]::LauncherExe(''), '')
        }
        finally {
            foreach ($n in $names) { [Environment]::SetEnvironmentVariable($n, $saved[$n]) }
            try { if ([System.IO.Directory]::Exists($tmp)) { [System.IO.Directory]::Delete($tmp, $true) } } catch { }
        }
    }

    # run everything
    static [void] Group([string]$name) {
        try {
            switch ($name) {
                'Redactor' { [SelfTest]::TestRedactor() }
                'Formatting' { [SelfTest]::TestFormatting() }
                'Quoting' { [SelfTest]::TestQuoting() }
                'Codes' { [SelfTest]::TestCodes() }
                'Catalog' { [SelfTest]::TestCatalog() }
                'Plan' { [SelfTest]::TestPlan() }
                'TemplateLogic' { [SelfTest]::TestTemplateLogic() }
                'TemplateFile' { [SelfTest]::TestTemplateFile() }
                'Report' { [SelfTest]::TestReport() }
                'Diagnoser' { [SelfTest]::TestDiagnoser() }
                'Safety' { [SelfTest]::TestSafety() }
                'Installed' { [SelfTest]::TestInstalledLayout() }
                'WorkFolder' { [SelfTest]::TestWorkFolder() }
                'Choices' { [SelfTest]::TestChoices() }
                'Args' { [GuiSelfTest]::TestArgs() }
                'EventLines' { [GuiSelfTest]::TestEventLines() }
                'Model' { [GuiSelfTest]::TestModel() }
                'Options' { [GuiSelfTest]::TestOptions() }
                'Drawing' { [GuiSelfTest]::TestDrawing() }
                'Pipeline' { [GuiSelfTest]::TestPipeline() }
                'TemplateRun' { [GuiSelfTest]::TestTemplateRun() }
            }
        }
        catch {
            [SelfTest]::Check('group "' + $name + '" ran without an exception', $false, $_.Exception.Message)
        }
    }

    # Returns the number of failed checks (0 = all good).
    static [int] RunAll() {
        [SelfTest]::Passed = 0
        [SelfTest]::Failed = 0
        [Ui]::Head('Self-test: logic only, nothing on this PC is changed')
        foreach ($g in @('Redactor', 'Formatting', 'Quoting', 'Codes', 'Catalog', 'Plan', 'TemplateLogic', 'TemplateFile', 'Report', 'Diagnoser', 'Safety', 'Installed', 'WorkFolder', 'Choices', 'Args', 'EventLines', 'Model', 'Options', 'Drawing', 'Pipeline', 'TemplateRun')) {
            [SelfTest]::Group($g)
        }
        [Ui]::Line('', '')
        if ([SelfTest]::Failed -eq 0) { [Ui]::Ok('Self-test: all ' + [string][SelfTest]::Passed + ' checks passed.') }
        else { [Ui]::Fail('Self-test: ' + [string][SelfTest]::Failed + ' of ' + [string]([SelfTest]::Passed + [SelfTest]::Failed) + ' checks failed. Please report them with the output above.') }
        return [SelfTest]::Failed
    }
}
