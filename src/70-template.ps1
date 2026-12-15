class FunctionTable {
    static [object] $Map = $null

    # level rank -> functions that first appeared in that edition (ranks match Catalog.LevelRank).
    # Classic functions (SUM, VLOOKUP, ...) are not listed: they never raise the requirement.
    static [hashtable] Get() {
        if ($null -eq [FunctionTable]::Map) {
            $h = @{}
            $rows = @(
                '2|IFNA,XOR,DAYS,ISOWEEKNUM,SHEET,SHEETS,FORMULATEXT,ISFORMULA,PDURATION,RRI,NUMBERVALUE,ENCODEURL,FILTERXML,WEBSERVICE,UNICHAR,UNICODE,BITAND,BITOR,BITXOR,BITLSHIFT,BITRSHIFT,ARABIC,BASE,DECIMAL,ACOT,ACOTH,COT,COTH,CSC,CSCH,SEC,SECH,GAMMA,GAUSS,PHI,PERMUTATIONA,CEILING.MATH,FLOOR.MATH,MUNIT',
                '3|FORECAST.ETS,FORECAST.ETS.CONFINT,FORECAST.ETS.SEASONALITY,FORECAST.ETS.STAT,FORECAST.LINEAR',
                '4|CONCAT,TEXTJOIN,IFS,MAXIFS,MINIFS,SWITCH',
                '5|XLOOKUP,XMATCH,FILTER,SORT,SORTBY,UNIQUE,SEQUENCE,RANDARRAY,LET,ANCHORARRAY,SINGLE',
                '6|LAMBDA,MAP,REDUCE,SCAN,MAKEARRAY,BYROW,BYCOL,ISOMITTED,CHOOSECOLS,CHOOSEROWS,DROP,EXPAND,HSTACK,VSTACK,TAKE,TOCOL,TOROW,WRAPCOLS,WRAPROWS,TEXTBEFORE,TEXTAFTER,TEXTSPLIT,ARRAYTOTEXT,VALUETOTEXT,IMAGE',
                '7|GROUPBY,PIVOTBY,PERCENTOF,REGEXTEST,REGEXEXTRACT,REGEXREPLACE,COPILOT,STOCKHISTORY,TRANSLATE,DETECTLANGUAGE,FIELDVALUE,TRIMRANGE'
            )
            foreach ($row in $rows) {
                $i = $row.IndexOf('|')
                $rank = [int]$row.Substring(0, $i)
                foreach ($n in $row.Substring($i + 1).Split(',')) { $h[$n.Trim().ToUpper()] = $rank }
            }
            [FunctionTable]::Map = $h
        }
        return [FunctionTable]::Map
    }

    static [string] LevelName([int]$rank) {
        $names = [string[]]@('Excel 2007', 'Excel 2010', 'Excel 2013', 'Excel 2016', 'Excel 2019', 'Excel 2021', 'Excel 2024', 'Microsoft 365 only')
        if ($rank -lt 0) { $rank = 0 }
        if ($rank -gt 7) { $rank = 7 }
        return $names[$rank]
    }
}

class TemplateScanner {
    # Pure function (unit-tested): formula texts -> function usage and the highest edition requirement.
    static [hashtable] AnalyzeFormulas([string[]]$formulas) {
        $table = [FunctionTable]::Get()
        $counts = @{}
        $needs = @{}
        $max = 0
        foreach ($f in $formulas) {
            if ([string]::IsNullOrEmpty($f)) { continue }
            $t = [System.Net.WebUtility]::HtmlDecode($f)
            $t = [regex]::Replace($t, '"(?:[^"]|"")*"', '""')
            $t = [regex]::Replace($t, "'(?:[^']|'')*'!", '')
            foreach ($m in [regex]::Matches($t, '(?<![A-Za-z0-9_\.])(?:_xlfn\.)?(?:_xlws\.)?([A-Za-z][A-Za-z0-9\.]*)\(')) {
                $n = $m.Groups[1].Value.ToUpper()
                if ($counts.ContainsKey($n)) { $counts[$n] = [int]$counts[$n] + 1 } else { $counts[$n] = 1 }
                if ($table.ContainsKey($n)) {
                    $rank = [int]$table[$n]
                    $needs[$n] = $rank
                    if ($rank -gt $max) { $max = $rank }
                }
            }
        }
        return @{ Functions = $counts; Needs = $needs; MaxRank = $max }
    }

    hidden static [string] ReadEntry([object]$entry) {
        $text = ''
        $sr = [System.IO.StreamReader]::new($entry.Open())
        try { $text = $sr.ReadToEnd() } finally { $sr.Dispose() }
        return $text
    }

    static [hashtable] Scan([string]$path) {
        $res = @{ Ok = $false; Error = ''; Sheets = 0; Formulas = 0; DynamicCells = 0; Metadata = $false; Macros = $false; Functions = @{}; Needs = @{}; MaxRank = 0 }
        if (-not [System.IO.File]::Exists($path)) { $res.Error = 'File not found.'; return $res }
        $zip = $null
        try {
            $zip = [ZipUtil]::Open($path)
            $formulas = [System.Collections.Generic.List[string]]::new()
            foreach ($e in $zip.Entries) {
                $name = [string]$e.FullName
                if ($e.Length -gt 400000000) { continue }
                if ($name -match '^xl/worksheets/[^/]+\.xml$') {
                    $res.Sheets++
                    $xml = [TemplateScanner]::ReadEntry($e)
                    foreach ($m in [regex]::Matches($xml, '<f(?:\s[^>]*)?>([^<]+)</f>')) { $formulas.Add($m.Groups[1].Value) }
                    foreach ($m in [regex]::Matches($xml, '<formula[12]?>([^<]+)</formula[12]?>')) { $formulas.Add($m.Groups[1].Value) }
                    $res.DynamicCells += [regex]::Matches($xml, '<c\s[^>]*\bcm="1"').Count
                }
                elseif ($name -match '^xl/tables/[^/]+\.xml$') {
                    $xml = [TemplateScanner]::ReadEntry($e)
                    foreach ($m in [regex]::Matches($xml, '<calculatedColumnFormula[^>]*>([^<]+)</calculatedColumnFormula>')) { $formulas.Add($m.Groups[1].Value) }
                }
                elseif ($name -eq 'xl/workbook.xml') {
                    $xml = [TemplateScanner]::ReadEntry($e)
                    foreach ($m in [regex]::Matches($xml, '<definedName[^>]*>([^<]+)</definedName>')) { $formulas.Add($m.Groups[1].Value) }
                }
                elseif ($name -eq 'xl/metadata.xml') {
                    $xml = [TemplateScanner]::ReadEntry($e)
                    if ($xml -match 'XLDAPR') { $res.Metadata = $true }
                }
                elseif ($name -match '(?i)vbaProject\.bin$') { $res.Macros = $true }
            }
            $an = [TemplateScanner]::AnalyzeFormulas($formulas.ToArray())
            $res.Formulas = $formulas.Count
            $res.Functions = $an.Functions
            $res.Needs = $an.Needs
            $res.MaxRank = [int]$an.MaxRank
            if (($res.DynamicCells -gt 0 -or $res.Metadata) -and $res.MaxRank -lt 5) { $res.MaxRank = 5 }
            $res.Ok = $true
        }
        catch { $res.Error = $_.Exception.Message }
        finally { if ($null -ne $zip) { $zip.Dispose() } }
        return $res
    }

    # Catalog key that satisfies the requirement with the least cost.
    static [string] SuggestProduct([int]$rank) {
        if ($rank -ge 7) { return 'M365-Home' }
        if ($rank -eq 6) { return '2024-Home' }
        return '2021-HomeBusiness'
    }

    static [string[]] Lines([hashtable]$res, [string]$fileName) {
        $l = [System.Collections.Generic.List[string]]::new()
        if (-not $res.Ok) { $l.Add('Could not read the workbook: ' + [string]$res.Error); return $l.ToArray() }
        $l.Add('File: ' + $fileName)
        $l.Add('Worksheets: ' + [string]$res.Sheets + '   Formulas found: ' + [string]$res.Formulas + '   Dynamic-array cells: ' + [string]$res.DynamicCells)
        if ($res.Macros) { $l.Add('Contains VBA macros (.xlsm): macros must be allowed; this scan cannot judge their needs.') }
        $needs = $res.Needs
        if ($needs.Count -gt 0) {
            $l.Add('Functions newer than Excel 2016 that this workbook uses:')
            $byRank = @($needs.GetEnumerator() | Sort-Object -Property Value -Descending)
            foreach ($e in $byRank) {
                $l.Add('   ' + ([string]$e.Key).PadRight(18) + [FunctionTable]::LevelName([int]$e.Value) + '+   (used ' + [string]$res.Functions[$e.Key] + 'x)')
            }
        }
        else { $l.Add('No functions newer than Excel 2016 were found.') }
        $rank = [int]$res.MaxRank
        $l.Add('')
        $l.Add('Minimum edition for this template: ' + [FunctionTable]::LevelName($rank))
        if ($rank -le 3) { $l.Add('Any current Office edition runs it (2016 and newer).') }
        elseif ($rank -eq 4) { $l.Add('Office 2019 or newer. Prefer 2021 / 2024 / Microsoft 365 (2019 is out of support).') }
        elseif ($rank -eq 5) { $l.Add('Office 2021, Office 2024 or Microsoft 365. NOT Office 2019 or older.') }
        elseif ($rank -eq 6) { $l.Add('Office 2024 or Microsoft 365. NOT Office 2021 or older.') }
        else { $l.Add('Microsoft 365 (subscription) only. No one-time-purchase Office has these functions.') }
        $l.Add('Suggested -Product: ' + [TemplateScanner]::SuggestProduct($rank))
        return $l.ToArray()
    }
}
