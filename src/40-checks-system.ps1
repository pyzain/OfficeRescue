class DiagCheck {
    [string] $Name = 'check'
    [string] $Title = 'Check'
    [string] $Category = 'General'
    [bool] $RequiresAdmin = $false
    [bool] $Quick = $false     # also part of the install preflight
    [Ctx] $Ctx

    # Wrapper: skips politely without admin rights, times the check, and turns any exception
    # into a finding so one broken probe can never stop the report.
    [void] Execute() {
        $c = $this.Ctx
        if ($this.RequiresAdmin -and -not $c.IsAdmin) {
            [Ui]::Warn('Skipped (needs administrator): ' + $this.Title)
            [void]$c.Report.Add('LIMITED.' + $this.Name.ToUpper(), $this.Category, [Severity]::Info, 'Skipped: ' + $this.Title, 'Run as administrator to include this check.', '')
            return
        }
        [Ui]::Step($this.Title)
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        try { $this.Run() }
        catch {
            $msg = $_.Exception.Message
            $c.Log.Error('check ' + $this.Name + ' failed: ' + $msg)
            [void]$c.Report.Add('CHECK.ERROR.' + $this.Name.ToUpper(), $this.Category, [Severity]::Info, 'Check could not complete: ' + $this.Title, $msg, '')
        }
        $sw.Stop()
        $c.Report.AddFact('Timing (s)', $this.Name, [Math]::Round($sw.Elapsed.TotalSeconds, 1))
    }

    [void] Run() { }

    [void] Fact([string]$key, [object]$value) { $this.Ctx.Report.AddFact($this.Category, $key, $value) }
    [void] Text([string]$key, [object]$value) { $this.Ctx.Report.AddText($this.Category, $key, $value) }
    [void] Note([string]$id, [Severity]$sev, [string]$title, [string]$detail, [string]$remedy, [bool]$blocking) {
        [void]$this.Ctx.Report.Add($id, $this.Category, $sev, $title, $detail, $remedy, $blocking)
    }
    [void] Note([string]$id, [Severity]$sev, [string]$title, [string]$detail, [string]$remedy) {
        $this.Note($id, $sev, $title, $detail, $remedy, $false)
    }
    [void] Pass([string]$id, [string]$title) { $this.Note($id, [Severity]::Pass, $title, '', '', $false) }
}

class EnvCheck : DiagCheck {
    EnvCheck([Ctx]$ctx) {
        $this.Ctx = $ctx; $this.Name = 'env'; $this.Title = 'Tool environment'; $this.Category = 'Tool'; $this.Quick = $true
    }
    [void] Run() {
        $c = $this.Ctx
        $this.Fact('Version', $c.Version)
        $this.Fact('Mode', $c.Mode)
        $this.Fact('PowerShell', $c.PSVer + ' (' + $c.PSEdition + ')')
        $this.Fact('Process is 64-bit', [Environment]::Is64BitProcess)
        $this.Fact('OS is 64-bit', [Environment]::Is64BitOperatingSystem)
        $this.Fact('Elevated', $c.IsAdmin)
        $this.Fact('Deep mode', $c.Deep)
        $this.Fact('UI language', [System.Globalization.CultureInfo]::CurrentUICulture.Name)
        $this.Fact('Regional format', [System.Globalization.CultureInfo]::CurrentCulture.Name)
        if (-not $c.IsAdmin) {
            $this.Note('ENV.NOTADMIN', [Severity]::Warn, 'Not running as administrator', 'Event logs, SMART, Store packages of all users, DISM and some registry areas are skipped or incomplete.', 'Re-run and accept the UAC prompt.')
        }
        if ([Environment]::Is64BitOperatingSystem -and -not [Environment]::Is64BitProcess) {
            $this.Note('ENV.32BIT', [Severity]::Warn, 'Running in a 32-bit PowerShell on 64-bit Windows', 'Registry and file-system redirection can hide Office entries.', 'Start the 64-bit Windows PowerShell.')
        }
        if ($c.ScriptDir -match '(?i)\\Temp\\Temp\d+_[^\\]*\.zip(\\|$)|\.zip\\') {
            $this.Note('ENV.ZIPPATH', [Severity]::Fail, 'OfficeRescue is running from inside a ZIP file', 'Windows only unpacks the file you double-clicked into a temporary folder, so parts of the tool are missing and the result can be wrong.', 'Close this, right-click the ZIP file, choose Extract All, and start OfficeRescue from the extracted folder.', $true)
        }
        if ($c.WorkDir -match '(?i)\\(OneDrive|Dropbox|Google Drive|iCloudDrive|Box)(\\|$)') {
            $this.Note('ENV.SYNCPATH', [Severity]::Warn, 'The work folder is inside a cloud-sync folder', 'Sync programs lock and re-upload files while they are written, which slows or breaks a multi-gigabyte download.', 'Choose a work folder outside OneDrive / Dropbox (the default is fine).')
        }
        $open = [ProcUtil]::Running([ProcUtil]::AppNames())
        if ($open.Length -gt 0) {
            $this.Note('OFFICE.APPS.OPEN', [Severity]::Info, ('Office programs are open: ' + ([ProcUtil]::Friendly($open) -join ', ')), 'They are closed automatically before Office is removed, so anything unsaved in them would be lost.', 'Save and close your Office files first.')
        }
        $cs = [CimUtil]::First('Win32_ComputerSystem')
        if ($null -ne $cs -and $cs.UserName) {
            $me = [Environment]::UserDomainName + '\' + [Environment]::UserName
            $same = ([string]$cs.UserName -ieq $me)
            $this.Fact('Running as the logged-on user', $same)
            if (-not $same) {
                $this.Note('ENV.OTHERUSER', [Severity]::Info, 'Elevated under a different account than the logged-on user', 'Per-user data (HKCU, %TEMP%, Store apps) belongs to the admin account, not to the person who normally uses this PC.', '')
            }
        }
    }
}

class OsCheck : DiagCheck {
    OsCheck([Ctx]$ctx) {
        $this.Ctx = $ctx; $this.Name = 'os'; $this.Title = 'Windows version, edition and policy'; $this.Category = 'Windows'; $this.Quick = $true
    }
    [void] Run() {
        $os = [CimUtil]::First('Win32_OperatingSystem')
        $cs = [CimUtil]::First('Win32_ComputerSystem')
        $cv = 'SOFTWARE\Microsoft\Windows NT\CurrentVersion'
        $build = 0
        if ($null -ne $os) { $build = [int]$os.BuildNumber }
        $ubr = [RegUtil]::GetInt('HKLM', '64', $cv, 'UBR', 0)
        $display = [RegUtil]::GetString('HKLM', '64', $cv, 'DisplayVersion')
        if (-not $display) { $display = [RegUtil]::GetString('HKLM', '64', $cv, 'ReleaseId') }
        $edition = [RegUtil]::GetString('HKLM', '64', $cv, 'EditionID')
        $itype = [RegUtil]::GetString('HKLM', '64', $cv, 'InstallationType')
        if ($null -ne $os) {
            $this.Text('Caption', [string]$os.Caption)
            $this.Fact('Version', [string]$os.Version)
            $this.Fact('Architecture', [string]$os.OSArchitecture)
            if ($os.LastBootUpTime) {
                $this.Fact('Uptime (hours)', [Math]::Round(([datetime]::Now - [datetime]$os.LastBootUpTime).TotalHours, 1))
            }
        }
        $this.Fact('Build', ([string]$build + '.' + [string]$ubr))
        $this.Fact('Feature update', $display)
        $this.Fact('Edition', $edition)
        $this.Fact('Installation type', $itype)
        $this.Fact('Fast Startup (HiberbootEnabled)', [RegUtil]::GetInt('HKLM', '64', 'SYSTEM\CurrentControlSet\Control\Session Manager\Power', 'HiberbootEnabled', -1))
        if ($null -ne $cs) {
            $this.Text('Manufacturer', [string]$cs.Manufacturer)
            $this.Text('Model', [string]$cs.Model)
            $this.Fact('Domain joined', [bool]$cs.PartOfDomain)
            if ($cs.PartOfDomain) {
                $this.Note('OS.DOMAIN', [Severity]::Info, 'Computer is joined to a domain', 'Group Policy may restrict installers, proxies or Office update sources.', 'Check the Policies section of this report before changing anything.')
            }
        }

        if ($build -gt 0 -and $build -lt 17763) {
            $this.Note('OS.TOOOLD', [Severity]::Critical, ('Windows build ' + $build + ' is too old for current Office installers'), 'Current Click-to-Run builds need Windows 10 1809 (17763) or newer.', 'Update Windows first (or use an older Office that supports this build).', $true)
        }
        elseif ($build -ge 17763 -and $build -lt 22000) {
            $this.Note('OS.WIN10', [Severity]::Warn, 'Windows 10 is past its mainstream support date (14 Oct 2025)', 'Microsoft states that Microsoft 365 Apps keep receiving security updates on Windows 10 until 10 Oct 2028. The published requirements for Office 2021/2024 list Windows 11 (some retail pages still say Windows 10 or 11), so those editions are less certain on Windows 10 even though they normally install.', 'Prefer Microsoft 365 Apps on Windows 10, or move the PC to Windows 11 if it is eligible.')
        }
        elseif ($build -ge 22000) {
            $this.Pass('OS.WIN11', 'Windows 11 (supported by every current Office edition)')
        }
        $arch = ''
        if ($null -ne $os) { $arch = [string]$os.OSArchitecture }
        if ($arch -match 'ARM') {
            if ($build -gt 0 -and $build -lt 22000) {
                $this.Note('OS.ARM10', [Severity]::Warn, 'Windows 10 on an Arm-based PC', 'Microsoft states that the 64-bit edition of Microsoft 365 Apps for Arm-based PCs needs Windows 11, and that the 32-bit edition is out of support on Arm (security updates end in December 2026).', 'Upgrade the PC to Windows 11 if it offers it, then run OfficeRescue again.')
            }
            else {
                $this.Note('OS.ARM', [Severity]::Info, 'Arm-based PC', 'The installer chooses the 64-bit edition, which includes the Arm-optimised parts. A 32-bit choice is not supported on Arm: Microsoft ended it.', '')
            }
        }
        if ($itype -eq 'Server') {
            $this.Note('OS.SERVER', [Severity]::Info, 'Windows Server detected', 'Office on Server needs product-specific support (check the Office edition and Remote Desktop licensing).', '')
        }
        if ($edition -match 'LTSC|EnterpriseS') {
            $this.Note('OS.LTSC', [Severity]::Info, 'Windows LTSC edition', 'Office LTSC 2021/2024 or Microsoft 365 Apps are the supported match for this edition.', '')
        }
        $sMode = [RegUtil]::GetInt('HKLM', '64', 'SYSTEM\CurrentControlSet\Control\CI\Policy', 'SkuPolicyRequired', 0)
        $this.Fact('Windows S mode', ($sMode -eq 1))
        if ($sMode -eq 1) {
            $this.Note('OS.SMODE', [Severity]::Critical, 'Windows is in S mode', 'S mode only runs Microsoft Store apps, so the Office Deployment Tool cannot install desktop Office.', 'Switch out of S mode in Settings > Activation (one-way, free), then retry.', $true)
        }
        $sac = [RegUtil]::GetInt('HKLM', '64', 'SYSTEM\CurrentControlSet\Control\CI\Policy', 'VerifiedAndReputablePolicyState', -1)
        $this.Fact('Smart App Control state (0 off, 1 on, 2 evaluation)', $sac)
        if ($sac -eq 1) {
            $this.Note('SEC.SAC', [Severity]::Info, 'Smart App Control is on', 'It can block installers it does not know. The ODT is Microsoft-signed, so this is usually fine.', 'If the installer is blocked, turn Smart App Control off (it cannot be re-enabled without a Windows reset).')
        }
    }
}

class HardwareCheck : DiagCheck {
    HardwareCheck([Ctx]$ctx) {
        $this.Ctx = $ctx; $this.Name = 'hardware'; $this.Title = 'Hardware: CPU, memory, disks, health'; $this.Category = 'Hardware'; $this.Quick = $true
    }

    hidden [string] MediaName([int]$t) {
        switch ($t) {
            3 { return 'HDD' }
            4 { return 'SSD' }
            5 { return 'SCM' }
        }
        return 'unspecified'
    }
    hidden [string] BusName([int]$t) {
        switch ($t) {
            3 { return 'ATA' }
            7 { return 'USB' }
            8 { return 'RAID' }
            11 { return 'SATA' }
            12 { return 'SD' }
            13 { return 'MMC' }
            16 { return 'Storage Spaces' }
            17 { return 'NVMe' }
        }
        return ('bus ' + [string]$t)
    }
    hidden [string] HealthName([int]$t) {
        switch ($t) {
            0 { return 'Healthy' }
            1 { return 'Warning' }
            2 { return 'Unhealthy' }
        }
        return 'Unknown'
    }

    [void] Run() {
        $c = $this.Ctx
        $cpu = [CimUtil]::First('Win32_Processor')
        if ($null -ne $cpu) {
            $this.Text('CPU', ([string]$cpu.Name).Trim())
            $this.Fact('CPU cores / threads', ([string]$cpu.NumberOfCores + ' / ' + [string]$cpu.NumberOfLogicalProcessors))
            $this.Fact('CPU max MHz', [int]$cpu.MaxClockSpeed)
        }

        $os = [CimUtil]::First('Win32_OperatingSystem')
        $totalGb = 0.0
        if ($null -ne $os) {
            $totalGb = [Math]::Round(([double]$os.TotalVisibleMemorySize) / 1048576.0, 2)
            $freeGb = [Math]::Round(([double]$os.FreePhysicalMemory) / 1048576.0, 2)
            $this.Fact('RAM total (GB)', $totalGb)
            $this.Fact('RAM free now (GB)', $freeGb)
        }
        if ($totalGb -gt 0 -and $totalGb -lt 2.0) {
            $this.Note('HW.RAM.LOW', [Severity]::Fail, ('Only ' + $totalGb + ' GB of RAM'), 'Below Microsoft''s 2 GB minimum for 32-bit Office; the system will swap constantly.', 'Add RAM, or install 32-bit Office and expect it to be slow.')
        }
        elseif ($totalGb -gt 0 -and $totalGb -lt 3.5) {
            $this.Note('HW.RAM.LOW', [Severity]::Warn, ('Low RAM: ' + $totalGb + ' GB'), 'Microsoft lists 4 GB as the minimum for 64-bit Office. Windows plus an installer on this much memory swaps heavily, which looks like a hang.', 'Close everything else during the install; consider more RAM.')
        }
        elseif ($totalGb -gt 0) { $this.Pass('HW.RAM.OK', ('RAM looks adequate (' + $totalGb + ' GB)')) }

        $cs = [CimUtil]::First('Win32_ComputerSystem')
        if ($null -ne $cs) { $this.Fact('Pagefile automatically managed', [bool]$cs.AutomaticManagedPagefile) }
        $pf = [CimUtil]::Query('Win32_PageFileUsage')
        $pfDesc = [System.Collections.Generic.List[string]]::new()
        foreach ($p in $pf) { $pfDesc.Add([string]$p.AllocatedBaseSize + ' MB allocated, ' + [string]$p.CurrentUsage + ' MB used, peak ' + [string]$p.PeakUsage + ' MB') }
        $this.Fact('Pagefile', $pfDesc.ToArray())
        if ($pf.Count -eq 0 -and $totalGb -gt 0 -and $totalGb -lt 8) {
            $this.Note('HW.PAGEFILE.NONE', [Severity]::Warn, 'No pagefile configured on a low-memory PC', 'Without a pagefile, installers can fail with out-of-memory errors.', 'Re-enable automatic pagefile management in System Properties > Advanced > Performance.')
        }

        # logical volumes
        $sysDrive = [EnvUtil]::Get('SystemDrive')
        foreach ($d in [CimUtil]::Query('Win32_LogicalDisk', '', 'DriveType=3')) {
            $size = [double]$d.Size
            $free = [double]$d.FreeSpace
            $tail = ''
            if ($d.Compressed) { $tail = ', COMPRESSED' }
            $this.Fact(('Volume ' + $d.DeviceID), ([Fmt]::Bytes($free) + ' free of ' + [Fmt]::Bytes($size) + ', ' + [string]$d.FileSystem + $tail))
            if ($d.Compressed) {
                $this.Note('HW.VOLUME.COMPRESSED', [Severity]::Warn, ('Volume ' + $d.DeviceID + ' uses NTFS compression'), 'Click-to-Run installs can fail or crawl on compressed volumes.', 'Clear "Compress this drive" in the drive properties (takes a while).')
            }
            if ($d.DeviceID -eq $sysDrive) {
                $freeGb = [Math]::Round($free / 1073741824.0, 1)
                if ($freeGb -lt 4) {
                    $this.Note('HW.DISK.LOW', [Severity]::Fail, ('System drive has only ' + $freeGb + ' GB free'), 'Office needs roughly 4 GB to install plus temporary space while it downloads.', 'Free at least 10 GB (Disk Cleanup, uninstall unused apps) before installing.', $true)
                }
                elseif ($freeGb -lt 10) {
                    $this.Note('HW.DISK.LOW', [Severity]::Warn, ('System drive has only ' + $freeGb + ' GB free'), 'Tight for a download-then-install flow.', 'Free more space, or point -WorkDir at another drive.')
                }
                else { $this.Pass('HW.DISK.SPACE', ('System drive free space is fine (' + $freeGb + ' GB)')) }
            }
        }
        $vol = [CimUtil]::First('Win32_Volume', '', ("DriveLetter='" + $sysDrive + "'"))
        if ($null -ne $vol) {
            $this.Fact('System volume dirty bit', [bool]$vol.DirtyBitSet)
            if ($vol.DirtyBitSet) {
                $this.Note('HW.VOLUME.DIRTY', [Severity]::Fail, 'System volume is flagged dirty', 'Windows believes the file system was not shut down cleanly; installers and updates can misbehave.', 'Run chkdsk /f on the system drive (it runs at next boot), then retry.')
            }
        }

        # physical disks
        $hasHdd = $false
        $hasSsd = $false
        foreach ($d in [CimUtil]::Query('MSFT_PhysicalDisk', 'root\Microsoft\Windows\Storage')) {
            $media = $this.MediaName([int]$d.MediaType)
            $health = $this.HealthName([int]$d.HealthStatus)
            if ($media -eq 'HDD') { $hasHdd = $true }
            if ($media -eq 'SSD') { $hasSsd = $true }
            $this.Text('Disk ' + [string]$d.DeviceId, ([string]$d.FriendlyName + ' | ' + $media + ' | ' + $this.BusName([int]$d.BusType) + ' | ' + [Fmt]::Bytes([double]$d.Size) + ' | health ' + $health))
            if ([int]$d.HealthStatus -ge 1 -and [int]$d.HealthStatus -le 2) {
                $this.Note('HW.DISK.HEALTH', [Severity]::Critical, ('Disk ' + [string]$d.DeviceId + ' reports health: ' + $health), 'Windows itself flags this drive. Freezes and installer hangs are expected.', 'Back up the data, then replace or repair the drive before installing anything.')
            }
        }
        if ($hasHdd -and -not $hasSsd) {
            $this.Note('HW.DISK.HDD', [Severity]::Warn, 'The PC runs from a mechanical hard disk', 'Office setup writes thousands of small files; on a slow HDD with little RAM it can take an hour or more and make Windows unresponsive.', 'Be patient, close all other programs, or move to an SSD.')
        }
        if ($c.IsAdmin) {
            foreach ($s in [CimUtil]::Query('MSStorageDriver_FailurePredictStatus', 'root\wmi')) {
                if ($s.PredictFailure) {
                    $this.Note('HW.DISK.SMART', [Severity]::Critical, 'A disk predicts imminent failure (SMART)', 'The drive firmware is warning of failure.', 'Back up immediately and replace the drive; software fixes cannot help.')
                }
            }
            $hot = 0.0
            foreach ($z in [CimUtil]::Query('MSAcpi_ThermalZoneTemperature', 'root\wmi')) {
                $t = ([double]$z.CurrentTemperature / 10.0) - 273.15
                if ($t -gt $hot) { $hot = $t }
            }
            if ($hot -gt 0) {
                $this.Fact('Hottest ACPI thermal zone (C)', [Math]::Round($hot, 0))
                if ($hot -ge 90) {
                    $this.Note('HW.TEMP.HIGH', [Severity]::Warn, ('Thermal zone reads ' + [Math]::Round($hot, 0) + ' C'), 'Overheating can slow the CPU and trigger sudden restarts.', 'Clean the fans/vents and re-check under load.')
                }
            }
        }
    }
}

class PerfCheck : DiagCheck {
    PerfCheck([Ctx]$ctx) {
        $this.Ctx = $ctx; $this.Name = 'perf'; $this.Title = 'Live load: CPU, disk, memory (6 s sample)'; $this.Category = 'Performance'
    }
    # Real memory pressure: almost all of the commit limit in use, or little memory left while Windows keeps
    # reading pages back from disk. Hard faults alone prove nothing: every program file read counts as one.
    static [bool] MemoryShort([double]$hardPerSec, [double]$availMb, [double]$totalMb, [double]$commitPct) {
        if ($commitPct -ge 90) { return $true }
        $floor = [Math]::Max(500.0, $totalMb * 0.08)
        return ($availMb -gt 0 -and $availMb -lt $floor -and $hardPerSec -gt 300)
    }

    [void] Run() {
        $cpu = [System.Collections.Generic.List[double]]::new()
        $disk = [System.Collections.Generic.List[double]]::new()
        $queue = [System.Collections.Generic.List[double]]::new()
        $hard = [System.Collections.Generic.List[double]]::new()
        $avail = [System.Collections.Generic.List[double]]::new()
        $commit = [System.Collections.Generic.List[double]]::new()
        for ($i = 0; $i -lt 6; $i++) {
            $p = [CimUtil]::First('Win32_PerfFormattedData_PerfOS_Processor', '', "Name='_Total'")
            if ($null -ne $p) { $cpu.Add([double]$p.PercentProcessorTime) }
            $d = [CimUtil]::First('Win32_PerfFormattedData_PerfDisk_PhysicalDisk', '', "Name='_Total'")
            if ($null -ne $d) { $disk.Add([double]$d.PercentDiskTime); $queue.Add([double]$d.CurrentDiskQueueLength) }
            $m = [CimUtil]::First('Win32_PerfFormattedData_PerfOS_Memory')
            if ($null -ne $m) {
                $hard.Add([double]$m.PagesInputPersec)
                $avail.Add([double]$m.AvailableMBytes)
                $commit.Add([double]$m.PercentCommittedBytesInUse)
            }
            Start-Sleep -Milliseconds 900
        }
        $avgCpu = $this.Avg($cpu)
        $avgDisk = $this.Avg($disk)
        $avgQueue = $this.Avg($queue)
        $avgHard = $this.Avg($hard)
        $avgAvail = $this.Avg($avail)
        $avgCommit = $this.Avg($commit)
        $totalMb = 0.0
        $os = [CimUtil]::First('Win32_OperatingSystem')
        if ($null -ne $os) { $totalMb = ([double]$os.TotalVisibleMemorySize) / 1024.0 }
        $this.Fact('CPU busy avg/max (%)', ([string][Math]::Round($avgCpu, 0) + ' / ' + [string]$this.Max($cpu)))
        $this.Fact('Disk busy avg/max (%)', ([string][Math]::Round($avgDisk, 0) + ' / ' + [string]$this.Max($disk)))
        $this.Fact('Disk queue length avg', [Math]::Round($avgQueue, 1))
        $this.Fact('Hard page faults avg (pages/s)', [Math]::Round($avgHard, 0))
        $this.Fact('Available memory avg (MB)', [Math]::Round($avgAvail, 0))
        $this.Fact('Committed memory in use avg (%)', [Math]::Round($avgCommit, 0))

        $top = [System.Collections.Generic.List[string]]::new()
        $procs = @(Get-Process -ErrorAction SilentlyContinue | Sort-Object -Property WorkingSet64 -Descending | Select-Object -First 8)
        foreach ($p in $procs) { $top.Add([string]$p.ProcessName + ' (' + [Fmt]::Bytes([double]$p.WorkingSet64) + ')') }
        $this.Fact('Top memory users', $top.ToArray())

        if ($avgCpu -gt 80) {
            $this.Note('PERF.CPU', [Severity]::Warn, ('CPU is saturated (' + [Math]::Round($avgCpu, 0) + '% average)'), 'Something is keeping the CPU busy (Windows Update, Defender scan, indexer, malware).', 'Wait for it to settle or identify the process in the top-users list.')
        }
        if ($avgDisk -gt 90 -and $avgQueue -gt 2) {
            $this.Note('PERF.DISK', [Severity]::Warn, ('Disk is saturated (' + [Math]::Round($avgDisk, 0) + '% busy, queue ' + [Math]::Round($avgQueue, 1) + ')'), 'A 100% busy disk is the classic cause of a "frozen" PC and of installers that seem stuck.', 'Let background work finish; check the disk health findings.')
        }
        $short = [PerfCheck]::MemoryShort($avgHard, $avgAvail, $totalMb, $avgCommit)
        $memWhy = 'Windows is short of memory right now, so it keeps moving data between memory and the disk. Installs become very slow.'
        $memFix = 'Close programs you do not need (a browser with many tabs uses the most), then try again. More memory (RAM) is the lasting fix.'
        if ($short -and $avgCommit -ge 90) {
            $this.Note('PERF.MEM', [Severity]::Warn, ('Memory is almost used up (' + [string][Math]::Round($avgCommit, 0) + '% of the limit in use)'), $memWhy, $memFix)
        }
        elseif ($short) {
            $this.Note('PERF.MEM', [Severity]::Warn, ('Memory is nearly full (' + [string][Math]::Round($avgAvail, 0) + ' MB free, ' + [string][Math]::Round($avgHard, 0) + ' pages read back from disk per second)'), $memWhy, $memFix)
        }
        if ($avgCpu -le 80 -and $avgDisk -le 90 -and (-not $short)) { $this.Pass('PERF.OK', 'No sustained CPU, disk or memory pressure during the sample') }
    }

    hidden [double] Avg([object]$list) {
        if ($list.Count -eq 0) { return 0.0 }
        $sum = 0.0
        foreach ($v in $list) { $sum += $v }
        return ($sum / $list.Count)
    }
    hidden [double] Max([object]$list) {
        $m = 0.0
        foreach ($v in $list) { if ($v -gt $m) { $m = $v } }
        return $m
    }
}

class PendingCheck : DiagCheck {
    PendingCheck([Ctx]$ctx) {
        $this.Ctx = $ctx; $this.Name = 'pending'; $this.Title = 'Pending reboot, Windows Installer and Windows Update activity'; $this.Category = 'InstallerState'; $this.Quick = $true
    }
    [void] Run() {
        $cbs = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\'
        $flags = [System.Collections.Generic.List[string]]::new()
        if ([RegUtil]::KeyExists('HKLM', '64', $cbs + 'RebootPending')) { $flags.Add('CBS RebootPending') }
        if ([RegUtil]::KeyExists('HKLM', '64', $cbs + 'RebootInProgress')) { $flags.Add('CBS RebootInProgress') }
        if ([RegUtil]::KeyExists('HKLM', '64', $cbs + 'PackagesPending')) { $flags.Add('CBS PackagesPending') }
        if ([RegUtil]::KeyExists('HKLM', '64', 'SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired')) { $flags.Add('Windows Update RebootRequired') }
        if ([RegUtil]::GetInt('HKLM', '64', 'SOFTWARE\Microsoft\Updates', 'UpdateExeVolatile', 0) -ne 0) { $flags.Add('UpdateExeVolatile') }
        $active = [RegUtil]::GetString('HKLM', '64', 'SYSTEM\CurrentControlSet\Control\ComputerName\ActiveComputerName', 'ComputerName')
        $configured = [RegUtil]::GetString('HKLM', '64', 'SYSTEM\CurrentControlSet\Control\ComputerName\ComputerName', 'ComputerName')
        if ($active -and $configured -and ($active -ine $configured)) { $flags.Add('Computer rename pending') }
        $this.Fact('Reboot-pending flags', $flags.ToArray())
        if ($flags.Count -gt 0) {
            $this.Note('PEND.REBOOT', [Severity]::Fail, 'Windows has a restart pending', ('Flags: ' + ($flags.ToArray() -join ', ') + '. Click-to-Run and Windows Installer refuse or mis-handle installs while a restart is pending.'), 'Restart the PC (a real restart, not Shut down + Fast Startup), then re-run.', $true)
        }
        else { $this.Pass('PEND.NONE', 'No pending-restart flags') }
        # On its own this key is often left behind and an install works with it set, so it never blocks.
        if ([RegUtil]::KeyExists('HKLM', '64', $cbs + 'SessionsPending')) {
            $this.Fact('CBS SessionsPending (weak signal, not blocking)', $true)
            if ($flags.Count -eq 0) {
                $this.Note('PEND.SESSIONS', [Severity]::Info, 'A servicing session is marked pending (weak signal)', 'This key alone is often left behind and does not stop an install.', 'If an install fails for no visible reason, restart once and retry.')
            }
        }

        $pfr = [RegUtil]::Get('HKLM', '64', 'SYSTEM\CurrentControlSet\Control\Session Manager', 'PendingFileRenameOperations')
        if ($null -ne $pfr) {
            $entries = @($pfr | Where-Object { $_ })
            $officeRelated = @($entries | Where-Object { ([string]$_) -match '(?i)office|clicktorun|microsoft shared' })
            $this.Fact('PendingFileRenameOperations entries', $entries.Count)
            if ($officeRelated.Count -gt 0) {
                $this.Note('PEND.FILERENAME', [Severity]::Fail, 'Office files are queued for rename/delete at next boot', 'A previous (un)install left file operations waiting for a restart.', 'Restart the PC before touching Office again.', $true)
            }
            elseif ($entries.Count -gt 0) {
                $this.Note('PEND.FILERENAME', [Severity]::Info, ([string]$entries.Count + ' file operations queued for next boot (none Office related)'), 'Usually harmless leftovers.', '')
            }
        }

        # Windows Installer busy? (Global\_MSIExecute exists only while an MSI transaction holds it)
        # Documented probe: open the mutex, try to take it without waiting. Timeout = an install holds it.
        $held = $false
        $mutex = $null
        try {
            $mutex = [System.Threading.Mutex]::OpenExisting('Global\_MSIExecute', [System.Security.AccessControl.MutexRights]::Synchronize)
            $got = $false
            try { $got = $mutex.WaitOne(0) }
            catch [System.Threading.AbandonedMutexException] { $got = $true }
            if ($got) { $mutex.ReleaseMutex() } else { $held = $true }
        }
        catch [System.Threading.WaitHandleCannotBeOpenedException] { }
        catch [System.UnauthorizedAccessException] { $held = $true }
        catch { }
        finally { if ($null -ne $mutex) { $mutex.Dispose() } }
        $this.Fact('Windows Installer busy (_MSIExecute held)', $held)
        if ($held) {
            $this.Note('PEND.MSIEXEC', [Severity]::Fail, 'Another Windows Installer transaction is running', 'This is exactly what produces the "another installation is already in progress" message.', 'Wait for it to finish; if nothing is installing, restart the PC.', $true)
        }

        $names = @('msiexec', 'TiWorker', 'TrustedInstaller', 'OfficeClickToRun', 'OfficeC2RClient', 'OfficeSetup', 'integratedoffice', 'AppVShNotify', 'MoUsoCoreWorker', 'UsoClient', 'wuauclt', 'setup')
        $rows = [System.Collections.Generic.List[string]]::new()
        $servicing = $false
        foreach ($p in @(Get-Process -Name $names -ErrorAction SilentlyContinue)) {
            $mins = -1.0
            $cpu = 0.0
            try { $mins = ([datetime]::Now - $p.StartTime).TotalMinutes } catch { }
            try { $cpu = $p.TotalProcessorTime.TotalSeconds } catch { }
            $rows.Add([string]$p.ProcessName + ' pid ' + [string]$p.Id + ', running ' + [string][Math]::Round($mins, 0) + ' min, cpu ' + [string][Math]::Round($cpu, 0) + ' s')
            if ($p.ProcessName -in @('TiWorker', 'TrustedInstaller')) { $servicing = $true }
        }
        $this.Fact('Installer / updater processes running', $rows.ToArray())
        if ($servicing) {
            $this.Note('PEND.SERVICING', [Severity]::Warn, 'Windows servicing (TiWorker/TrustedInstaller) is active right now', 'Windows is installing updates; this competes for disk and CPU and can make other installers appear to hang (a documented cause of Office installs stalling).', 'Let Windows Update finish and restart before installing Office.')
        }

        $msi = [System.IO.Path]::Combine([EnvUtil]::Get('SystemRoot'), 'System32\msiexec.exe')
        if ([System.IO.File]::Exists($msi)) { $this.Fact('msiexec version', [System.Diagnostics.FileVersionInfo]::GetVersionInfo($msi).FileVersion) }
        $hot = [CimUtil]::Query('Win32_QuickFixEngineering')
        $latest = [datetime]::MinValue
        foreach ($q in $hot) { try { if ($q.InstalledOn -and ([datetime]$q.InstalledOn) -gt $latest) { $latest = [datetime]$q.InstalledOn } } catch { } }
        $this.Fact('Installed hotfixes (count)', $hot.Count)
        if ($latest -gt [datetime]::MinValue) { $this.Fact('Most recent hotfix installed', $latest.ToString('yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)) }
    }
}

class ServicesCheck : DiagCheck {
    ServicesCheck([Ctx]$ctx) {
        $this.Ctx = $ctx; $this.Name = 'services'; $this.Title = 'Services Office and Windows Installer depend on'; $this.Category = 'Services'; $this.Quick = $true
    }
    [void] Run() {
        $all = [CimUtil]::Query('Win32_Service')
        $map = @{}
        foreach ($s in $all) { $map[([string]$s.Name).ToLower()] = $s }
        $this.Fact('Services enumerated', $all.Count)
        if ($all.Count -eq 0) {
            $this.Note('SVC.WMI', [Severity]::Fail, 'WMI/CIM returned no services', ('The WMI repository may be damaged. ' + [CimUtil]::LastError), 'Repair WMI (winmgmt /verifyrepository, winmgmt /salvagerepository).')
            return
        }
        $watch = @('msiserver', 'ClickToRunSvc', 'TrustedInstaller', 'wuauserv', 'bits', 'cryptsvc', 'Winmgmt', 'RpcSs', 'DcomLaunch', 'Schedule', 'EventLog', 'WinDefend', 'mpssvc', 'SecurityHealthService')
        foreach ($n in $watch) {
            $svc = $map[$n.ToLower()]
            if ($null -eq $svc) { $this.Fact($n, 'not present'); continue }
            $this.Fact($n, ([string]$svc.State + ' / start: ' + [string]$svc.StartMode))
        }
        $msi = $map['msiserver']
        if ($null -eq $msi) {
            $this.Note('SVC.MSI.MISSING', [Severity]::Critical, 'Windows Installer service is missing', 'MSI-based installers (including Office components) cannot run.', 'Repair Windows (DISM /Online /Cleanup-Image /RestoreHealth, sfc /scannow) or re-register msiexec.', $true)
        }
        elseif ([string]$msi.StartMode -eq 'Disabled') {
            $this.Note('SVC.MSI.DISABLED', [Severity]::Critical, 'Windows Installer service is disabled', 'Office setup needs it.', 'Set the "Windows Installer" service start type to Manual.', $true)
        }
        else { $this.Pass('SVC.MSI.OK', 'Windows Installer service is available') }
        $crypt = $map['cryptsvc']
        if ($null -ne $crypt -and [string]$crypt.StartMode -eq 'Disabled') {
            $this.Note('SVC.CRYPT.DISABLED', [Severity]::Fail, 'Cryptographic Services is disabled', 'Signature verification of the downloaded Office files will fail.', 'Set Cryptographic Services to Automatic.', $true)
        }
        $c2r = $map['clicktorunsvc']
        if ($null -ne $c2r -and [string]$c2r.StartMode -eq 'Disabled') {
            $this.Note('OFFICE.C2R.SVC', [Severity]::Fail, 'Click-to-Run service is disabled', 'Uninstalling or repairing an existing Click-to-Run Office from Settings does nothing when this service cannot start - the symptom you described.', 'Run -Mode Clean (it re-enables or removes the service as part of the removal).')
        }
        $wmi = $map['winmgmt']
        if ($null -ne $wmi -and [string]$wmi.StartMode -eq 'Disabled') {
            $this.Note('SVC.WMI.DISABLED', [Severity]::Warn, 'WMI service is disabled', 'Many diagnostics (including this one) depend on it.', 'Set Windows Management Instrumentation to Automatic.')
        }
        $sched = $map['schedule']
        if ($null -ne $sched -and [string]$sched.StartMode -eq 'Disabled') {
            $this.Note('SVC.SCHEDULE', [Severity]::Warn, 'Task Scheduler is disabled', 'Office registers update tasks with it.', 'Set Task Scheduler to Automatic.')
        }
    }
}

class SecurityCheck : DiagCheck {
    SecurityCheck([Ctx]$ctx) {
        $this.Ctx = $ctx; $this.Name = 'security'; $this.Title = 'Security software and install policies'; $this.Category = 'Security'; $this.Quick = $true
    }
    [void] Run() {
        $products = [SecurityScan]::new($this.Ctx).Run()
        $rows = [System.Collections.Generic.List[string]]::new()
        $anyActive = $false
        foreach ($p in $products) {
            $rows.Add($p.Describe())
            if ($p.Active -or $p.Running) { $anyActive = $true }
        }
        $this.Fact('Security software found', $rows.ToArray())

        foreach ($p in $products) {
            if ($p.Microsoft) { continue }
            if ($p.Unwanted -and $p.Running) {
                $this.Note('SEC.AV.UNWANTED', [Severity]::Fail, ($p.Name + ' is installed and will most likely block the install'), ($p.Name + ' is running. ' + $p.Note), ('Uninstall ' + $p.Name + ' with its own uninstaller (not just Task Manager), restart Windows, then try again.'), $true)
                continue
            }
            if ($p.Running -and $p.SelfProtected) {
                $this.Note('SEC.AV.SELFPROTECT', [Severity]::Warn, ($p.Name + ' cannot be stopped, even as administrator'), 'The program protects itself from being switched off. If the install stops with error 32 (sharing violation) or hangs while files are copied, it is the first suspect.', 'Pause it from its own settings, or uninstall it with its own uninstaller if you do not need it. If your employer manages it, ask IT.')
            }
            if ($p.Running -and -not $p.Registered -and -not $p.Generic) {
                $this.Note('SEC.AV.UNREGISTERED', [Severity]::Warn, ($p.Name + ' is running but Windows does not list it as an antivirus'), 'Windows Security Center only shows security software that registers itself, so tools that rely on it report "no antivirus" while this program still scans and locks files.', 'Treat it as active security software: pause or remove it before installing.')
            }
            elseif ($p.Running -and $p.Generic) {
                $this.Note('SEC.AV.UNREGISTERED', [Severity]::Info, ('A service that looks like security software is running: ' + $p.Name), 'It is not in the built-in list, so nothing is known about it.', 'If the install gets stuck, pause or remove it first.')
            }
            elseif ($p.Running -and $p.Registered -and $p.Active) {
                $this.Note('SEC.AV.THIRDPARTY', [Severity]::Warn, ('Third-party security software is active: ' + $p.Name), 'Security suites and some "cleaner" tools are a documented cause of Click-to-Run failures such as 30015-25, and can scan every file the installer writes.', 'Pause real-time protection during the install (or exclude the work folder and the Office folders), then turn it back on.')
            }
        }
        if (-not $anyActive) {
            $this.Note('SEC.AV.NONE', [Severity]::Info, 'No active antivirus was found', 'Either none is installed, it is switched off, or it does not register with Windows. This does not stop an install, but the PC is not protected.', '')
        }
        if (Get-Command -Name Get-MpComputerStatus -ErrorAction SilentlyContinue) {
            try {
                $mp = Get-MpComputerStatus -ErrorAction Stop
                $this.Fact('Defender service enabled', [bool]$mp.AMServiceEnabled)
                $this.Fact('Defender real-time protection', [bool]$mp.RealTimeProtectionEnabled)
                $this.Fact('Defender signature age (days)', [int]$mp.AntivirusSignatureAge)
                $this.Fact('Defender tamper protection', [bool]$mp.IsTamperProtected)
            }
            catch { $this.Fact('Defender status', 'unavailable: ' + $_.Exception.Message) }
        }

        $pol = 'SOFTWARE\Policies\Microsoft\Windows\Installer'
        $dm = [RegUtil]::GetInt('HKLM', '64', $pol, 'DisableMSI', 0)
        $this.Fact('Policy DisableMSI (0 never, 1 managed only, 2 always)', $dm)
        $this.Fact('Policy DisableUserInstalls', [RegUtil]::GetInt('HKLM', '64', $pol, 'DisableUserInstalls', 0))
        $this.Fact('Policy AlwaysInstallElevated', [RegUtil]::GetInt('HKLM', '64', $pol, 'AlwaysInstallElevated', 0))
        if ($dm -ge 1) {
            $this.Note('SEC.POLICY.DISABLEMSI', [Severity]::Critical, 'Windows Installer is restricted by policy', 'A policy (DisableMSI) blocks installs; Office components cannot register.', 'Remove or relax the policy (local policy editor / registry) and restart.', $true)
        }
        $srp = [RegUtil]::SubKeyNames('HKLM', '64', 'SOFTWARE\Policies\Microsoft\Windows\SrpV2')
        $safer = [RegUtil]::KeyExists('HKLM', '64', 'SOFTWARE\Policies\Microsoft\Windows\Safer\CodeIdentifiers')
        $this.Fact('AppLocker rule collections', $srp.Count)
        $this.Fact('Software Restriction Policies present', $safer)
        if ($srp.Count -gt 0 -or $safer) {
            $this.Note('SEC.APPLOCKER', [Severity]::Info, 'Application control policy (AppLocker / SRP) is configured', 'It can block setup.exe or Office executables depending on the rules.', 'If installers are blocked, review the policy.')
        }
    }
}

class PowerCheck : DiagCheck {
    PowerCheck([Ctx]$ctx) {
        $this.Ctx = $ctx; $this.Name = 'power'; $this.Title = 'Power: battery'; $this.Category = 'Hardware'; $this.Quick = $true
    }
    [void] Run() {
        $bat = [CimUtil]::Query('Win32_Battery')
        if ($bat.Count -eq 0) {
            $this.Fact('Battery', 'none reported (desktop PC)')
            return
        }
        $b = $bat[0]
        $pct = 100
        try { $pct = [int]$b.EstimatedChargeRemaining } catch { }
        $status = 0
        try { $status = [int]$b.BatteryStatus } catch { }
        $onBattery = ($status -eq 1 -or $status -eq 4 -or $status -eq 5)
        $this.Fact('Battery charge (%)', $pct)
        $this.Fact('Running on battery', $onBattery)
        if ($onBattery -and $pct -lt 25) {
            $this.Note('HW.POWER.BATTERY', [Severity]::Fail, ('On battery with only ' + [string]$pct + '% left'), 'Office installs take a long time. If the battery runs out in the middle, Office can be left half-installed.', 'Plug in the charger before you start.', $true)
        }
        elseif ($onBattery -and $pct -lt 60) {
            $this.Note('HW.POWER.BATTERY', [Severity]::Warn, ('On battery at ' + [string]$pct + '%'), 'The install can take an hour or more. A battery that runs out half-way can leave Office half-installed.', 'Plug in the charger and keep the lid open.')
        }
        elseif ($onBattery) {
            $this.Note('HW.POWER.BATTERY', [Severity]::Info, 'Running on battery', 'Keep the charger connected during the install.', '')
        }
    }
}

class DiskSpeedCheck : DiagCheck {
    DiskSpeedCheck([Ctx]$ctx) {
        $this.Ctx = $ctx; $this.Name = 'diskspeed'; $this.Title = 'Disk write speed (short test)'; $this.Category = 'Hardware'; $this.Quick = $false
    }
    [void] Run() {
        $dir = $this.Ctx.WorkDir
        if ([string]::IsNullOrEmpty($dir) -or $this.Ctx.WorkProblem -or -not [System.IO.Directory]::Exists($dir)) { $dir = [System.IO.Path]::GetTempPath() }
        $mbps = [DiskSpeed]::Measure($dir, 32)
        if ($mbps -lt 0) {
            $this.Fact('Disk write speed', 'could not be measured')
            return
        }
        $this.Fact('Disk write speed (MB/s, 32 MB test)', $mbps)
        if ($mbps -lt 5) {
            $this.Note('HW.DISK.SPEED', [Severity]::Fail, ('The drive is extremely slow (' + [string]$mbps + ' MB/s)'), 'A healthy drive writes 50 MB/s or more. Office writes several gigabytes, so setup can look stuck for hours. A drive this slow is often failing.', 'Check the drive health (SMART) in this report and back up important files. Consider replacing the drive or choosing a work folder on a faster drive.')
        }
        elseif ($mbps -lt 20) {
            $this.Note('HW.DISK.SPEED', [Severity]::Warn, ('The drive is slow (' + [string]$mbps + ' MB/s)'), 'The install will take much longer than usual.', 'Close other programs, and be patient.')
        }
    }
}

