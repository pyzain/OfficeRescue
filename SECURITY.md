# Security

OfficeRescue runs with administrator rights, because removing and installing Office needs them. This page says what it does with those rights and how to report a problem.

## Reporting a problem

Please do not describe a security problem in a public issue.

- On GitHub, open the **Security** tab of this repository and choose **Report a vulnerability**. Only the author sees the report.
- If that button is not there, open an issue titled "Security report" without any details, and the author will contact you.

Say which version you used (the window shows it at the top right), what you did, and what happened. Only the latest release is supported; fixes go into a new release.

## What OfficeRescue runs

- Only Microsoft's own programs: the Office Deployment Tool (`setup.exe`) and, when the official removal leaves traces, the command-line Support and Recovery Assistant. Before either runs, its Authenticode signature must be valid and signed by Microsoft Corporation; anything else is rejected (unless you start OfficeRescue with `-SkipSignatureCheck` yourself).
- They run from the work folder, `%ProgramData%\OfficeRescue`, which only Administrators and SYSTEM can change. Any account on a PC may create folders in ProgramData, so an existing work folder is checked first. Its owner must be Administrators, SYSTEM or the account OfficeRescue runs as. No other account may be able to write to it. Nothing directly inside it may belong to another account or be a link. A folder that fails the check is moved aside and a new one is made with a protected permission list from the start. If no safe folder can be made, nothing that removes or installs Office starts.
- PowerShell and the Windows tools it uses are started by their full paths, never looked up through `PATH` or the current folder.

Like every program that runs as administrator, OfficeRescue's own window (and the file dialog of its Excel check) has administrator rights. If you type an administrator password so that someone with a standard account can use it, you give that person administrator rights for as long as the window is open.

## What it changes

- Repairs run only after you tick them and confirm (or name them with `-Mode Repair -Fix`). "Fix Office for me" makes a few quick, harmless ones by itself and says so before it starts: switching disabled services back on, setting the clock, clearing the DNS cache, removing a system proxy that does not answer, recreating a missing TEMP folder and removing an Office update source that points to a folder that no longer exists. Every repair uses Windows' own tools (sc, w32tm, ipconfig, netsh, chkdsk, fsutil, winmgmt, DISM, sfc, Office's own repair). Registry values and the hosts file are copied to the work folder before they are changed. On a PC joined to a domain or to Microsoft Entra ID, proxy, TLS and policy settings are left alone.
- "Free up disk space" deletes only files older than two days (a week in Windows\Temp) in the temporary folders, Windows Update's download folder and the update-sharing cache. It never follows a link or leaves those folders. The Recycle Bin is only emptied when that is ticked on its own.

- It deletes folders only from a fixed list: the Office program folders, the Click-to-Run folders and its own work folder. A folder that is a link or junction is refused, so a deletion cannot be sent somewhere else. Registry keys are exported before the manual clean-up removes them, and only keys under a fixed list of Office locations can be removed.
- Your documents and Outlook data files are not touched. Open Office programs are closed before Office is removed, and the window names them first so you can save your work.
- It never activates, cracks or licenses Office, and never reads product keys.

## What it sends

No data about you or the PC. It only contacts Microsoft: it downloads from `www.microsoft.com`, `download.microsoft.com`, `officecdn.microsoft.com` and `aka.ms`, and checks that `c2rsetup.officeapps.live.com` and `go.microsoft.com` can be reached. Reports stay on the PC. Before they are written, user and computer names, SIDs, e-mail, IP and MAC addresses, network paths and anything shaped like a product key are replaced.

## The installer

`OfficeRescue-Setup.exe` is built from this repository by the `installer` workflow on GitHub, and each release lists its SHA-256 checksum (`SHA256SUMS.txt`). It is not code-signed, so Windows SmartScreen warns about it; compare the checksum if you want to be sure the file is the published one:

```powershell
(Get-FileHash .\OfficeRescue-Setup.exe -Algorithm SHA256).Hash
```
