## Download

**[OfficeRescue-Setup.exe](https://github.com/pyzain/OfficeRescue/releases/download/v@@VERSION@@/OfficeRescue-Setup.exe)** for Windows 10 and 11. Open it and follow the pages; at the end OfficeRescue opens.

OfficeRescue fixes Microsoft Office installs that will not finish. It checks the PC and repairs what stands in the way, removes the broken Office the official way, installs a fresh copy, and shows at every moment whether anything is really happening. It never activates, cracks or licenses Office.

### Install in 3 steps

1. Download `OfficeRescue-Setup.exe` (above). If your browser asks whether to keep the file, choose **Keep**.
2. Open it. If Windows says **"Windows protected your PC"**, click **More info**, then **Run anyway**.
3. Follow the pages. If Windows asks "Do you want to allow this app to make changes?", click **Yes**, then press **Check this PC** in the window. Tick what it offers to fix, then choose **Step 2: Fix Office for me**.

### Why does Windows warn about it?

The installer is free and not signed with a paid code-signing certificate, so Windows SmartScreen and some antivirus programs warn about every new program like that. The code is public, and GitHub built this file from it (see the **installer** workflow under **Actions**).

To check that the file you have is the one GitHub built, run this in PowerShell and compare it with `SHA256SUMS.txt` (attached below):

```powershell
Get-FileHash .\OfficeRescue-Setup.exe -Algorithm SHA256
```

### Already installed?

Open the new `OfficeRescue-Setup.exe` over it. There is nothing to uninstall first: Setup updates the copy that is there, in the same folder, and puts back anything that went missing. Close OfficeRescue first if it is open. If you pinned OfficeRescue to the taskbar before version 2.1, unpin it and pin it again once, so the taskbar shows OfficeRescue's own icon.

### To remove it

Open Settings > Apps, find OfficeRescue in the list and click Uninstall.

### What changed

See [CHANGELOG.md](https://github.com/pyzain/OfficeRescue/blob/main/CHANGELOG.md).
