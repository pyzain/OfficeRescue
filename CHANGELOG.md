# Changelog

## 2.0.0

Added
- The OfficeRescue window: a start page (what to do, product, apps, language, version, options) and a run page with the steps, a live status, the likely causes and the findings. A double-click launcher (`Start-OfficeRescue.cmd`) and a desktop shortcut (Tools menu).
- A live view of whether setup is working: heartbeat trace, one status word, time since the last sign of life, data written, speed, and a time estimate from the measured download speed. If the engine itself goes quiet the window says so.
- Ranked causes with the evidence behind them, a note when running the tool again would not help, and a note when Windows must restart first.
- A machine-readable event stream (`-EventStream`), a stop request (`-CancelFile`), and scripted demo runs (`-Demo`, `-DemoFast`) that change nothing.
- All Office apps in the app list (Word, Excel, PowerPoint, Outlook, OneNote, Access, Publisher, OneDrive, Teams, Skype for Business) and Visio and Project as extras. Products: Microsoft 365, Office 2024, 2021, LTSC and 2019, and any Office Deployment Tool product id.
- Checks for Arm PCs, restricted PowerShell, battery power and disk write speed.
- `-Mode GuiCheck` builds the window without showing it, plays the demo runs through it and saves a picture of each page.
- Self-tests for the window model, launch options, markup structure and the engine-to-window pipeline; a GitHub Actions workflow; a markup checker and a lint tool.

Changed
- A servicing-session marker on its own is treated as a weak signal and no longer reports a pending restart.
- `Auto` and the window remove stubborn leftovers by hand when the official removal leaves traces (turn off with `-NoEscalate`).
- A failed run in the window always leaves a report behind.

## 1.0.0

First version: a read-only health check, removal of old Office through the Office Deployment Tool and Microsoft's scrubber, a download-then-install flow, a check of which Office version an Excel file needs, and a built-in self-test. Command line only.
