@echo off
rem ---------------------------------------------------------------------------
rem  OfficeRescue launcher. Double-click this file to open OfficeRescue.
rem  It starts OfficeRescue.ps1 (the file next to this one) with the settings
rem  that always work: no script-policy problems, a window that can show itself.
rem  Any extra words you type after the file name are handed to OfficeRescue,
rem  for example:  Start-OfficeRescue.cmd -Mode Diagnose
rem ---------------------------------------------------------------------------
setlocal EnableExtensions
set "OR_SCRIPT=%~dp0OfficeRescue.ps1"
set "OR_LOG=%TEMP%\OfficeRescue-launch.log"
rem Windows PowerShell by its full path, so no other program called powershell.exe can stand in for it.
set "OR_PS=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if not exist "%OR_PS%" set "OR_PS=powershell.exe"

if not exist "%OR_SCRIPT%" goto :missing

rem Files from the internet carry a "blocked" mark; take it off so Windows does not ask or refuse.
"%OR_PS%" -NoProfile -ExecutionPolicy Bypass -Command "Unblock-File -LiteralPath $env:OR_SCRIPT -ErrorAction SilentlyContinue" >nul 2>&1

"%OR_PS%" -NoProfile -ExecutionPolicy Bypass -STA -File "%OR_SCRIPT%" -HideConsole %* 2>"%OR_LOG%"
set "OR_CODE=%ERRORLEVEL%"

if "%OR_CODE%"=="0" goto :done
if "%OR_CODE%"=="3" goto :done
if "%OR_CODE%"=="10" goto :done
goto :failed

:done
if exist "%OR_LOG%" for %%A in ("%OR_LOG%") do if %%~zA==0 del "%OR_LOG%" >nul 2>&1
exit /b %OR_CODE%

:missing
echo.
echo  OfficeRescue.ps1 was not found next to this file.
echo.
echo  If you opened this file from inside a ZIP folder, close it, then
echo  right-click the ZIP file and choose "Extract All", and open
echo  Start-OfficeRescue.cmd from the new folder.
echo.
pause
exit /b 2

:failed
rem The window may be hidden by now, so say what happened in a message box.
"%OR_PS%" -NoProfile -ExecutionPolicy Bypass -Command "Add-Type -AssemblyName PresentationFramework; $nl = [Environment]::NewLine; $m = 'OfficeRescue stopped before it could start (code ' + $env:OR_CODE + ').' + $nl + $nl + 'Things to try:' + $nl + '1. Extract the whole ZIP first, then open Start-OfficeRescue.cmd again.' + $nl + '2. Move the folder to a short path such as C:\OfficeRescue.' + $nl + '3. If it still fails, send the text saved in this file to the person helping you:' + $nl + $env:OR_LOG; [void][System.Windows.MessageBox]::Show($m, 'OfficeRescue', 'OK', 'Warning')" >nul 2>&1
if errorlevel 1 (
  echo.
  echo  OfficeRescue stopped before it could start ^(code %OR_CODE%^).
  echo  Details were saved in: %OR_LOG%
  echo.
  pause
)
exit /b %OR_CODE%
