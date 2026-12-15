@echo off
rem Builds OfficeRescue-Setup.exe. Double-click this file, or run it from a command window.
rem Anything typed after the file name is passed to Build-Installer.ps1, for example: Build-Installer.cmd -Version 2.0.1
setlocal EnableExtensions
set "BUILD_SCRIPT=%~dp0Build-Installer.ps1"

if not exist "%BUILD_SCRIPT%" (
    echo Build-Installer.ps1 was not found next to this file.
    set "BUILD_CODE=4"
    goto :finish
)

powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%BUILD_SCRIPT%" %*
set "BUILD_CODE=%ERRORLEVEL%"

:finish
echo.
if "%BUILD_CODE%"=="0" (
    echo The build finished. The installer is in the dist folder.
) else (
    echo The build stopped with code %BUILD_CODE%. The message above says why.
)

rem Keep the window open when the file was started by a double-click (no words typed after its name).
if "%~1"=="" pause
exit /b %BUILD_CODE%
