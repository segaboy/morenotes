@echo off
setlocal EnableExtensions DisableDelayedExpansion
title MoreTabs Private Beta - USB diagnostic install
pushd "%~dp0" || exit /b 1
set "report="
call "Collect MoreTabs diagnostics.cmd" /prepare
if errorlevel 1 goto :noReport
set "result=0"
set "reboot=0"
set "trayExe=%LocalAppData%\Programs\MoreNotes\Tray\MoreNotes.Tray.exe"
echo Installing MoreTabs Private Beta and MoreNotes Tray. Keep the USB drive connected.
echo Diagnostics folder: "%CD%\%report%"
call :checkPackage "@@PACKAGE@@" "@@SHA256@@" package-hash
if errorlevel 1 goto :invalid
call :checkPackage "@@TRAY_PACKAGE@@" "@@TRAY_SHA256@@" tray-hash
if errorlevel 1 goto :invalid
set "moduleExe=%LocalAppData%\Programs\MoreNotes\MoreTabs\MoreTabs.exe"
call :installModule MoreTabs @@VERSION@@ "@@PACKAGE@@" install
set "result=%errorlevel%"
if not "%result%"=="0" goto :finish
set "moduleExe=%trayExe%"
call :installModule MoreNotes.Tray @@TRAY_VERSION@@ "@@TRAY_PACKAGE@@" tray-install "MORENOTES_NOSTART=1"
set "result=%errorlevel%"
if not "%result%"=="0" goto :finish
if not "%reboot%"=="0" (
    set "result=%reboot%"
    echo Restart Windows to finish installation. MoreNotes Tray starts at sign-in.
    goto :finish
)
start "" "%trayExe%"
set "result=%errorlevel%"
if not "%result%"=="0" goto :finish
echo Look for MoreNotes under the hidden-icons arrow by the clock.
echo Right-click its icon and choose Uninstall to remove either component.
if exist "Uninstall MoreTabs Beta.exe" echo You can also open Uninstall MoreTabs Beta from Start or this USB folder.
goto :finish
:invalid
set "result=2"
:finish
>>"%report%\summary.txt" echo USB setup exit code: %result%
call "Collect MoreTabs diagnostics.cmd" /finish
echo Keep the entire folder: "%CD%\%report%"
popd
pause
exit /b %result%
:noReport
echo Setup needs a writable folder on the USB drive. Installation was skipped.
popd
pause
exit /b 1

:checkPackage
>>"%report%\summary.txt" echo Package: %~1   Expected SHA-256: %~2
if not exist "%~1" (
    echo Missing %~1. Extract the entire kit to the USB drive.
    >>"%report%\summary.txt" echo Missing %~1. Installation was skipped.
    exit /b 1
)
"%SystemRoot%\System32\certutil.exe" -hashfile "%~1" SHA256 >"%report%\%~3.txt" 2>&1
if errorlevel 1 (
    >>"%report%\summary.txt" echo Hash check unavailable for %~1. See %~3.txt.
    exit /b 0
)
"%SystemRoot%\System32\findstr.exe" /i /x /c:"%~2" "%report%\%~3.txt" >nul
if not errorlevel 1 exit /b 0
echo The hash of %~1 did not match. Copy the kit again.
>>"%report%\summary.txt" echo The hash of %~1 did not match. Installation was skipped.
exit /b 1

:installModule
"%SystemRoot%\System32\reg.exe" query "HKCU\Software\MoreNotes\Modules\%~1" /v Version /reg:64 >"%report%\%~1-before.txt" 2>&1
if exist "%moduleExe%" for /f "usebackq tokens=1,2,*" %%A in ("%report%\%~1-before.txt") do (
    if /i "%%A"=="Version" if /i "%%B"=="REG_SZ" if "%%C"=="%~2" (
        echo %~1 %~2 is already installed.
        >>"%report%\summary.txt" echo %~1 %~2 is already installed. Skipped maintenance.
        exit /b 0
    )
)
>>"%report%\summary.txt" echo Starting Windows Installer for %~1 at %DATE% %TIME% local time.
"%SystemRoot%\System32\msiexec.exe" /i "%CD%\%~3" /norestart /L*V! "%CD%\%report%\%~4.log" %~5
set "msiExit=%errorlevel%"
echo %~1 Windows Installer exit code: %msiExit%
>>"%report%\summary.txt" echo %~1 Windows Installer exit code: %msiExit%
if "%msiExit%"=="3010" set "reboot=%msiExit%"
if "%msiExit%"=="1641" set "reboot=%msiExit%"
if "%msiExit%"=="3010" exit /b 0
if "%msiExit%"=="1641" exit /b 0
exit /b %msiExit%
