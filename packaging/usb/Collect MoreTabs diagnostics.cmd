@echo off
setlocal EnableExtensions DisableDelayedExpansion
if /i "%~1"=="/embedded" goto :embedded
pushd "%~dp0" || exit /b 1
if /i "%~1"=="/finish" goto :finish
if not exist "MoreTabs-Diagnostics\." mkdir "MoreTabs-Diagnostics"
if not exist "MoreTabs-Diagnostics\." goto :unwritable
:newRun
set "report=MoreTabs-Diagnostics\Run-%RANDOM%-%RANDOM%"
mkdir "%report%" 2>nul
if errorlevel 1 (
    if exist "%report%\." goto :newRun
    goto :unwritable
)
>"%report%\summary.txt" echo MoreTabs Private Beta USB diagnostics
if errorlevel 1 goto :unwritable
>>"%report%\summary.txt" echo Started: %DATE% %TIME% local time.
if /i "%~1"=="/prepare" (
    >>"%report%\summary.txt" echo Mode: installation
) else (
    >>"%report%\summary.txt" echo Mode: collect recent events only
)
:systemInfo
set "sys=%SystemRoot%\System32"
(
    ver
    echo Process architecture: %PROCESSOR_ARCHITECTURE%
    if defined PROCESSOR_ARCHITEW6432 echo Native architecture: %PROCESSOR_ARCHITEW6432%
    "%sys%\reg.exe" query "HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion" /v CurrentBuildNumber /reg:64
    "%sys%\reg.exe" query "HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion" /v UBR /reg:64
    "%sys%\reg.exe" query "HKLM\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full" /v Release /reg:64
    "%sys%\reg.exe" query "HKLM\SOFTWARE\Microsoft\Office\ClickToRun\Configuration" /v Platform /reg:64
    "%sys%\reg.exe" query "HKLM\SOFTWARE\Microsoft\Office\ClickToRun\Configuration" /v VersionToReport /reg:64
    "%sys%\reg.exe" query "HKCR\OneNote.Application\CLSID" /ve /reg:64
    "%sys%\reg.exe" query "HKCU\Software\MoreNotes\Modules\MoreTabs" /v Version /reg:64
) >"%report%\system.txt" 2>&1
if /i "%~1"=="/prepare" (
    popd
    endlocal & set "report=%report%" & exit /b 0
)
:finish
if not defined report goto :unwritable
if not exist "%report%\summary.txt" goto :unwritable
echo Collecting Windows installation and application-control events...
set "recent=TimeCreated[timediff(@SystemTime) <= 1800000]"
call :events "Microsoft-Windows-CodeIntegrity/Operational" "code-integrity" "EventID=3077 or EventID=3033 or EventID=3076"
call :events "Microsoft-Windows-AppLocker/MSI and Script" "installer-policy" "EventID=8007 or EventID=8029"
call :events "Microsoft-Windows-AppLocker/EXE and DLL" "executable-policy" "EventID=8004"
call :events "Application" "windows-installer" "Provider[@Name='MsiInstaller']"
call :events "Application" "moretabs-crashes" "Provider[@Name='Application Error'] and EventID=1000" " and EventData[Data[@Name='AppName']='MoreTabs.exe']"
>>"%report%\summary.txt" echo MoreTabs registered version at collection:
"%SystemRoot%\System32\reg.exe" query "HKCU\Software\MoreNotes\Modules\MoreTabs" /v Version /reg:64 >>"%report%\summary.txt" 2>&1
>>"%report%\summary.txt" echo MoreNotes Tray registered version at collection:
"%SystemRoot%\System32\reg.exe" query "HKCU\Software\MoreNotes\Modules\MoreNotes.Tray" /v Version /reg:64 >>"%report%\summary.txt" 2>&1
"%SystemRoot%\System32\tasklist.exe" /fi "IMAGENAME eq MoreNotes.Tray.exe" /fo csv /nh >"%report%\tray-process.txt" 2>&1
>>"%report%\summary.txt" echo Finished: %DATE% %TIME% local time.
if /i "%~1"=="/embedded" goto :done
if /i "%~1"=="/finish" (
    popd
    exit /b 0
)
echo Diagnostics saved in "%CD%\%report%"
popd
pause
exit /b 0
:embedded
pushd "%MORETABS_SETUP_REPORT%" || exit /b 1
set "report=."
if not exist "summary.txt" goto :doneError
goto :systemInfo
:doneError
popd
exit /b 1
:done
popd
exit /b 0
:events
"%SystemRoot%\System32\wevtutil.exe" qe "%~1" /q:"*[System[(%~3) and %recent%]%~4]" /rd:true /c:40 /f:xml /e:Events >"%report%\%~2.xml" 2>>"%report%\collection-errors.txt"
if errorlevel 1 (
    >>"%report%\summary.txt" echo %~2: Windows could not read this event channel. See collection-errors.txt.
) else (
    >>"%report%\summary.txt" echo %~2: queried up to 40 recent events from the preceding 30 minutes.
)
exit /b 0
:unwritable
echo Could not open a diagnostics folder beside the installer.
popd
if "%~1"=="" pause
exit /b 1
