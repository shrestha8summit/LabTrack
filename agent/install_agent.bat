@echo off
setlocal EnableExtensions
title LabTrack Agent Installer

rem ============================================================
rem  Run ONCE on each lab PC:  right-click -> Run as administrator
rem  1. Copies the agent to C:\ProgramData\LabTrack
rem  2. Installs Python if it is missing
rem  3. Sends the first full report to the server
rem  4. Schedules: full report at every startup,
rem     heartbeat ("I am alive") every 5 minutes
rem  Safe to run again to update an older install.
rem ============================================================

pushd "%~dp0" >nul 2>&1
if errorlevel 1 (
    echo Cannot open the folder this file is in.
    goto :end
)
set "SRC=%CD%"

net session >nul 2>&1
if errorlevel 1 (
    echo.
    echo This installer must be run as administrator.
    echo Right-click install_agent.bat and choose "Run as administrator".
    goto :end
)

set "DEST=%ProgramData%\LabTrack"

echo.
echo [1/3] Copying the agent to %DEST% ...
if not exist "%DEST%" mkdir "%DEST%"
for %%F in (scanner.py run_scan.bat agent_run.bat config.ini python-installer.exe) do (
    if exist "%SRC%\%%F" copy /y "%SRC%\%%F" "%DEST%\" >nul
)
if not exist "%DEST%\scanner.py" (
    echo [ERROR] Could not copy the files. Copy this whole folder to the PC and run it from there.
    goto :end
)

echo.
echo [2/3] Checking Python and sending the first report...
set NOPAUSE=1
call "%DEST%\run_scan.bat" --send

echo.
echo [3/3] Scheduling automatic reports...
rem remove the task used by the previous version (full scan every 30 min)
schtasks /Delete /TN "LabTrack Agent" /F >nul 2>&1
schtasks /Create /TN "LabTrack Heartbeat" /TR "\"%DEST%\agent_run.bat\" heartbeat" /SC MINUTE /MO 5 /RU SYSTEM /RL HIGHEST /F >nul
set "E1=%errorlevel%"
schtasks /Create /TN "LabTrack Agent (startup)" /TR "\"%DEST%\agent_run.bat\" full" /SC ONSTART /DELAY 0002:00 /RU SYSTEM /RL HIGHEST /F >nul
set "E2=%errorlevel%"
if "%E1%%E2%"=="00" (
    echo       Done. This PC will now report automatically.
) else (
    echo [ERROR] Could not create the scheduled tasks. Make sure you ran this as administrator.
)

:end
popd >nul 2>&1
echo.
pause
endlocal
