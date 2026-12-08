@echo off
cd /d "%~dp0"
title LabTrack Server

set "PY="
py -3 --version >nul 2>&1 && set "PY=py -3"
if not defined PY python --version >nul 2>&1 && set "PY=python"
if not defined PY (
    echo Python was not found on this PC.
    echo Run run_scan.bat from the agent folder once - it installs Python - then start this again.
    pause
    exit /b 1
)

net session >nul 2>&1
if %errorlevel% equ 0 (
    netsh advfirewall firewall show rule name="LabTrack Server" >nul 2>&1 || netsh advfirewall firewall add rule name="LabTrack Server" dir=in action=allow protocol=TCP localport=8000 >nul
) else (
    echo [note] Not running as administrator, so the firewall rule was not added.
    echo        If lab PCs cannot connect, right-click this file and Run as administrator once.
    echo.
)

%PY% server.py
pause
