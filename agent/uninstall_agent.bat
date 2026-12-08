@echo off
setlocal EnableExtensions
title LabTrack Agent Uninstaller
net session >nul 2>&1
if errorlevel 1 (
    echo Run this file as administrator: right-click -> Run as administrator.
    pause
    exit /b 1
)
echo Removing LabTrack scheduled tasks...
schtasks /Delete /TN "LabTrack Heartbeat" /F >nul 2>&1
schtasks /Delete /TN "LabTrack Agent (startup)" /F >nul 2>&1
schtasks /Delete /TN "LabTrack Agent" /F >nul 2>&1
echo Removing %ProgramData%\LabTrack ...
rmdir /s /q "%ProgramData%\LabTrack" >nul 2>&1
echo Done. (Python was left installed.)
pause
endlocal
