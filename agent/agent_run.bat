@echo off
rem Run by the scheduled tasks.
rem   agent_run.bat heartbeat  -> tiny "I am alive" message (every 5 minutes)
rem   agent_run.bat full       -> full hardware scan + report (at startup)
set NOPAUSE=1
if /i "%~1"=="full" (
    call "%~dp0run_scan.bat" --send --quiet > "%~dp0agent.log" 2>&1
) else (
    call "%~dp0run_scan.bat" --heartbeat --quiet > "%~dp0heartbeat.log" 2>&1
)
exit /b 0
