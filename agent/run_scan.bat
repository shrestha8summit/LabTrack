@echo off
setlocal EnableExtensions EnableDelayedExpansion
cd /d "%~dp0"
title LabTrack Scanner

rem ============================================================
rem  LabTrack launcher
rem  1. Checks if Python is installed
rem  2. If not, installs it (offline installer next to this file,
rem     or downloads from python.org, or winget as last resort)
rem  3. Runs scanner.py
rem
rem  Optional: put "python-installer.exe" (from python.org) in this
rem  folder for PCs that have no internet.
rem ============================================================

set "PY_VERSION=3.12.10"
set "PYTHON="

echo.
echo [1/3] Checking for Python...
call :find_python
if defined PYTHON goto :run

echo       Python not found.
echo.
echo [2/3] Installing Python %PY_VERSION% ...
call :ensure_admin
call :install_python
if errorlevel 1 goto :end
call :find_python
if not defined PYTHON (
    echo.
    echo [ERROR] Python is still not available after installation.
    echo         Install Python 3.8 or newer manually from python.org, then run this file again.
    goto :end
)

:run
echo       Using: %PYTHON%
echo.
echo [3/3] Scanning this computer...
echo.
%PYTHON% "%~dp0scanner.py" %*
if errorlevel 1 (
    echo.
    echo [ERROR] The scanner reported a problem. See the messages above.
)
goto :end


rem ------------------------------------------------------------
:find_python
set "PYTHON="
for %%C in ("py -3" "python") do (
    if not defined PYTHON (
        %%~C -c "import sys; sys.exit(sys.version_info < (3, 8))" >nul 2>&1
        if !errorlevel! equ 0 set "PYTHON=%%~C"
    )
)
if defined PYTHON exit /b 0
rem PATH may not be refreshed right after an install, so check the usual folders
for %%P in (
    "%ProgramFiles%\Python312\python.exe"
    "%ProgramFiles%\Python313\python.exe"
    "%ProgramFiles%\Python311\python.exe"
    "%LocalAppData%\Programs\Python\Python312\python.exe"
    "%LocalAppData%\Programs\Python\Python313\python.exe"
    "%LocalAppData%\Programs\Python\Python311\python.exe"
) do (
    if not defined PYTHON if exist %%P set "PYTHON=%%~P"
)
if defined PYTHON set PYTHON="%PYTHON%"
exit /b 0


rem ------------------------------------------------------------
:ensure_admin
net session >nul 2>&1
if %errorlevel% equ 0 exit /b 0
echo       Administrator rights are needed to install Python.
echo       A permission prompt will appear - click Yes.
powershell -NoProfile -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
exit


rem ------------------------------------------------------------
:install_python
set "INSTALLER=%~dp0python-installer.exe"
if exist "%INSTALLER%" (
    echo       Using offline installer: python-installer.exe
    goto :do_install
)

set "INSTALLER=%TEMP%\labtrack-python-installer.exe"
set "PY_FILE=python-%PY_VERSION%-amd64.exe"
if /i "%PROCESSOR_ARCHITECTURE%"=="ARM64" set "PY_FILE=python-%PY_VERSION%-arm64.exe"
if /i "%PROCESSOR_ARCHITECTURE%"=="x86" if not defined PROCESSOR_ARCHITEW6432 set "PY_FILE=python-%PY_VERSION%.exe"

echo       Downloading %PY_FILE% from python.org ...
powershell -NoProfile -Command "[Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12; try { Invoke-WebRequest -UseBasicParsing -Uri 'https://www.python.org/ftp/python/%PY_VERSION%/%PY_FILE%' -OutFile '%INSTALLER%'; exit 0 } catch { exit 1 }"
if errorlevel 1 (
    echo       Download failed. Trying winget instead...
    where winget >nul 2>&1
    if errorlevel 1 (
        echo.
        echo [ERROR] No internet download and no winget available.
        echo         Download %PY_FILE% on another PC, rename it to python-installer.exe,
        echo         put it in this folder, and run this file again.
        exit /b 1
    )
    winget install -e --id Python.Python.3.12 --silent --scope machine --accept-package-agreements --accept-source-agreements
    exit /b 0
)

:do_install
echo       Installing (this takes a minute, please wait)...
start /wait "" "%INSTALLER%" /quiet InstallAllUsers=1 PrependPath=1 Include_launcher=1 Include_pip=1 Include_test=0 Include_doc=0 Shortcuts=0
if errorlevel 1 (
    echo       Installer returned an error code. Continuing to check whether Python works...
) else (
    echo       Python installed.
)
exit /b 0


rem ------------------------------------------------------------
:end
echo.
if not defined NOPAUSE pause
endlocal
exit /b 0
