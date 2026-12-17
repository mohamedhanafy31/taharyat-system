@echo off
setlocal EnableExtensions EnableDelayedExpansion
cd /d "%~dp0"
title Tahriyat System - Online Setup

rem ============================================================
rem  Online setup (Windows 7 / 10 / 11)
rem   1) if Python 3.8+ is missing: opens the right Python download
rem      page/installer in your browser and WAITS
rem   2) after you install Python, type  ok  and press Enter
rem   3) installs everything else (python-docx) and offers to start
rem ============================================================

echo.
echo ================== Tahriyat System setup ==================
echo.

call :find_python
if defined PY_CMD (
    echo Python found: %PY_CMD%
    goto :install_packages
)

rem ---------- Python is missing: pick the right version ----------
set "WINVER="
set "VERNUM="
for /f "tokens=2 delims=[]" %%v in ('ver') do for %%w in (%%v) do set "VERNUM=%%w"
for /f "tokens=1,2 delims=." %%a in ("%VERNUM%") do set "WINVER=%%a.%%b"
if defined TAHRIYAT_WINVER set "WINVER=%TAHRIYAT_WINVER%"
if not defined WINVER set "WINVER=unknown"

set "ARCH=amd64"
if /i "%PROCESSOR_ARCHITECTURE%"=="x86" if not defined PROCESSOR_ARCHITEW6432 set "ARCH=win32"

set "PY_URL="
set "PY_NAME="
if "%WINVER%"=="6.1" (
    rem Windows 7 SP1: 3.8.10 is the last Python that supports it
    set "PY_NAME=Python 3.8.10"
    if "%ARCH%"=="amd64" (set "PY_URL=https://www.python.org/ftp/python/3.8.10/python-3.8.10-amd64.exe") else (set "PY_URL=https://www.python.org/ftp/python/3.8.10/python-3.8.10.exe")
) else (
    set "PY_NAME=Python 3.12.10"
    if "%ARCH%"=="amd64" (set "PY_URL=https://www.python.org/ftp/python/3.12.10/python-3.12.10-amd64.exe") else (set "PY_URL=https://www.python.org/ftp/python/3.12.10/python-3.12.10.exe")
)
if "%WINVER%"=="6.0" (
    echo [ERROR] Windows Vista or older is not supported.
    pause
    exit /b 1
)

echo Python 3.8 or newer was NOT found on this computer.
echo.
echo   Windows version : %WINVER%  ^(6.1 = Windows 7^)
echo   Required Python : %PY_NAME% ^(%ARCH%^)
echo   Download link   : %PY_URL%
echo.
echo Opening the download in your browser now...
start "" "%PY_URL%"
echo.
echo ------------------------------------------------------------
echo  1. Run the downloaded installer.
echo  2. IMPORTANT: tick "Add Python to PATH" at the bottom of the
echo     first installer screen, then click "Install Now".
echo  3. When the installer says "Setup was successful", come back
echo     here and type  ok  then press Enter.
echo     ^(type  exit  to cancel^)
echo ------------------------------------------------------------

:wait_ok
set "ANS="
set /p "ANS=Type ok after Python is installed: "
if /i "!ANS!"=="exit" exit /b 1
if /i not "!ANS!"=="ok" goto :wait_ok

set "PY_CMD="
call :find_python
if not defined PY_CMD (
    echo.
    echo [X] Python was still not found.
    echo     - Make sure the installer finished successfully.
    echo     - If you forgot "Add Python to PATH", run the installer again and
    echo       choose Modify / Repair, or just close this window and run
    echo       "setup online.bat" again.
    echo.
    goto :wait_ok
)
echo Python found: %PY_CMD%

:install_packages
echo.
echo Installing the remaining requirements...

"%PY_CMD%" -m pip --version >nul 2>&1
if errorlevel 1 "%PY_CMD%" -m ensurepip --default-pip >nul 2>&1

rem 1) offline wheels shipped with the system (fast, no internet needed)
if exist "wheels\" (
    "%PY_CMD%" -m pip install --no-index --find-links="wheels" -r requirements.txt
)

rem 2) online fallback
"%PY_CMD%" -c "import docx" >nul 2>&1
if errorlevel 1 (
    echo Offline install did not work, downloading from the internet...
    "%PY_CMD%" -m pip install --upgrade pip >nul 2>&1
    "%PY_CMD%" -m pip install -r requirements.txt
)

"%PY_CMD%" -c "import docx" >nul 2>&1
if errorlevel 1 (
    echo.
    echo [ERROR] Could not install python-docx.
    echo   - Check your internet connection and run this file again.
    echo   - On Windows 7 you may also need the "Visual C++ 2015-2022 Redistributable"
    echo     and Windows update KB2999226 ^(Universal C Runtime^).
    echo.
    pause
    exit /b 1
)

echo.
echo ============================================================
echo  Setup finished successfully.
echo  To start the system later, double-click  run.bat
echo ============================================================
echo.
set "GO="
set /p "GO=Start the system now? (y/n): "
if /i "!GO!"=="y" (
    call "%~dp0run.bat"
)
exit /b 0


rem ------------------------------------------------------------
rem  :find_python  -> sets PY_CMD to a full command/path of a
rem  Python >= 3.8 (checks PATH, the py launcher, then the usual
rem  install folders, because PATH of THIS window is not refreshed
rem  right after installing Python)
rem ------------------------------------------------------------
:find_python
set "PY_CMD="
for %%C in (python py) do (
    if not defined PY_CMD (
        %%C -c "import sys; sys.exit(0 if sys.version_info >= (3, 8) else 1)" >nul 2>&1
        if not errorlevel 1 (
            for /f "delims=" %%P in ('%%C -c "import sys; print(sys.executable)"') do set "PY_CMD=%%P"
        )
    )
)
if defined PY_CMD goto :eof
for %%D in (
    "%LocalAppData%\Programs\Python\Python313"
    "%LocalAppData%\Programs\Python\Python312"
    "%LocalAppData%\Programs\Python\Python311"
    "%LocalAppData%\Programs\Python\Python310"
    "%LocalAppData%\Programs\Python\Python39"
    "%LocalAppData%\Programs\Python\Python38"
    "%LocalAppData%\Programs\Python\Python38-32"
    "%ProgramFiles%\Python313"
    "%ProgramFiles%\Python312"
    "%ProgramFiles%\Python311"
    "%ProgramFiles%\Python310"
    "%ProgramFiles%\Python39"
    "%ProgramFiles%\Python38"
    "C:\Python312"
    "C:\Python311"
    "C:\Python310"
    "C:\Python39"
    "C:\Python38"
) do (
    if not defined PY_CMD if exist "%%~D\python.exe" (
        "%%~D\python.exe" -c "import sys; sys.exit(0 if sys.version_info >= (3, 8) else 1)" >nul 2>&1
        if not errorlevel 1 set "PY_CMD=%%~D\python.exe"
    )
)
goto :eof
