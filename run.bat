@echo off
rem ============================================================
rem  Tahriyat system launcher (Windows 7 / 10)
rem  1) finds Python 3.8+   2) installs python-docx (offline wheels first)
rem  3) starts the local web server
rem ============================================================
chcp 65001 >nul
cd /d "%~dp0"
title Tahriyat System

set "PY_CMD="

rem --- find a usable Python (3.8 or newer) ---
call :try_py "py -3"
if not defined PY_CMD call :try_py "python"
if not defined PY_CMD call :try_py "python3"

if not defined PY_CMD (
    echo.
    echo [ERROR] Python 3.8 or newer was not found.
    echo.
    echo   Windows 7  : install Python 3.8.10 ^(last version that supports Windows 7^)
    echo   Windows 10 : install Python 3.8 or newer
    echo   Download   : https://www.python.org/downloads/windows/
    echo   IMPORTANT  : tick "Add Python to PATH" in the installer, then run this file again.
    echo.
    pause
    exit /b 1
)

rem --- install requirements only when python-docx is missing ---
%PY_CMD% -c "import docx" >nul 2>&1
if errorlevel 1 (
    echo Installing requirements ^(first run only^)...

    rem make sure pip exists
    %PY_CMD% -m pip --version >nul 2>&1
    if errorlevel 1 %PY_CMD% -m ensurepip --default-pip >nul 2>&1

    rem 1) offline: wheels folder shipped with the system
    if exist "wheels\" (
        %PY_CMD% -m pip install --no-index --find-links="wheels" -r requirements.txt
    )

    rem 2) online fallback
    %PY_CMD% -c "import docx" >nul 2>&1
    if errorlevel 1 (
        echo Offline install did not work, trying the internet...
        %PY_CMD% -m pip install -r requirements.txt
    )

    %PY_CMD% -c "import docx" >nul 2>&1
    if errorlevel 1 (
        echo.
        echo [ERROR] Could not install python-docx.
        echo   - Check that the "wheels" folder is next to run.bat, or connect to the internet.
        echo   - On Windows 7 you may also need the "Visual C++ 2015-2022 Redistributable" and
        echo     Windows update KB2999226 ^(Universal C Runtime^).
        echo.
        pause
        exit /b 1
    )
)

%PY_CMD% app.py %*
if errorlevel 1 (
    echo.
    echo [ERROR] The server stopped with an error. See the "logs" folder for details.
)
pause
exit /b 0

:try_py
rem %~1 = candidate command; sets PY_CMD when it is Python >= 3.8
%~1 -c "import sys; sys.exit(0 if sys.version_info >= (3, 8) else 1)" >nul 2>&1
if not errorlevel 1 set "PY_CMD=%~1"
goto :eof
