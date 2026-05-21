@echo off
setlocal EnableDelayedExpansion

REM ── Setup Character for Animation ────────────────────────────
REM Generate a Carriage Return character to allow overwriting the current line
for /f %%a in ('copy /Z "%~f0" nul') do set "CR=%%a"

cd /d "%~dp0"

echo.
echo ============================================================
echo   Should-Cost ^& Vendor Analysis Dashboard
echo ============================================================
echo.

REM ── Locate Python ──────────────────────────────────────────
set PYCMD=
where python >nul 2>nul && set PYCMD=python
if "%PYCMD%"=="" where py >nul 2>nul && set PYCMD=py -3

if "%PYCMD%"=="" (
    echo ERROR: Python is not installed or not on PATH.
    echo.
    echo  1. Download Python 3.10 or newer from https://python.org
    echo  2. During install, tick "Add Python to PATH"
    echo  3. Re-run this file.
    echo.
    pause
    exit /b 1
)

REM ── Create virtualenv on first run ─────────────────────────
if not exist ".venv" (
    echo First run — creating virtual environment...
    %PYCMD% -m venv .venv
    if errorlevel 1 (
        echo ERROR: Failed to create virtual environment.
        pause
        exit /b 1
    )
)

REM ── Activate and install deps ──────────────────────────────
call ".venv\Scripts\activate.bat"

REM Clean up any old temp files
del /q .pip_done.tmp 2>nul

REM Run pip in the background so we can show an animation simultaneously
start /b cmd /c "python -m pip install --quiet --disable-pip-version-check --upgrade pip && python -m pip install --quiet --disable-pip-version-check -r requirements.txt >nul 2>&1 & echo done > .pip_done.tmp"

REM Spinner Animation Array (Quoted to prevent batch parsing errors with the pipe character)
set spinner="-" "\" "|" "/"

:spinner_loop
for %%A in (%spinner%) do (
    REM Break the loop if the background pip installation is finished
    if exist .pip_done.tmp goto :spinner_done
    
    REM Print the spinner and overwrite the line using the CR character (%%~A removes the quotes)
    <nul set /p "=[%%~A] Checking and installing dependencies... !CR!"
    
    REM Create a ~100ms delay using an unreachable IP address ping trick
    ping 192.0.2.0 -n 1 -w 100 >nul
)
goto :spinner_loop

:spinner_done
REM Clean up the temp file and print a success message
del /q .pip_done.tmp 2>nul
<nul set /p "=[*] Dependencies up to date!                             !CR!"
echo [*] Dependencies up to date!

echo.

REM ── Boot Progress Bar Animation ────────────────────────────
set "bar="
set "spaces=                    "

REM Create a smooth filling progress bar
for /L %%I in (1,1,20) do (
    set "bar=!bar!#"
    set "left=!spaces:~%%I!"
    set /a "pct=%%I * 5"
    
    <nul set /p "=Booting: [!bar!!left!] !pct!%% !CR!"
    
    REM ~50ms delay per frame for visual effect
    ping 192.0.2.0 -n 1 -w 50 >nul
)
echo Booting: [####################] 100%%
echo.

REM ── Start Dashboard ────────────────────────────────────────
echo ============================================================
echo   Starting dashboard. Browser will open automatically.
echo   Keep this window open while using the dashboard.
echo   Close this window or press Ctrl+C to stop.
echo ============================================================
echo.

python dashboard.py

echo.
pause