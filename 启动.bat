@echo off
cd /d "%~dp0"
title Rainwater Sewer Calculator

rem ============================================================
rem  Silent launcher: runs launcher.py with pythonw.exe so that
rem  NO black console window is shown.  All error handling and
rem  the main program startup live in launcher.py.
rem ============================================================

set "PYW="
for %%P in (
    "%LOCALAPPDATA%\Programs\Python\Python313\pythonw.exe"
    "%LOCALAPPDATA%\Programs\Python\Python312\pythonw.exe"
    "%LOCALAPPDATA%\Programs\Python\Python311\pythonw.exe"
    "%LOCALAPPDATA%\Programs\Python\Python310\pythonw.exe"
    "%ProgramFiles%\Python313\pythonw.exe"
    "%ProgramFiles%\Python312\pythonw.exe"
    "%ProgramFiles%\Python311\pythonw.exe"
    "%ProgramFiles%\Python310\pythonw.exe"
) do (
    if exist %%P set "PYW=%%~P" & goto :launch
)

if not defined PYW for /f "delims=" %%P in ('where pythonw.exe 2^>nul') do (
    set "PYW=%%P"
    goto :launch
)

if not defined PYW (
    echo [ERROR] Python not found. Install Python 3.8+ then run: pip install -r requirements.txt
    pause
    exit /b 1
)

:launch
start "" "%PYW%" "%~dp0launcher.py"
exit /b 0