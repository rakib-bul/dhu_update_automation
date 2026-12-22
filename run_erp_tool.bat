@echo off
title ERP Excel Entry Tool
cd /d "%~dp0"

REM ---- Check Python ----
set PY=
where python >nul 2>nul
if not errorlevel 1 set PY=python
if "%PY%"=="" (
    where py >nul 2>nul
    if not errorlevel 1 set PY=py
)
if "%PY%"=="" (
    echo Python was not found.
    echo Install it from https://www.python.org/downloads/
    echo During install, tick "Add Python to PATH".
    pause
    exit /b 1
)

REM ---- Install packages only if missing ----
if exist ".deps_ok" del ".deps_ok"
%PY% -c "import pandas, openpyxl, selenium" >nul 2>nul
if errorlevel 1 (
    echo Installing required packages...
    %PY% -m pip install pandas openpyxl selenium
    if errorlevel 1 (
        echo Package install failed. Check your internet connection.
        pause
        exit /b 1
    )
)

REM ---- Optional: remove REM below and put your password ----
REM set ERP_PASSWORD=your_password_here

%PY% erp_entry_tool.py
if errorlevel 1 (
    echo.
    echo The tool closed with an error. See the message above.
    pause
)
