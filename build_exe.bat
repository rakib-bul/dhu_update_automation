@echo off
setlocal
cd /d "%~dp0"
title Build ERP Entry Tool EXE

set "APP_NAME=ERP_Entry_Tool"
set "SCRIPT=erp_entry_tool.py"

echo ============================================
echo   Building %APP_NAME%.exe
echo ============================================
echo.

if not exist "%SCRIPT%" (
    echo [ERROR] %SCRIPT% not found. Keep this .bat in the same folder as the .py file.
    goto :fail
)

set "PY="
where py >nul 2>nul && set "PY=py"
if not defined PY (
    where python >nul 2>nul && set "PY=python"
)
if not defined PY (
    echo [ERROR] Python not found.
    echo Install Python from https://www.python.org/downloads/ and tick "Add Python to PATH".
    goto :fail
)

echo [1/4] Installing requirements...
%PY% -m pip install --upgrade pip
%PY% -m pip install pandas openpyxl "selenium>=4.15" pyinstaller
if errorlevel 1 (
    echo [ERROR] Could not install packages. Check your internet connection.
    goto :fail
)

echo.
echo [2/4] Cleaning old build files...
if exist build rmdir /s /q build
if exist dist rmdir /s /q dist
if exist "%APP_NAME%.spec" del /q "%APP_NAME%.spec"

set "ICON="
if exist "app.ico" set "ICON=--icon app.ico"

echo.
echo [3/4] Building EXE (this takes 1-3 minutes)...
%PY% -m PyInstaller --noconfirm --clean --onefile --windowed --name "%APP_NAME%" %ICON% --collect-all selenium --hidden-import openpyxl "%SCRIPT%"
if errorlevel 1 (
    echo [ERROR] PyInstaller failed. Read the messages above.
    goto :fail
)

echo.
echo [4/4] Finishing...
copy /y "dist\%APP_NAME%.exe" "%~dp0%APP_NAME%.exe" >nul
if errorlevel 1 (
    echo [ERROR] Could not copy the EXE. Is %APP_NAME%.exe still running? Close it and try again.
    goto :fail
)
rmdir /s /q build
rmdir /s /q dist
if exist "%APP_NAME%.spec" del /q "%APP_NAME%.spec"

echo.
echo ============================================
echo   DONE:  %~dp0%APP_NAME%.exe
echo ============================================
echo Notes:
echo  - erp_config.json, done_log.csv, failed_rows.csv and failed_report.html
echo    are created next to the EXE.
echo  - Google Chrome must be installed on the PC. The driver downloads
echo    automatically (internet needed once). For offline use put chromedriver.exe
echo    next to the EXE.
echo.
pause
exit /b 0

:fail
echo.
echo Build failed.
pause
exit /b 1
