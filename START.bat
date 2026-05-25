@echo off
title PozhRisk-Check - Web

echo.
echo ===============================================
echo  PozhRisk-Check - web interface
echo ===============================================
echo.

cd /d "%~dp0"

set "PYTHON_CMD="

python --version >nul 2>&1
if not errorlevel 1 set "PYTHON_CMD=python"

if "%PYTHON_CMD%"=="" (
    py --version >nul 2>&1
    if not errorlevel 1 set "PYTHON_CMD=py"
)

if "%PYTHON_CMD%"=="" (
    echo ERROR: Python was not found.
    echo.
    echo Install Python and enable "Add Python to PATH".
    echo Download: https://www.python.org/downloads/
    echo.
    pause
    exit /b 1
)

echo Python:
%PYTHON_CMD% --version
echo.

if exist ".deps" (
    set "PYTHONPATH=%CD%\.deps;%PYTHONPATH%"
)

if not exist "rules\rules_1140_buildings.yaml" (
    echo ERROR: rules\rules_1140_buildings.yaml was not found.
    echo.
    echo Create folder "rules" and move rules_1140_buildings.yaml into it.
    echo.
    pause
    exit /b 1
)

echo Checking dependencies...
%PYTHON_CMD% -c "import flask, yaml, docx, openpyxl" >nul 2>&1
if errorlevel 1 (
    echo Installing dependencies into local .deps folder...
    if not exist ".deps" mkdir ".deps"
    %PYTHON_CMD% -m pip install -r requirements.txt --target ".deps"
    if errorlevel 1 (
        echo.
        echo ERROR: Failed to install dependencies.
        echo.
        pause
        exit /b 1
    )
    set "PYTHONPATH=%CD%\.deps;%PYTHONPATH%"
)

echo.
echo Starting web server...
echo.
echo Open this address in your browser:
echo.
echo   http://127.0.0.1:5000
echo.
echo Keep this window open while using the program.
echo Press Ctrl+C to stop the server.
echo.

powershell -NoProfile -WindowStyle Hidden -Command "Start-Sleep -Seconds 3; Start-Process 'http://127.0.0.1:5000'"

set "PYTHONIOENCODING=utf-8"
%PYTHON_CMD% app.py

echo.
echo Server stopped.
echo.
pause
