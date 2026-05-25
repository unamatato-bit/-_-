@echo off
title PozhRisk-Check - Tests

echo.
echo ===============================================
echo  PozhRisk-Check - tests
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

set "VENDOR_DIR=%LOCALAPPDATA%\PozhRiskCheck\vendor"

if exist "%VENDOR_DIR%" (
    set "PYTHONPATH=%VENDOR_DIR%;%PYTHONPATH%"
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
%PYTHON_CMD% -c "import yaml, docx, openpyxl" >nul 2>&1
if errorlevel 1 (
    echo Installing dependencies into:
    echo %VENDOR_DIR%
    if not exist "%VENDOR_DIR%" mkdir "%VENDOR_DIR%"
    %PYTHON_CMD% -m pip install -r requirements.txt --target "%VENDOR_DIR%" --upgrade --force-reinstall
    if errorlevel 1 (
        echo.
        echo ERROR: Failed to install dependencies.
        echo.
        pause
        exit /b 1
    )
    set "PYTHONPATH=%VENDOR_DIR%;%PYTHONPATH%"
)

echo.
echo Running tests_e2e.py...
echo.

set "PYTHONIOENCODING=utf-8"
%PYTHON_CMD% tests_e2e.py

echo.
if errorlevel 1 (
    echo ===============================================
    echo  Tests finished with errors.
    echo ===============================================
) else (
    echo ===============================================
    echo  Tests passed successfully.
    echo ===============================================
)
echo.
pause
