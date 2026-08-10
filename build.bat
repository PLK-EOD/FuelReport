@echo off
setlocal
cd /d "%~dp0"

if defined PYTHON_EXE (
    set "BASE_PYTHON=%PYTHON_EXE%"
) else (
    where python >nul 2>nul
    if errorlevel 1 (
        where py >nul 2>nul
        if errorlevel 1 (
            echo [ERROR] Python is not installed or not available in PATH.
            exit /b 1
        )
        set "BASE_PYTHON=py"
    ) else (
        set "BASE_PYTHON=python"
    )
)

if not exist ".venv-build\Scripts\python.exe" (
    "%BASE_PYTHON%" -m venv .venv-build
    if errorlevel 1 exit /b 1
)

set "BUILD_PYTHON=.venv-build\Scripts\python.exe"
for /f "delims=" %%I in ('call "%BUILD_PYTHON%" -c "import sys; print(sys.base_prefix)"') do set "BASE_PREFIX=%%I"
set "TCL_LIBRARY=%BASE_PREFIX%\tcl\tcl8.6"
set "TK_LIBRARY=%BASE_PREFIX%\tcl\tk8.6"
"%BUILD_PYTHON%" -m pip install --upgrade pip
if errorlevel 1 exit /b 1
"%BUILD_PYTHON%" -m pip install -r requirements.txt
if errorlevel 1 exit /b 1
"%BUILD_PYTHON%" -m pip install PyInstaller
if errorlevel 1 exit /b 1

if exist build rmdir /s /q build
if exist dist rmdir /s /q dist

"%BUILD_PYTHON%" -m PyInstaller --clean --noconfirm FuelReport.spec
if errorlevel 1 (
    echo [ERROR] FuelReport build failed.
    exit /b 1
)

if not exist "dist\FuelReport\FuelReport.exe" (
    echo [ERROR] Expected executable was not created: %CD%\dist\FuelReport\FuelReport.exe
    exit /b 1
)

copy /y README.production.txt "dist\FuelReport\README.txt" >nul
if errorlevel 1 exit /b 1

echo Build completed: %CD%\dist\FuelReport\FuelReport.exe
exit /b 0
