@echo off
setlocal enabledelayedexpansion

echo =========================================
echo      UV Installation Diagnostics
echo =========================================
echo.

:: Check Python
echo [1] Checking Python installation...
python --version >nul 2>&1
if !ERRORLEVEL! equ 0 (
    for /f "tokens=2" %%i in ('python --version 2^>^&1') do set PYTHON_VERSION=%%i
    echo    ✓ Python found: !PYTHON_VERSION!

    for /f "tokens=*" %%i in ('python -c "import sys; print(sys.executable)"') do set PYTHON_EXE=%%i
    echo    ✓ Python executable: !PYTHON_EXE!

    for %%i in ("!PYTHON_EXE!") do set PYTHON_DIR=%%~dpi
    set "SCRIPTS_DIR=!PYTHON_DIR!Scripts"
    echo    ✓ Python Scripts dir: !SCRIPTS_DIR!
) else (
    echo    ✗ Python not found in PATH
    goto end
)

echo.

:: Check UV in PATH
echo [2] Checking UV in PATH...
uv --version >nul 2>&1
if !ERRORLEVEL! equ 0 (
    for /f "tokens=2" %%i in ('uv --version') do set UV_VERSION=%%i
    echo    ✓ UV found in PATH: !UV_VERSION!
    set "UV_IN_PATH=1"
) else (
    echo    ✗ UV not found in PATH
    set "UV_IN_PATH=0"
)

echo.

:: Check UV in Scripts directory
echo [3] Checking UV in Python Scripts directory...
if exist "!SCRIPTS_DIR!\uv.exe" (
    echo    ✓ UV executable found: !SCRIPTS_DIR!\uv.exe
    for /f "tokens=2" %%i in ('"!SCRIPTS_DIR!\uv.exe" --version') do set UV_SCRIPTS_VERSION=%%i
    echo    ✓ Version: !UV_SCRIPTS_VERSION!
    set "UV_IN_SCRIPTS=1"
) else (
    echo    ✗ UV executable not found in Scripts directory
    set "UV_IN_SCRIPTS=0"
)

echo.

:: Check UV Python module
echo [4] Checking UV Python module...
python -c "import uv; print('UV module version:', uv.__version__)" 2>nul
if !ERRORLEVEL! equ 0 (
    echo    ✓ UV Python module is available
    set "UV_MODULE=1"
) else (
    echo    ✗ UV Python module not available
    set "UV_MODULE=0"
)

echo.

:: Show PATH
echo [5] Current PATH directories containing 'python' or 'scripts':
echo %PATH% | tr ";" "\n" | findstr /i "python\|scripts" | sort

echo.

:: Recommendations
echo [6] Recommendations:
echo.

if "!UV_IN_PATH!"=="1" (
    echo    ✓ UV is working correctly from PATH
    echo    ✓ Recommended command: uv
) else if "!UV_IN_SCRIPTS!"=="1" (
    echo    ⚠ UV is installed but not in PATH
    echo    ✓ You can use: "!SCRIPTS_DIR!\uv.exe"
    echo    ✓ Or add to PATH: !SCRIPTS_DIR!
) else if "!UV_MODULE!"=="1" (
    echo    ⚠ UV is available as Python module only
    echo    ✓ You can use: python -m uv
) else (
    echo    ✗ UV is not properly installed
    echo    ✓ Try: python -m pip install uv
    echo    ✓ Or: PowerShell: irm https://astral.sh/uv/install.ps1 ^| iex
)

echo.

:: Check if Scripts directory is in PATH
echo !PATH! | findstr /i "!SCRIPTS_DIR!" >nul
if !ERRORLEVEL! neq 0 (
    echo    ⚠ Python Scripts directory is not in PATH
    echo    ✓ Consider adding: !SCRIPTS_DIR!
    echo    ✓ This would make UV available as 'uv' command
)

:end
echo.
echo =========================================
pause

