@echo off
setlocal enabledelayedexpansion

echo =========================================
echo    MCP Server Office - Setup Script
echo =========================================
echo.

:: Check if we're on Windows
if not "%OS%"=="Windows_NT" (
    echo Error: This script is designed for Windows only.
    pause
    exit /b 1
)

:: Check if Python is available
python --version >nul 2>&1
if !ERRORLEVEL! neq 0 (
    echo Error: Python is not installed or not in PATH.
    echo Please install Python 3.11 or 3.12 and add it to your PATH.
    echo Download from: https://python.org/downloads/
    pause
    exit /b 1
)

:: Check Python version
for /f "tokens=2" %%i in ('python --version 2^>^&1') do set PYTHON_VERSION=%%i
echo Found Python version: %PYTHON_VERSION%

:: Basic Python version check (should be 3.11+ but less than 3.13)
echo %PYTHON_VERSION% | findstr /r "3\.1[12]\." >nul
if !ERRORLEVEL! neq 0 (
    echo Warning: This project requires Python 3.11 or 3.12, but found %PYTHON_VERSION%
    echo You may encounter compatibility issues.
    echo.
)

:: Check if UV is installed and find UV executable
echo Checking for UV (Python package manager)...

set "UV_CMD="
set "UV_FOUND=0"

:: Method 1: Check if uv is in PATH
uv --version >nul 2>&1
if !ERRORLEVEL! equ 0 (
    set "UV_CMD=uv"
    set "UV_FOUND=1"
    for /f "tokens=2" %%i in ('uv --version') do set UV_VERSION=%%i
    echo UV is already installed and available (version: !UV_VERSION!)
    goto uv_ready
)

:: Method 2: Check common Python Scripts locations
echo UV not found in PATH. Searching for UV installation...

for /f "tokens=*" %%i in ('python -c "import sys; print(sys.executable)"') do set PYTHON_EXE=%%i
for %%i in ("!PYTHON_EXE!") do set PYTHON_DIR=%%~dpi
set "SCRIPTS_DIR=!PYTHON_DIR!Scripts"

if exist "!SCRIPTS_DIR!\uv.exe" (
    set "UV_CMD=!SCRIPTS_DIR!\uv.exe"
    set "UV_FOUND=1"
    echo Found UV at: !UV_CMD!
    goto uv_ready
)

:: Method 3: Check if UV is installed but not in PATH
python -c "import uv" >nul 2>&1
if !ERRORLEVEL! equ 0 (
    echo UV Python module found but executable not in PATH.
    set "UV_CMD=python -m uv"
    set "UV_FOUND=1"
    goto uv_ready
)

:: Method 4: Install UV using the official installer (recommended method)
echo UV not found. Installing UV using official installer...
echo This will install UV system-wide and should be available immediately.

powershell -Command "irm https://astral.sh/uv/install.ps1 | iex"
if !ERRORLEVEL! neq 0 (
    echo Warning: Official UV installer failed. Trying pip method...
    goto install_uv_pip
)

:: Refresh PATH and check again
call refreshenv >nul 2>&1
uv --version >nul 2>&1
if !ERRORLEVEL! equ 0 (
    set "UV_CMD=uv"
    set "UV_FOUND=1"
    for /f "tokens=2" %%i in ('uv --version') do set UV_VERSION=%%i
    echo UV installed successfully (version: !UV_VERSION!)
    goto uv_ready
)

:install_uv_pip
echo Trying pip installation method...
python -m pip install uv
if !ERRORLEVEL! neq 0 (
    echo Error: Failed to install UV using pip.
    echo.
    echo Please try installing UV manually using one of these methods:
    echo 1. PowerShell: irm https://astral.sh/uv/install.ps1 ^| iex
    echo 2. Download from: https://github.com/astral-sh/uv/releases
    echo 3. pip install uv (and ensure Scripts directory is in PATH)
    pause
    exit /b 1
)

:: Check again after pip installation
for /f "tokens=*" %%i in ('python -c "import sys; print(sys.executable)"') do set PYTHON_EXE=%%i
for %%i in ("!PYTHON_EXE!") do set PYTHON_DIR=%%~dpi
set "SCRIPTS_DIR=!PYTHON_DIR!Scripts"

if exist "!SCRIPTS_DIR!\uv.exe" (
    set "UV_CMD=!SCRIPTS_DIR!\uv.exe"
    set "UV_FOUND=1"
    echo UV installed to: !UV_CMD!
) else (
    echo UV installed via pip but executable not found.
    echo Trying to use UV via Python module...
    python -c "import uv" >nul 2>&1
    if !ERRORLEVEL! equ 0 (
        set "UV_CMD=python -m uv"
        set "UV_FOUND=1"
        echo UV will be run via: python -m uv
    ) else (
        echo Error: UV installation verification failed.
        pause
        exit /b 1
    )
)

:uv_ready
if "!UV_FOUND!"=="0" (
    echo Error: Could not find or install UV.
    pause
    exit /b 1
)

echo Using UV command: !UV_CMD!

echo.
echo Installing project dependencies...
!UV_CMD! sync --all-extras
if !ERRORLEVEL! neq 0 (
    echo Error: Failed to install dependencies.
    pause
    exit /b 1
)

echo.
echo Dependencies installed successfully!

:: Ask user what they want to do next
echo.
echo What would you like to do next?
echo [1] Build standalone executable (.exe)
echo [2] Just run the server directly (stdio mode)
echo [3] Run the server in SSE mode (port 25566)
echo [4] Exit setup
echo.
set /p choice="Enter your choice (1-4): "

if "%choice%"=="1" goto build_exe
if "%choice%"=="2" goto run_stdio
if "%choice%"=="3" goto run_sse
if "%choice%"=="4" goto exit_setup
goto ask_choice

:build_exe
echo.
echo Building standalone executable...
echo This may take a few minutes...

:: Check if we're on supported platform (Windows x64, not ARM64)
if "%PROCESSOR_ARCHITECTURE%"=="ARM64" (
    echo Warning: ARM64 architecture detected. PyInstaller may have issues.
)
if defined PROCESSOR_ARCHITEW6432 (
    if "%PROCESSOR_ARCHITEW6432%"=="ARM64" (
        echo Warning: ARM64 architecture detected. PyInstaller may have issues.
    )
)

!UV_CMD! run pyinstaller --onefile --name=mcp-server-office --distpath=./dist mcp_server/start.py
if !ERRORLEVEL! neq 0 (
    echo Error: Failed to build executable.
    pause
    exit /b 1
)

:: Clean up PyInstaller spec file
if exist mcp-server-office.spec del mcp-server-office.spec

echo.
echo ========================================
echo Build completed successfully!
echo.
echo Executable location: .\dist\mcp-server-office.exe
echo.
echo To run the executable:
echo   .\dist\mcp-server-office.exe
echo.
echo For SSE mode:
echo   .\dist\mcp-server-office.exe --transport sse --port 25566
echo.
echo For public tunnel:
echo   .\dist\mcp-server-office.exe --use-ngrok-tunnel
echo ========================================
pause
goto :eof

:run_stdio
echo.
echo Starting MCP Server in stdio mode...
echo Press Ctrl+C to stop the server
echo.
!UV_CMD! run -m mcp_server.start
pause
goto :eof

:run_sse
echo.
echo Starting MCP Server in SSE mode...
echo Server will be available at: http://127.0.0.1:25566/sse
echo Press Ctrl+C to stop the server
echo.
!UV_CMD! run -m mcp_server.start --transport sse --port 25566
pause
goto :eof

:exit_setup
echo.
echo Setup completed. You can now:
echo.
echo 1. Run the server directly:
echo    !UV_CMD! run -m mcp_server.start
echo.
echo 2. Run in SSE mode:
echo    !UV_CMD! run -m mcp_server.start --transport sse --port 25566
echo.
echo 3. Build executable:
echo    !UV_CMD! run pyinstaller --onefile --name=mcp-server-office --distpath=./dist mcp_server/start.py
echo.
echo 4. Use existing batch files:
echo    start_server.bat (SSE mode)
echo    run_mcp_server.bat (stdio mode)
echo.
pause
goto :eof
