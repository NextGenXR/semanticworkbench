@echo off
setlocal enabledelayedexpansion

:: Simple build script - assumes dependencies are already installed
echo Building MCP Server Office executable...
echo This may take a few minutes...

:: Find UV command
set "UV_CMD="

:: Try uv command first
uv --version >nul 2>&1
if !ERRORLEVEL! equ 0 (
    set "UV_CMD=uv"
    goto build
)

:: Try finding UV in Python Scripts directory
for /f "tokens=*" %%i in ('python -c "import sys; print(sys.executable)"') do set PYTHON_EXE=%%i
for %%i in ("!PYTHON_EXE!") do set PYTHON_DIR=%%~dpi
set "SCRIPTS_DIR=!PYTHON_DIR!Scripts"

if exist "!SCRIPTS_DIR!\uv.exe" (
    set "UV_CMD=!SCRIPTS_DIR!\uv.exe"
    goto build
)

:: Try python -m uv
python -c "import uv" >nul 2>&1
if !ERRORLEVEL! equ 0 (
    set "UV_CMD=python -m uv"
    goto build
)

echo Error: UV not found. Please run setup.bat first to install UV.
pause
exit /b 1

:build
echo Using UV: !UV_CMD!

!UV_CMD! run pyinstaller --onefile --name=mcp-server-office --distpath=./dist mcp_server/start.py

if !ERRORLEVEL! neq 0 (
    echo Error: Build failed.
    pause
    exit /b 1
)

:: Clean up PyInstaller spec file
if exist mcp-server-office.spec del mcp-server-office.spec

echo.
echo Build completed successfully!
echo Executable: .\dist\mcp-server-office.exe
echo.
pause
