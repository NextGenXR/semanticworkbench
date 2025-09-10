#!/usr/bin/env pwsh
# MCP Server Office - Setup Script (PowerShell version)
# This version handles UV installation and PATH issues better than batch

Write-Host "=========================================" -ForegroundColor Cyan
Write-Host "   MCP Server Office - Setup Script" -ForegroundColor Green
Write-Host "=========================================" -ForegroundColor Cyan
Write-Host ""

# Check if Python is available
try {
    $pythonVersion = & python --version 2>&1
    Write-Host "Found Python: $pythonVersion" -ForegroundColor Green

    # Check Python version
    if ($pythonVersion -match "Python 3\.1[12]\.") {
        Write-Host "Python version is compatible." -ForegroundColor Green
    }
    else {
        Write-Host "Warning: This project requires Python 3.11 or 3.12, but found $pythonVersion" -ForegroundColor Yellow
        Write-Host "You may encounter compatibility issues." -ForegroundColor Yellow
    }
}
catch {
    Write-Host "Error: Python is not installed or not in PATH." -ForegroundColor Red
    Write-Host "Please install Python 3.11 or 3.12 and add it to your PATH." -ForegroundColor Red
    Write-Host "Download from: https://python.org/downloads/" -ForegroundColor Cyan
    Read-Host "Press Enter to exit"
    exit 1
}

Write-Host ""

# Function to test UV command
function Test-UVCommand($command) {
    try {
        $null = & $command --version 2>&1
        return $true
    }
    catch {
        return $false
    }
}

# Check if UV is installed
Write-Host "Checking for UV (Python package manager)..." -ForegroundColor Yellow

$uvCommand = $null
$uvFound = $false

# Method 1: Check if uv is in PATH
if (Test-UVCommand "uv") {
    $uvCommand = "uv"
    $uvFound = $true
    $uvVersion = & uv --version 2>&1
    Write-Host "UV is already installed and available: $uvVersion" -ForegroundColor Green
}
# Method 2: Check Python Scripts directory
elseif (!$uvFound) {
    Write-Host "UV not found in PATH. Searching for UV installation..." -ForegroundColor Yellow

    $pythonPath = & python -c "import sys; print(sys.executable)"
    $scriptsDir = Join-Path (Split-Path $pythonPath -Parent) "Scripts"
    $uvExePath = Join-Path $scriptsDir "uv.exe"

    if (Test-Path $uvExePath) {
        $uvCommand = $uvExePath
        $uvFound = $true
        Write-Host "Found UV at: $uvCommand" -ForegroundColor Green
    }
}
# Method 3: Try python -m uv
elseif (!$uvFound) {
    try {
        $null = & python -c "import uv" 2>&1
        $uvCommand = "python -m uv"
        $uvFound = $true
        Write-Host "UV Python module found, will use: python -m uv" -ForegroundColor Green
    }
    catch {
        # UV module not available
    }
}

# Method 4: Install UV if not found
if (!$uvFound) {
    Write-Host "UV not found. Installing UV using official installer..." -ForegroundColor Yellow
    Write-Host "This will install UV system-wide and should be available immediately." -ForegroundColor Cyan

    try {
        # Use the official UV installer
        Invoke-RestMethod https://astral.sh/uv/install.ps1 | Invoke-Expression

        # Refresh environment and check again
        $env:PATH = [System.Environment]::GetEnvironmentVariable("PATH", "Machine") + ";" + [System.Environment]::GetEnvironmentVariable("PATH", "User")

        if (Test-UVCommand "uv") {
            $uvCommand = "uv"
            $uvFound = $true
            $uvVersion = & uv --version 2>&1
            Write-Host "UV installed successfully: $uvVersion" -ForegroundColor Green
        }
    }
    catch {
        Write-Host "Warning: Official UV installer failed. Trying pip method..." -ForegroundColor Yellow

        try {
            & python -m pip install uv

            # Check again
            $pythonPath = & python -c "import sys; print(sys.executable)"
            $scriptsDir = Join-Path (Split-Path $pythonPath -Parent) "Scripts"
            $uvExePath = Join-Path $scriptsDir "uv.exe"

            if (Test-Path $uvExePath) {
                $uvCommand = $uvExePath
                $uvFound = $true
                Write-Host "UV installed to: $uvCommand" -ForegroundColor Green
            }
            else {
                try {
                    $null = & python -c "import uv" 2>&1
                    $uvCommand = "python -m uv"
                    $uvFound = $true
                    Write-Host "UV installed via pip, will use: python -m uv" -ForegroundColor Green
                }
                catch {
                    throw "UV installation verification failed"
                }
            }
        }
        catch {
            Write-Host "Error: Failed to install UV using pip." -ForegroundColor Red
            Write-Host ""
            Write-Host "Please try installing UV manually using one of these methods:" -ForegroundColor Yellow
            Write-Host "1. PowerShell: irm https://astral.sh/uv/install.ps1 | iex" -ForegroundColor Cyan
            Write-Host "2. Download from: https://github.com/astral-sh/uv/releases" -ForegroundColor Cyan
            Write-Host "3. pip install uv (and ensure Scripts directory is in PATH)" -ForegroundColor Cyan
            Read-Host "Press Enter to exit"
            exit 1
        }
    }
}

if (!$uvFound) {
    Write-Host "Error: Could not find or install UV." -ForegroundColor Red
    Read-Host "Press Enter to exit"
    exit 1
}

Write-Host "Using UV command: $uvCommand" -ForegroundColor Cyan
Write-Host ""

# Install project dependencies
Write-Host "Installing project dependencies..." -ForegroundColor Yellow
try {
    if ($uvCommand -eq "python -m uv") {
        & python -m uv sync --all-extras
    }
    else {
        & $uvCommand sync --all-extras
    }

    if ($LASTEXITCODE -ne 0) {
        throw "UV sync failed with exit code $LASTEXITCODE"
    }

    Write-Host "Dependencies installed successfully!" -ForegroundColor Green
}
catch {
    Write-Host "Error: Failed to install dependencies." -ForegroundColor Red
    Write-Host $_.Exception.Message -ForegroundColor Red
    Read-Host "Press Enter to exit"
    exit 1
}

Write-Host ""

# Ask user what they want to do next
Write-Host "What would you like to do next?" -ForegroundColor Cyan
Write-Host "[1] Build standalone executable (.exe)" -ForegroundColor White
Write-Host "[2] Just run the server directly (stdio mode)" -ForegroundColor White
Write-Host "[3] Run the server in SSE mode (port 25566)" -ForegroundColor White
Write-Host "[4] Exit setup" -ForegroundColor White
Write-Host ""

do {
    $choice = Read-Host "Enter your choice (1-4)"
} while ($choice -notmatch '^[1-4]$')

switch ($choice) {
    "1" {
        Write-Host ""
        Write-Host "Building standalone executable..." -ForegroundColor Yellow
        Write-Host "This may take a few minutes..." -ForegroundColor Yellow

        # Check architecture warning
        if ($env:PROCESSOR_ARCHITECTURE -eq "ARM64" -or $env:PROCESSOR_ARCHITEW6432 -eq "ARM64") {
            Write-Host "Warning: ARM64 architecture detected. PyInstaller may have issues." -ForegroundColor Yellow
        }

        try {
            if ($uvCommand -eq "python -m uv") {
                & python -m uv run pyinstaller --onefile --name=mcp-server-office --distpath=./dist mcp_server/start.py
            }
            else {
                & $uvCommand run pyinstaller --onefile --name=mcp-server-office --distpath=./dist mcp_server/start.py
            }

            if ($LASTEXITCODE -ne 0) {
                throw "PyInstaller failed with exit code $LASTEXITCODE"
            }

            # Clean up spec file
            if (Test-Path "mcp-server-office.spec") {
                Remove-Item "mcp-server-office.spec" -Force
            }

            Write-Host ""
            Write-Host "========================================" -ForegroundColor Green
            Write-Host "Build completed successfully!" -ForegroundColor Green
            Write-Host ""
            Write-Host "Executable location: .\dist\mcp-server-office.exe" -ForegroundColor Cyan
            Write-Host ""
            Write-Host "To run the executable:" -ForegroundColor White
            Write-Host "  .\dist\mcp-server-office.exe" -ForegroundColor Cyan
            Write-Host ""
            Write-Host "For SSE mode:" -ForegroundColor White
            Write-Host "  .\dist\mcp-server-office.exe --transport sse --port 25566" -ForegroundColor Cyan
            Write-Host ""
            Write-Host "For public tunnel:" -ForegroundColor White
            Write-Host "  .\dist\mcp-server-office.exe --use-ngrok-tunnel" -ForegroundColor Cyan
            Write-Host "========================================" -ForegroundColor Green
        }
        catch {
            Write-Host "Error: Failed to build executable." -ForegroundColor Red
            Write-Host $_.Exception.Message -ForegroundColor Red
        }
    }

    "2" {
        Write-Host ""
        Write-Host "Starting MCP Server in stdio mode..." -ForegroundColor Yellow
        Write-Host "Press Ctrl+C to stop the server" -ForegroundColor Cyan
        Write-Host ""

        if ($uvCommand -eq "python -m uv") {
            & python -m uv run -m mcp_server.start
        }
        else {
            & $uvCommand run -m mcp_server.start
        }
    }

    "3" {
        Write-Host ""
        Write-Host "Starting MCP Server in SSE mode..." -ForegroundColor Yellow
        Write-Host "Server will be available at: http://127.0.0.1:25566/sse" -ForegroundColor Cyan
        Write-Host "Press Ctrl+C to stop the server" -ForegroundColor Yellow
        Write-Host ""

        if ($uvCommand -eq "python -m uv") {
            & python -m uv run -m mcp_server.start --transport sse --port 25566
        }
        else {
            & $uvCommand run -m mcp_server.start --transport sse --port 25566
        }
    }

    "4" {
        Write-Host ""
        Write-Host "Setup completed. You can now:" -ForegroundColor Green
        Write-Host ""
        Write-Host "1. Run the server directly:" -ForegroundColor White
        Write-Host "   $uvCommand run -m mcp_server.start" -ForegroundColor Cyan
        Write-Host ""
        Write-Host "2. Run in SSE mode:" -ForegroundColor White
        Write-Host "   $uvCommand run -m mcp_server.start --transport sse --port 25566" -ForegroundColor Cyan
        Write-Host ""
        Write-Host "3. Build executable:" -ForegroundColor White
        Write-Host "   $uvCommand run pyinstaller --onefile --name=mcp-server-office --distpath=./dist mcp_server/start.py" -ForegroundColor Cyan
        Write-Host ""
        Write-Host "4. Use existing batch files:" -ForegroundColor White
        Write-Host "   start_server.bat (SSE mode)" -ForegroundColor Cyan
        Write-Host "   run_mcp_server.bat (stdio mode)" -ForegroundColor Cyan
        Write-Host ""
    }
}

Read-Host "Press Enter to exit"

