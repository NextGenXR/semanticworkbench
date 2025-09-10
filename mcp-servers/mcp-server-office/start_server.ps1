#!/usr/bin/env pwsh

# Start MCP Server Office in SSE mode
# This runs the server independently so Claude can connect to it

Write-Host "Starting MCP Server Office in SSE mode..." -ForegroundColor Green
Write-Host "Server will be available at: http://127.0.0.1:25566/sse" -ForegroundColor Cyan
Write-Host "Press Ctrl+C to stop the server" -ForegroundColor Yellow
Write-Host ""

# Change to the script's directory
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $scriptDir

# Run the server
& ".\.venv\Scripts\python.exe" -m mcp_server.start --transport sse --port 25566
