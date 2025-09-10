@echo off
@echo Starting MCP Server Office in SSE mode...
@echo Server will be available at: http://127.0.0.1:25566/sse
@echo Press Ctrl+C to stop the server
@echo.
.\dist\mcp-server-office.exe --transport sse --port 25566
@echo Press Enter to exit
pause
