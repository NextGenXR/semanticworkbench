@echo off
cd /d C:\Git\semanticworkbench\mcp-servers\mcp-server-office
.venv\Scripts\python.exe -m mcp_server.start %*
