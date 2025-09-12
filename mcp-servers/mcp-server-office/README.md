# MCP Server for Interaction with Office Apps

This is a [Model Context Protocol](https://github.com/modelcontextprotocol) (MCP) server project.

**Warning**: Be VERY careful with open Word or PowerPoint apps. Your content may be unexpectedly modified or deleted.

## Setup and Installation

### Quick Setup (Windows)

For the easiest setup experience on Windows, run:

```batch
setup.bat
```

Or for PowerShell users:

```powershell
.\setup.ps1
```

These scripts will:

- ✅ Check for Python 3.11/3.12
- ✅ Install UV package manager if needed (handles PATH issues)
- ✅ Install all project dependencies
- ✅ Offer options to build executable or run server directly

### Alternative Setup (Cross-platform)

Simply run:

```bash
make
```

To create the virtual environment and install dependencies.

### Troubleshooting UV Issues

If you encounter UV installation or PATH issues, run:

```batch
diagnose-uv.bat
```

This will analyze your UV installation and provide specific recommendations.

### Code Style and Linting

This project uses a **120-character line length limit** for better readability on modern displays. The configuration is set in:

- `ruff.toml` - Ruff linter and formatter configuration
- `pyproject.toml` - Python project configuration with tool settings
- `.flake8` - Flake8 configuration for legacy compatibility
- `.editorconfig` - Editor-agnostic formatting settings

Your IDE should automatically pick up these settings. If you see line length warnings at 79 characters, restart your IDE or check your IDE's Python linting configuration.

### Building the Standalone Executable (Windows Only)

To build the standalone executable for this project, you must:

1. Ensure you are on a **Windows system**.
2. Install the development dependencies (including PyInstaller):

   ```bash
   make
   ```

3. Run the build command to generate the executable:

   ```bash
   make package
   ```

   Or use the simplified build script:

   ```batch
   build.bat
   ```

This will create a `mcp-server-office.exe` file inside the `dist/` folder.

### Running the Standalone Executable

Once built, the executable can be run by simply double-clicking it, or from the command prompt:

```bash
./dist/mcp-server-office.exe
```

The server will start in SSE mode and run on port `25566`. To expose the server publicly, use the provided batch file (`run_with_devtunnel.bat`) to set up a Dev Tunnel and start the server.

---

### Running the Server

Use the VSCode launch configuration, or run manually:

#### Defaults to stdio transport

```bash
uv run -m mcp_server.start
```

#### For SSE transport

```bash
uv run -m mcp_server.start --transport sse --port 25566
```

To use this MCP server with a hosted Semantic Workbench assistant, go to [libraries:mcp-tunnel](../../libraries/python/mcp-tunnel) and run the following command and copy its output into your assistant configuration:

```bash
uv run mcp-tunnel --servers "office:25566"
```

#### If you need a public-facing server, use the `--use-ngrok-tunnel` option

```bash
uv run -m mcp_server.start --use-ngrok-tunnel
```

or for .exe:

```bash
mcp-server-office.exe --use-ngrok-tunnel
```

The SSE URL is:

```bash
http://127.0.0.1:25566/sse
```

## Client Configuration

To use this MCP server in your setup, consider the following configuration:

### Stdio

```json
{
  "mcpServers": {
    "mcp-server-word": {
      "command": "uv",
      "args": ["run", "-m", "mcp_server.start"]
    }
  }
}
```

### SSE

```json
{
  "mcpServers": {
    "mcp-server-word": {
      "command": "http://127.0.0.1:25566/sse",
      "args": []
    }
  }
}
```
