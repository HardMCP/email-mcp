# mcp-email

MCP server for email management. Supports three providers:

| Provider | Use case |
|---|---|
| `outlook_com` | Outlook desktop on Windows via COM automation |
| `gmail` | Gmail via Google API v1 |
| `imap_smtp` | Any IMAP/SMTP mailbox |

The server is built on [hardmcp](https://gitlab.com/hardmcp/hardmcp) and exposes tools for messages, folders, drafts, threads, attachments, flags, search, and filters.

---

## Running on Windows (Outlook COM)

The Outlook provider talks directly to the Outlook desktop app via `pywin32` COM automation. This only works on a native Windows Python process — not inside WSL.

**Prerequisites**

- Windows with Outlook installed and open
- [uv](https://docs.astral.sh/uv/) — installed automatically by the script if missing
- Python 3.13 (installed automatically by uv if missing)
- The repo cloned to a Windows-native path (e.g. `C:\dev\mcp-email`)

**Start the server**

From a Windows PowerShell or Command Prompt, in the repo directory:

```powershell
# PowerShell
.\run-windows.ps1

# Command Prompt / double-click
run-windows.bat
```

The script creates a `.venv-win` virtualenv, installs `mcp-email[outlook]`, and starts the SSE server on `http://127.0.0.1:8000/sse`.

**Options**

```powershell
# Bind to all interfaces (needed for WSL2 NAT networking)
.\run-windows.ps1 -BindHost 0.0.0.0

# Custom port + bearer token auth
.\run-windows.ps1 -Port 9000 -Token mysecret

# Repo is elsewhere (e.g. running script from a different directory)
.\run-windows.ps1 -RepoPath C:\dev\mcp-email

# Force reinstall of the venv
.\run-windows.ps1 -Rebuild
```

---

## Connecting from WSL

### WSL2 mirrored networking (recommended)

With [mirrored networking](https://learn.microsoft.com/en-us/windows/wsl/networking#mirrored-mode-networking) enabled in `.wslconfig`, `localhost` in WSL reaches the Windows host directly:

```ini
# %USERPROFILE%\.wslconfig
[wsl2]
networkingMode=mirrored
```

Use `http://localhost:8000/sse` as the server URL.

### WSL2 NAT networking (default)

Find the Windows host IP from inside WSL:

```bash
cat /etc/resolv.conf | grep nameserver | awk '{ print $2 }'
```

Use `http://<windows-ip>:8000/sse` and start the server with `-BindHost 0.0.0.0`.

### MCP client config

**Claude Desktop** (`claude_desktop_config.json`):
```json
{
  "mcpServers": {
    "mcp-email": {
      "type": "sse",
      "url": "http://localhost:8000/sse"
    }
  }
}
```

**Claude Code** (`~/.claude.json` or `.claude/settings.json`):
```json
{
  "mcpServers": {
    "mcp-email": {
      "type": "sse",
      "url": "http://localhost:8000/sse"
    }
  }
}
```

If you set a bearer token (`-Token mysecret`), add:
```json
"headers": { "Authorization": "Bearer mysecret" }
```

---

## Running on Linux / macOS (IMAP or Gmail)

Install and run with `uv`:

```bash
# IMAP/SMTP
MCP_PROVIDER_TYPE=imap_smtp \
MCP_PROVIDER_IMAP_HOST=imap.example.com \
MCP_PROVIDER_SMTP_HOST=smtp.example.com \
MCP_PROVIDER_USERNAME=you@example.com \
MCP_PROVIDER_TOKEN=yourpassword \
uv run mcp-email

# Gmail
MCP_PROVIDER_TYPE=gmail \
MCP_PROVIDER_TOKEN=<access_token> \
MCP_PROVIDER_REFRESH_TOKEN=<refresh_token> \
MCP_PROVIDER_CLIENT_ID=<client_id> \
MCP_PROVIDER_CLIENT_SECRET=<client_secret> \
uv run mcp-email
```

For HTTP transport instead of stdio:

```bash
MCP_TRANSPORT=sse MCP_PORT=8000 MCP_TOKEN=secret ... uv run mcp-email
```

---

## Environment variables

### Transport

| Variable | Default | Description |
|---|---|---|
| `MCP_TRANSPORT` | `stdio` | `stdio`, `sse`, or `streamable-http` |
| `MCP_HOST` | `0.0.0.0` | Bind address (HTTP transports only) |
| `MCP_PORT` | `8000` | TCP port (HTTP transports only) |
| `MCP_TOKEN` | _(none)_ | Bearer token for HTTP auth; unset to disable |

### Provider — Outlook COM

| Variable | Required | Description |
|---|---|---|
| `MCP_PROVIDER_TYPE` | yes | `outlook_com` |

No credentials needed — the server connects to the Outlook instance running on the same machine via COM.

### Provider — Gmail

| Variable | Required | Description |
|---|---|---|
| `MCP_PROVIDER_TYPE` | yes | `gmail` |
| `MCP_PROVIDER_TOKEN` | yes | OAuth2 access token |
| `MCP_PROVIDER_REFRESH_TOKEN` | recommended | OAuth2 refresh token for auto-renewal |
| `MCP_PROVIDER_CLIENT_ID` | recommended | OAuth2 client ID |
| `MCP_PROVIDER_CLIENT_SECRET` | recommended | OAuth2 client secret |

### Provider — IMAP/SMTP

| Variable | Required | Default | Description |
|---|---|---|---|
| `MCP_PROVIDER_TYPE` | yes | — | `imap_smtp` |
| `MCP_PROVIDER_IMAP_HOST` | yes | `MCP_PROVIDER_URL` | IMAP server hostname |
| `MCP_PROVIDER_IMAP_PORT` | no | `993` | IMAP port (SSL) |
| `MCP_PROVIDER_SMTP_HOST` | yes | `MCP_PROVIDER_URL` | SMTP server hostname |
| `MCP_PROVIDER_SMTP_PORT` | no | `465` | SMTP port (SSL) |
| `MCP_PROVIDER_USERNAME` | yes | — | Login username / email address |
| `MCP_PROVIDER_TOKEN` | yes | — | Password or app password |

### Permissions

| Variable | Default | Description |
|---|---|---|
| `MCP_PERMISSIONS_READ` | `true` | Enable read tools |
| `MCP_PERMISSIONS_WRITE` | `true` | Enable write/send tools |
| `MCP_PERMISSIONS_DELETE` | `false` | Enable delete/trash tools |
| `MCP_TOOL_ALLOW` | _(none)_ | Comma-separated tool names to always allow |
| `MCP_TOOL_DENY` | _(none)_ | Comma-separated tool names to always deny |

---

## Development

```bash
# Install dev dependencies
uv sync --dev

# Run tests
uv run pytest

# Run tests excluding integration tests
uv run pytest -m "not integration"
```
