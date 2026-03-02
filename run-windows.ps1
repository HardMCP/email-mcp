#Requires -Version 5.1
<#
.SYNOPSIS
    Run mcp-email on Windows with Outlook COM automation support.

.DESCRIPTION
    Creates a Windows Python environment via uv and starts the mcp-email MCP
    server using SSE transport so it can be reached from WSL or Claude Desktop.
    Outlook must be open before starting the server.

.PARAMETER Port
    TCP port to listen on. Default: 8000.

.PARAMETER BindHost
    Address to bind. Default: 127.0.0.1.
    Use 0.0.0.0 to accept from all interfaces (needed for WSL2 NAT networking).

.PARAMETER Token
    Bearer token for HTTP auth. Reads MCP_TOKEN env var if not set.
    Leave empty to disable auth (only safe on loopback).

.PARAMETER RepoPath
    Path to the mcp-email repository root. Defaults to the directory containing
    this script. Set this if running the script from outside the repo, e.g.:
        .\run-windows.ps1 -RepoPath C:\dev\mcp-email

.PARAMETER Rebuild
    Delete and recreate the virtual environment before starting.

.EXAMPLE
    .\run-windows.ps1
    Start on http://127.0.0.1:8000/sse (WSL2 mirrored networking or Claude Desktop).

.EXAMPLE
    .\run-windows.ps1 -BindHost 0.0.0.0 -Port 8000 -Token mysecret
    Bind to all interfaces with bearer token auth (WSL2 NAT or remote clients).
#>
param(
    [int]   $Port      = 62725,
    [string]$BindHost  = "127.0.0.1",
    [string]$Token     = $env:MCP_TOKEN,
    [string]$RepoPath  = $PSScriptRoot,
    [switch]$Rebuild
)

$ErrorActionPreference = "Stop"

Write-Host ""
Write-Host "  mcp-email  -  Outlook COM launcher" -ForegroundColor Cyan
Write-Host ""

# -- Resolve repo path ---------------------------------------------------------
if (-not (Test-Path (Join-Path $RepoPath "pyproject.toml"))) {
    Write-Error "pyproject.toml not found in '$RepoPath'. Pass -RepoPath to specify the repo location."
    exit 1
}
$RepoPath = (Resolve-Path $RepoPath).Path

# -- Warn if running from a UNC (WSL) path -------------------------------------
if ($RepoPath.StartsWith("\\")) {
    Write-Warning "Running from a UNC path ($RepoPath)."
    Write-Warning "For best results, clone the repo to a Windows-native path (e.g. C:\dev\mcp-email)."
    Write-Warning "UNC-based editable installs may fail or be slow."
    Write-Host ""
}

# -- Outlook check -------------------------------------------------------------
if (-not (Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue)) {
    Write-Warning "Outlook does not appear to be running."
    Write-Warning "Please open Outlook before starting the server, then retry."
    Write-Host ""
    Write-Host "Press any key to continue anyway, or Ctrl+C to exit." -ForegroundColor Yellow
    $null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
    Write-Host ""
}

# -- Find or install uv --------------------------------------------------------
$uvCmd = Get-Command uv -ErrorAction SilentlyContinue
if (-not $uvCmd) {
    Write-Host "uv not found - installing..." -ForegroundColor Yellow
    Invoke-RestMethod "https://astral.sh/uv/install.ps1" | Invoke-Expression
    # Reload user PATH so uv is visible in this session
    $env:PATH = [Environment]::GetEnvironmentVariable("PATH", "User") + ";" + $env:PATH
    $uvCmd = Get-Command uv -ErrorAction SilentlyContinue
    if (-not $uvCmd) {
        Write-Error "Could not locate uv after install. Add it to PATH and retry."
        exit 1
    }
}
Write-Host "uv: $($uvCmd.Source)" -ForegroundColor DarkGray

# -- Virtual environment -------------------------------------------------------
# Use .venv-win so it coexists with a WSL .venv in the same repo tree.
$VenvDir   = Join-Path $RepoPath ".venv-win"
$PythonExe = Join-Path $VenvDir "Scripts\python.exe"

if ($Rebuild -and (Test-Path $VenvDir)) {
    Write-Host "Removing existing venv..." -ForegroundColor Yellow
    Remove-Item -Recurse -Force $VenvDir
}

if (-not (Test-Path $PythonExe)) {
    Write-Host "Creating virtual environment (Python 3.13)..." -ForegroundColor Cyan
    & uv venv --python 3.13 $VenvDir
    if ($LASTEXITCODE -ne 0) { Write-Error "Failed to create virtual environment."; exit 1 }
}

Write-Host "Syncing mcp-email[outlook] dependencies..." -ForegroundColor Cyan
& uv pip install --python $PythonExe -e "$RepoPath[outlook]" --quiet
if ($LASTEXITCODE -ne 0) { Write-Error "Dependency installation failed."; exit 1 }

# -- Set environment -----------------------------------------------------------
$env:MCP_TRANSPORT    = "sse"
$env:MCP_HOST         = $BindHost
$env:MCP_PORT         = "$Port"
$env:MCP_PROVIDER_TYPE = "outlook_com"
if ($Token) { $env:MCP_TOKEN = $Token }

# -- Print connection info -----------------------------------------------------
# 0.0.0.0 means bind-all; clients still connect via localhost or a specific IP.
$displayHost = if ($BindHost -eq "0.0.0.0") { "localhost" } else { $BindHost }

Write-Host ""
Write-Host "  Server : http://$($BindHost):$Port/sse" -ForegroundColor Green
Write-Host ""
Write-Host "  Claude Desktop (Windows) - add to claude_desktop_config.json:"
Write-Host "    `"mcp-email`": { `"type`": `"sse`", `"url`": `"http://$($displayHost):$Port/sse`" }" -ForegroundColor White
Write-Host ""
Write-Host "  Claude Code in WSL (mirrored networking):"
Write-Host "    `"mcp-email`": { `"type`": `"sse`", `"url`": `"http://$($displayHost):$Port/sse`" }" -ForegroundColor White
Write-Host ""
Write-Host "  Claude Code in WSL (NAT networking) - find the Windows host IP:"
Write-Host "    cat /etc/resolv.conf | grep nameserver | awk '{ print `$2 }'" -ForegroundColor White
Write-Host "    Then use: http://<windows-ip>:$Port/sse" -ForegroundColor DarkGray
if ($BindHost -eq "127.0.0.1") {
    Write-Host ""
    Write-Host "  NOTE: loopback binding (127.0.0.1) is only reachable from WSL with" -ForegroundColor Yellow
    Write-Host "  mirrored networking. Run with -BindHost 0.0.0.0 for NAT networking." -ForegroundColor Yellow
}
if ($Token) {
    Write-Host ""
    Write-Host "  Auth   : Bearer token required" -ForegroundColor Yellow
    Write-Host "    Add to MCP client config: `"headers`": { `"Authorization`": `"Bearer $Token`" }" -ForegroundColor White
}
Write-Host ""
Write-Host "  Press Ctrl+C to stop." -ForegroundColor DarkGray
Write-Host ""

# -- Run server ----------------------------------------------------------------
& $PythonExe -m mcp_email.server
