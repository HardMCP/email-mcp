"""Auto-register all tool modules."""

from fastmcp import FastMCP

from hardmcp.config import ProviderConfig
from hardmcp.permissions import PermissionConfig

from mcp_email.tools import (
    folders as folders_tools,
    messages as messages_tools,
    drafts as drafts_tools,
    threads as threads_tools,
    attachments as attachments_tools,
    search as search_tools,
    flags as flags_tools,
    settings as settings_tools,
    batch as batch_tools,
    analysis as analysis_tools,
    classify as classify_tools,
)


def register_all(
    mcp: FastMCP,
    provider_config: ProviderConfig,
    permission_config: PermissionConfig,
    client,
) -> None:
    """Register all tools with the MCP server."""
    folders_tools.register(mcp, permission_config, client)
    messages_tools.register(mcp, permission_config, client)
    drafts_tools.register(mcp, permission_config, client)
    threads_tools.register(mcp, permission_config, client)
    attachments_tools.register(mcp, permission_config, client)
    search_tools.register(mcp, permission_config, client)
    flags_tools.register(mcp, permission_config, client)
    settings_tools.register(mcp, permission_config, client)
    batch_tools.register(mcp, permission_config, client)
    analysis_tools.register(mcp, permission_config, client)
    classify_tools.register(mcp, permission_config, client)
