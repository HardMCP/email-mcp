"""Search tools — query messages across folders."""

from fastmcp import FastMCP

from hardmcp.models.email import Message
from hardmcp.permissions import PermissionCategory, PermissionConfig
from hardmcp.server import tool_with_permission


def register(mcp: FastMCP, perms: PermissionConfig, client) -> None:
    @tool_with_permission(mcp, perms, PermissionCategory.READ)
    async def search_messages(query: str, folder_id: str | None = None, limit: int = 50) -> str:
        """Search messages by query string.

        Args:
            query: Search query (provider-specific syntax, e.g. Gmail query operators).
            folder_id: Optional folder to restrict the search to.
            limit: Maximum results to return.
        """
        data = await client.search_messages(query, folder_id, limit)
        msgs = [Message(**d) for d in data]
        return "\n---\n".join(str(m) for m in msgs)
