"""Thread tools — list and read conversation threads."""

from fastmcp import FastMCP

from hardmcp.models.email import Thread
from hardmcp.permissions import PermissionCategory, PermissionConfig
from hardmcp.server import tool_with_permission


def register(mcp: FastMCP, perms: PermissionConfig, client) -> None:
    @tool_with_permission(mcp, perms, PermissionCategory.READ)
    async def list_threads(limit: int = 50) -> str:
        """List conversation threads.

        Args:
            limit: Maximum threads to return.
        """
        data = await client.list_threads(limit)
        threads = [Thread(**d) for d in data]
        return "\n---\n".join(str(t) for t in threads)

    @tool_with_permission(mcp, perms, PermissionCategory.READ)
    async def get_thread(thread_id: str) -> str:
        """Get a conversation thread with all its messages.

        Args:
            thread_id: The thread ID.
        """
        data = await client.get_thread(thread_id)
        return str(Thread(**data))
