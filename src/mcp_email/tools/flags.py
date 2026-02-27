"""Flag tools — mark read/unread, flag/unflag messages."""

from fastmcp import FastMCP

from hardmcp.models.email import Message
from hardmcp.permissions import PermissionCategory, PermissionConfig
from hardmcp.server import tool_with_permission


def register(mcp: FastMCP, perms: PermissionConfig, client) -> None:
    @tool_with_permission(mcp, perms, PermissionCategory.WRITE)
    async def mark_read(message_id: str) -> str:
        """Mark a message as read.

        Args:
            message_id: The message ID.
        """
        data = await client.mark_read(message_id)
        return str(Message(**data))

    @tool_with_permission(mcp, perms, PermissionCategory.WRITE)
    async def mark_unread(message_id: str) -> str:
        """Mark a message as unread.

        Args:
            message_id: The message ID.
        """
        data = await client.mark_unread(message_id)
        return str(Message(**data))

    @tool_with_permission(mcp, perms, PermissionCategory.WRITE)
    async def flag_message(message_id: str) -> str:
        """Flag/star a message for follow-up.

        Args:
            message_id: The message ID.
        """
        data = await client.flag_message(message_id)
        return str(Message(**data))

    @tool_with_permission(mcp, perms, PermissionCategory.WRITE)
    async def unflag_message(message_id: str) -> str:
        """Remove the flag/star from a message.

        Args:
            message_id: The message ID.
        """
        data = await client.unflag_message(message_id)
        return str(Message(**data))
