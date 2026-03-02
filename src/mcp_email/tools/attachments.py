"""Attachment tools — list and retrieve message attachments."""

from fastmcp import FastMCP

from hardmcp.models.email import Attachment
from hardmcp.permissions import PermissionCategory, PermissionConfig
from hardmcp.server import tool_with_permission


def register(mcp: FastMCP, perms: PermissionConfig, client) -> None:
    @tool_with_permission(mcp, perms, PermissionCategory.READ)
    async def list_attachments(message_id: str) -> str:
        """List all attachments on a message.

        Args:
            message_id: The message ID.
        """
        data = await client.list_attachments(message_id)
        attachments = [Attachment(**d) for d in data]
        return "\n---\n".join(str(a) for a in attachments)

    @tool_with_permission(mcp, perms, PermissionCategory.READ)
    async def get_attachment(message_id: str, attachment_id: str) -> str:
        """Get metadata and download info for an attachment.

        Args:
            message_id: The message ID.
            attachment_id: The attachment ID.
        """
        data = await client.get_attachment(message_id, attachment_id)
        return str(Attachment(**data))
