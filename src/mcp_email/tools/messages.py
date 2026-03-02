"""Message tools — list, read, send, reply, forward, move, trash, delete."""

import json

from fastmcp import FastMCP

from hardmcp.models.email import Message
from hardmcp.permissions import PermissionCategory, PermissionConfig
from hardmcp.server import tool_with_permission


def register(mcp: FastMCP, perms: PermissionConfig, client) -> None:
    @tool_with_permission(mcp, perms, PermissionCategory.READ)
    async def list_messages(folder_id: str, limit: int = 50, offset: int = 0) -> str:
        """List messages in a folder.

        Args:
            folder_id: The folder ID.
            limit: Maximum messages to return.
            offset: Number of messages to skip.
        """
        data = await client.list_messages(folder_id, limit, offset)
        msgs = [Message(**d) for d in data]
        return "\n---\n".join(str(m) for m in msgs)

    @tool_with_permission(mcp, perms, PermissionCategory.READ)
    async def get_message(message_id: str) -> str:
        """Get a message by ID with full body content.

        Args:
            message_id: The message ID.
        """
        data = await client.get_message(message_id)
        return str(Message(**data))

    @tool_with_permission(mcp, perms, PermissionCategory.READ)
    async def get_message_raw(message_id: str) -> str:
        """Get the raw RFC 2822 source of a message.

        Args:
            message_id: The message ID.
        """
        return await client.get_message_raw(message_id)

    @tool_with_permission(mcp, perms, PermissionCategory.READ)
    async def get_message_headers(message_id: str) -> str:
        """Get all headers of a message as key-value pairs.

        Args:
            message_id: The message ID.
        """
        data = await client.get_message_headers(message_id)
        return json.dumps(data, indent=2)

    @tool_with_permission(mcp, perms, PermissionCategory.WRITE)
    async def send_message(
        to: str,
        subject: str,
        body: str,
        cc: str = "",
        bcc: str = "",
        html: bool = False,
    ) -> str:
        """Send a new email message.

        Args:
            to: Comma-separated recipient email addresses.
            subject: Email subject.
            body: Email body content.
            cc: Comma-separated CC addresses.
            bcc: Comma-separated BCC addresses.
            html: Whether body is HTML.
        """
        to_list = [a.strip() for a in to.split(",") if a.strip()]
        cc_list = [a.strip() for a in cc.split(",") if a.strip()] if cc else None
        bcc_list = [a.strip() for a in bcc.split(",") if a.strip()] if bcc else None
        data = await client.send_message(to_list, subject, body, cc_list, bcc_list, html)
        return str(Message(**data))

    @tool_with_permission(mcp, perms, PermissionCategory.WRITE)
    async def reply_message(message_id: str, body: str, reply_all: bool = False) -> str:
        """Reply to a message.

        Args:
            message_id: The message ID to reply to.
            body: Reply body text.
            reply_all: Whether to reply to all recipients.
        """
        data = await client.reply_message(message_id, body, reply_all)
        return str(Message(**data))

    @tool_with_permission(mcp, perms, PermissionCategory.WRITE)
    async def forward_message(message_id: str, to: str, body: str = "") -> str:
        """Forward a message to new recipients.

        Args:
            message_id: The message ID to forward.
            to: Comma-separated recipient email addresses.
            body: Additional body text to prepend.
        """
        to_list = [a.strip() for a in to.split(",") if a.strip()]
        data = await client.forward_message(message_id, to_list, body)
        return str(Message(**data))

    @tool_with_permission(mcp, perms, PermissionCategory.WRITE)
    async def move_message(message_id: str, folder_id: str) -> str:
        """Move a message to another folder.

        Args:
            message_id: The message ID.
            folder_id: Target folder ID.
        """
        data = await client.move_message(message_id, folder_id)
        return str(Message(**data))

    @tool_with_permission(mcp, perms, PermissionCategory.WRITE)
    async def trash_message(message_id: str) -> str:
        """Move a message to the trash folder.

        Args:
            message_id: The message ID.
        """
        data = await client.trash_message(message_id)
        return str(Message(**data))

    @tool_with_permission(mcp, perms, PermissionCategory.WRITE)
    async def untrash_message(message_id: str) -> str:
        """Restore a message from the trash folder.

        Args:
            message_id: The message ID.
        """
        data = await client.untrash_message(message_id)
        return str(Message(**data))

    @tool_with_permission(mcp, perms, PermissionCategory.DELETE)
    async def delete_message(message_id: str) -> str:
        """Permanently delete a message (bypasses trash).

        Args:
            message_id: The message ID.
        """
        await client.delete_message(message_id)
        return f"Message {message_id} deleted."
