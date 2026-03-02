"""Draft tools — list, read, create, update, send, delete."""

from fastmcp import FastMCP

from hardmcp.models.email import Draft, Message
from hardmcp.permissions import PermissionCategory, PermissionConfig
from hardmcp.server import tool_with_permission


def register(mcp: FastMCP, perms: PermissionConfig, client) -> None:
    @tool_with_permission(mcp, perms, PermissionCategory.READ)
    async def list_drafts(limit: int = 50) -> str:
        """List all email drafts.

        Args:
            limit: Maximum drafts to return.
        """
        data = await client.list_drafts(limit)
        drafts = [Draft(**d) for d in data]
        return "\n---\n".join(str(d) for d in drafts)

    @tool_with_permission(mcp, perms, PermissionCategory.READ)
    async def get_draft(draft_id: str) -> str:
        """Get a draft by ID.

        Args:
            draft_id: The draft ID.
        """
        data = await client.get_draft(draft_id)
        return str(Draft(**data))

    @tool_with_permission(mcp, perms, PermissionCategory.WRITE)
    async def create_draft(
        to: str,
        subject: str,
        body: str,
        cc: str = "",
        bcc: str = "",
        html: bool = False,
    ) -> str:
        """Create a new email draft.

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
        data = await client.create_draft(to_list, subject, body, cc_list, bcc_list, html)
        return str(Draft(**data))

    @tool_with_permission(mcp, perms, PermissionCategory.WRITE)
    async def update_draft(
        draft_id: str,
        to: str | None = None,
        subject: str | None = None,
        body: str | None = None,
        cc: str | None = None,
        bcc: str | None = None,
        html: bool | None = None,
    ) -> str:
        """Update an existing draft.

        Args:
            draft_id: The draft ID.
            to: Comma-separated recipient email addresses (optional).
            subject: Updated subject (optional).
            body: Updated body content (optional).
            cc: Comma-separated CC addresses (optional).
            bcc: Comma-separated BCC addresses (optional).
            html: Whether body is HTML (optional).
        """
        updates: dict = {}
        if to is not None:
            updates["to"] = [a.strip() for a in to.split(",") if a.strip()]
        if subject is not None:
            updates["subject"] = subject
        if body is not None:
            updates["body"] = body
        if cc is not None:
            updates["cc"] = [a.strip() for a in cc.split(",") if a.strip()]
        if bcc is not None:
            updates["bcc"] = [a.strip() for a in bcc.split(",") if a.strip()]
        if html is not None:
            updates["html"] = html
        data = await client.update_draft(draft_id, updates)
        return str(Draft(**data))

    @tool_with_permission(mcp, perms, PermissionCategory.WRITE)
    async def send_draft(draft_id: str) -> str:
        """Send an existing draft.

        Args:
            draft_id: The draft ID to send.
        """
        data = await client.send_draft(draft_id)
        return str(Message(**data))

    @tool_with_permission(mcp, perms, PermissionCategory.DELETE)
    async def delete_draft(draft_id: str) -> str:
        """Delete a draft.

        Args:
            draft_id: The draft ID.
        """
        await client.delete_draft(draft_id)
        return f"Draft {draft_id} deleted."
