"""Batch tools — composite operations across multiple messages and folders."""

import json

from fastmcp import FastMCP

from hardmcp.models.email import Folder, Message
from hardmcp.permissions import PermissionCategory, PermissionConfig
from hardmcp.server import tool_with_permission


def register(mcp: FastMCP, perms: PermissionConfig, client) -> None:
    @tool_with_permission(mcp, perms, PermissionCategory.READ)
    async def get_unread_summary() -> str:
        """Get a summary of unread message counts across all folders."""
        data = await client.list_folders()
        folders = [Folder(**d) for d in data]
        summary = [f for f in folders if f.unread_count > 0]
        if not summary:
            return "No unread messages in any folder."
        lines = [f"{f.name}: {f.unread_count} unread" for f in summary]
        total = sum(f.unread_count for f in summary)
        lines.append(f"---\nTotal unread: {total}")
        return "\n".join(lines)

    @tool_with_permission(mcp, perms, PermissionCategory.WRITE)
    async def batch_mark_read(message_ids: list[str]) -> str:
        """Mark multiple messages as read in one operation.

        Args:
            message_ids: List of message IDs to mark as read.
        """
        results = []
        for mid in message_ids:
            await client.mark_read(mid)
            results.append(mid)
        return f"Marked {len(results)} messages as read."

    @tool_with_permission(mcp, perms, PermissionCategory.WRITE)
    async def batch_move_messages(message_ids: list[str], folder_id: str) -> str:
        """Move multiple messages to a folder in one operation.

        Args:
            message_ids: List of message IDs to move.
            folder_id: Target folder ID.
        """
        results = []
        for mid in message_ids:
            await client.move_message(mid, folder_id)
            results.append(mid)
        return f"Moved {len(results)} messages to folder {folder_id}."

    @tool_with_permission(mcp, perms, PermissionCategory.DELETE)
    async def batch_delete_messages(message_ids: list[str]) -> str:
        """Permanently delete multiple messages in one operation.

        Args:
            message_ids: List of message IDs to delete.
        """
        results = []
        for mid in message_ids:
            await client.delete_message(mid)
            results.append(mid)
        return f"Deleted {len(results)} messages."

    @tool_with_permission(mcp, perms, PermissionCategory.WRITE)
    async def batch_flag_messages(message_ids: list[str], unflag: bool = False) -> str:
        """Flag or unflag multiple messages in one operation.

        Args:
            message_ids: List of message IDs.
            unflag: If true, remove flags instead of adding them.
        """
        for mid in message_ids:
            if unflag:
                await client.unflag_message(mid)
            else:
                await client.flag_message(mid)
        action = "Unflagged" if unflag else "Flagged"
        return f"{action} {len(message_ids)} messages."

    @tool_with_permission(mcp, perms, PermissionCategory.READ)
    async def export_inbox_batch(folder_id: str = "INBOX", limit: int = 100) -> str:
        """Export messages from a folder as JSON for external processing.

        Args:
            folder_id: The folder to export from (default INBOX).
            limit: Maximum messages to export.
        """
        data = await client.list_messages(folder_id, limit, 0)
        msgs = [Message(**d) for d in data]
        export = []
        for m in msgs:
            export.append({
                "id": m.id,
                "subject": m.subject,
                "from": m.from_,
                "to": m.to,
                "date": m.date,
                "snippet": m.snippet,
                "is_read": m.is_read,
                "is_flagged": m.is_flagged,
                "has_attachments": m.has_attachments,
            })
        return json.dumps(export, indent=2)

    @tool_with_permission(mcp, perms, PermissionCategory.READ)
    async def search_all_folders(query: str, limit_per_folder: int = 10) -> str:
        """Search for messages across all folders.

        Args:
            query: Search query string.
            limit_per_folder: Maximum results per folder.
        """
        folders_data = await client.list_folders()
        folders = [Folder(**d) for d in folders_data]
        all_results: list[str] = []
        for folder in folders:
            results = await client.search_messages(query, folder.id, limit_per_folder)
            if results:
                msgs = [Message(**d) for d in results]
                all_results.append(f"--- {folder.name} ({len(msgs)} matches) ---")
                all_results.extend(str(m) for m in msgs)
        if not all_results:
            return f"No messages matching '{query}' found in any folder."
        return "\n".join(all_results)
