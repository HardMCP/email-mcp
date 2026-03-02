"""Folder tools."""

from fastmcp import FastMCP

from hardmcp.models.email import Folder
from hardmcp.permissions import PermissionCategory, PermissionConfig
from hardmcp.server import tool_with_permission


def register(mcp: FastMCP, perms: PermissionConfig, client) -> None:
    @tool_with_permission(mcp, perms, PermissionCategory.READ)
    async def list_folders() -> str:
        """List all email folders/labels."""
        data = await client.list_folders()
        folders = [Folder(**d) for d in data]
        return "\n---\n".join(str(f) for f in folders)

    @tool_with_permission(mcp, perms, PermissionCategory.READ)
    async def get_folder(folder_id: str) -> str:
        """Get details of a specific email folder.

        Args:
            folder_id: The folder ID.
        """
        data = await client.get_folder(folder_id)
        return str(Folder(**data))

    @tool_with_permission(mcp, perms, PermissionCategory.WRITE)
    async def create_folder(name: str, parent_id: str | None = None) -> str:
        """Create a new email folder.

        Args:
            name: Folder name.
            parent_id: Parent folder ID for nesting (optional).
        """
        data = await client.create_folder(name, parent_id)
        return str(Folder(**data))

    @tool_with_permission(mcp, perms, PermissionCategory.WRITE)
    async def rename_folder(folder_id: str, new_name: str) -> str:
        """Rename an existing email folder.

        Args:
            folder_id: The folder ID.
            new_name: New name for the folder.
        """
        data = await client.rename_folder(folder_id, new_name)
        return str(Folder(**data))

    @tool_with_permission(mcp, perms, PermissionCategory.DELETE)
    async def delete_folder(folder_id: str) -> str:
        """Delete an email folder.

        Args:
            folder_id: The folder ID.
        """
        await client.delete_folder(folder_id)
        return f"Folder {folder_id} deleted."
