"""Settings tools — filters, vacation responder, profile."""

import json

from fastmcp import FastMCP

from hardmcp.models.email import FilterRule, Profile
from hardmcp.permissions import PermissionCategory, PermissionConfig
from hardmcp.server import tool_with_permission


def register(mcp: FastMCP, perms: PermissionConfig, client) -> None:
    @tool_with_permission(mcp, perms, PermissionCategory.READ)
    async def list_filters() -> str:
        """List all email filter rules."""
        data = await client.list_filters()
        filters = [FilterRule(**d) for d in data]
        return "\n".join(str(f) for f in filters)

    @tool_with_permission(mcp, perms, PermissionCategory.WRITE)
    async def create_filter(criteria: dict, action: dict) -> str:
        """Create a new email filter rule.

        Args:
            criteria: Filter matching criteria (e.g. {"from": "user@example.com", "subject": "invoice"}).
            action: Actions to perform on matches (e.g. {"addLabelIds": ["IMPORTANT"], "markRead": true}).
        """
        data = await client.create_filter(criteria, action)
        return str(FilterRule(**data))

    @tool_with_permission(mcp, perms, PermissionCategory.DELETE)
    async def delete_filter(filter_id: str) -> str:
        """Delete an email filter rule.

        Args:
            filter_id: The filter rule ID.
        """
        await client.delete_filter(filter_id)
        return f"Filter {filter_id} deleted."

    @tool_with_permission(mcp, perms, PermissionCategory.READ)
    async def get_vacation_settings() -> str:
        """Get the current vacation/auto-reply settings."""
        data = await client.get_vacation_settings()
        return json.dumps(data, indent=2)

    @tool_with_permission(mcp, perms, PermissionCategory.WRITE)
    async def update_vacation_settings(settings: dict) -> str:
        """Update vacation/auto-reply settings.

        Args:
            settings: Vacation settings dict (e.g. {"enableAutoReply": true, "responseSubject": "OOO", "responseBodyPlainText": "I am away."}).
        """
        data = await client.update_vacation_settings(settings)
        return json.dumps(data, indent=2)

    @tool_with_permission(mcp, perms, PermissionCategory.READ)
    async def get_profile() -> str:
        """Get the authenticated user's email profile."""
        data = await client.get_profile()
        return str(Profile(**data))
