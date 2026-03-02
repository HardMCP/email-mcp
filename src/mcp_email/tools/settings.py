"""Settings tools — rules, vacation responder, profile."""

import json

from fastmcp import FastMCP

from hardmcp.models.email import Rule, RuleAction, RuleCriteria, Profile
from hardmcp.permissions import PermissionCategory, PermissionConfig
from hardmcp.server import tool_with_permission


def register(mcp: FastMCP, perms: PermissionConfig, client) -> None:
    @tool_with_permission(mcp, perms, PermissionCategory.READ)
    async def list_rules() -> str:
        """List all email filter rules."""
        data = await client.list_rules()
        rules = [Rule(**d) for d in data]
        return "\n---\n".join(str(r) for r in rules)

    @tool_with_permission(mcp, perms, PermissionCategory.READ)
    async def get_rule(rule_id: str) -> str:
        """Get a specific email filter rule by ID.

        Args:
            rule_id: The rule ID.
        """
        data = await client.get_rule(rule_id)
        return str(Rule(**data))

    @tool_with_permission(mcp, perms, PermissionCategory.WRITE)
    async def create_rule(criteria: dict, action: dict) -> str:
        """Create a new email filter rule.

        Args:
            criteria: Filter matching criteria (e.g. {"from": "user@example.com", "subject": "invoice"}).
            action: Actions to perform on matches (e.g. {"addLabelIds": ["IMPORTANT"], "removeLabelIds": ["UNREAD"]}).
        """
        validated_criteria = RuleCriteria(**criteria)
        validated_action = RuleAction(**action)
        data = await client.create_rule(
            validated_criteria.model_dump(by_alias=True, exclude_none=True),
            validated_action.model_dump(by_alias=True, exclude_none=True),
        )
        return str(Rule(**data))

    @tool_with_permission(mcp, perms, PermissionCategory.DELETE)
    async def delete_rule(rule_id: str) -> str:
        """Delete an email filter rule.

        Args:
            rule_id: The rule ID.
        """
        await client.delete_rule(rule_id)
        return f"Rule {rule_id} deleted."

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
