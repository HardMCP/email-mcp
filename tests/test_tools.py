"""Tests for tool registration and permission filtering."""

import pytest
from unittest.mock import MagicMock, patch, AsyncMock

from fastmcp import FastMCP
from hardmcp.config import ProviderConfig
from hardmcp.permissions import PermissionCategory, PermissionConfig, is_tool_permitted


def _get_tool_names(mcp: FastMCP) -> set[str]:
    """Extract registered tool names from a FastMCP instance."""
    return {k.split(":")[1].split("@")[0] for k in mcp._local_provider._components if k.startswith("tool:")}


# --- Tool name lists by category ---
# These must match the actual tool definitions in the tools/ modules.

READ_TOOLS = {
    "check_inbox_analysis",
    "export_inbox_batch",
    "get_attachment",
    "get_draft",
    "get_folder",
    "get_message",
    "get_message_headers",
    "get_message_raw",
    "get_profile",
    "get_rule",
    "get_thread",
    "get_unread_summary",
    "get_vacation_settings",
    "list_attachments",
    "list_drafts",
    "list_folders",
    "list_inbox_analyses",
    "list_messages",
    "list_rules",
    "list_threads",
    "search_all_folders",
    "search_messages",
}

WRITE_TOOLS = {
    "batch_flag_messages",
    "batch_mark_read",
    "batch_move_messages",
    "create_draft",
    "create_rule",
    "create_folder",
    "flag_message",
    "forward_message",
    "mark_read",
    "mark_unread",
    "move_message",
    "register_inbox_batch",
    "rename_folder",
    "reply_message",
    "send_draft",
    "send_message",
    "submit_inbox_analysis",
    "trash_message",
    "unflag_message",
    "untrash_message",
    "update_draft",
    "update_inbox_batch",
    "update_vacation_settings",
}

DELETE_TOOLS = {
    "batch_delete_messages",
    "delete_draft",
    "delete_rule",
    "delete_folder",
    "delete_message",
}

ALL_TOOLS = READ_TOOLS | WRITE_TOOLS | DELETE_TOOLS


def _register_and_collect(perms: PermissionConfig) -> set[str]:
    """Register tools with the given permissions and return the set of registered tool names."""
    mcp = FastMCP("test-email")
    client = MagicMock()
    provider_config = ProviderConfig(provider_type="gmail", token="test")

    from mcp_email.tools import register_all

    register_all(mcp, provider_config, perms, client)

    return _get_tool_names(mcp)


class TestToolRegistration:
    """Verify that tools are correctly registered based on permissions."""

    def test_all_tools_registered_with_full_permissions(self):
        """With all permissions enabled, all tools should be registered."""
        perms = PermissionConfig(read=True, write=True, delete=True)
        registered = _register_and_collect(perms)
        assert registered == ALL_TOOLS, (
            f"Mismatch: expected {len(ALL_TOOLS)} tools, got {len(registered)}.\n"
            f"Missing: {ALL_TOOLS - registered}\n"
            f"Extra: {registered - ALL_TOOLS}"
        )

    def test_total_tool_count(self):
        """Verify the total number of tools."""
        perms = PermissionConfig(read=True, write=True, delete=True)
        registered = _register_and_collect(perms)
        assert len(registered) == 50

    def test_delete_tools_hidden_when_delete_false(self):
        """DELETE tools must not be registered when delete=False."""
        perms = PermissionConfig(read=True, write=True, delete=False)
        registered = _register_and_collect(perms)
        for tool_name in DELETE_TOOLS:
            assert tool_name not in registered, f"{tool_name} should be hidden"
        # READ and WRITE tools should still be present
        for tool_name in READ_TOOLS | WRITE_TOOLS:
            assert tool_name in registered, f"{tool_name} should be registered"

    def test_write_tools_hidden_when_write_false(self):
        """WRITE tools must not be registered when write=False."""
        perms = PermissionConfig(read=True, write=False, delete=False)
        registered = _register_and_collect(perms)
        for tool_name in WRITE_TOOLS:
            assert tool_name not in registered, f"{tool_name} should be hidden"
        for tool_name in DELETE_TOOLS:
            assert tool_name not in registered, f"{tool_name} should be hidden"
        # Only READ tools should remain
        assert registered == READ_TOOLS

    def test_read_tools_hidden_when_read_false(self):
        """READ tools must not be registered when read=False."""
        perms = PermissionConfig(read=False, write=True, delete=True)
        registered = _register_and_collect(perms)
        for tool_name in READ_TOOLS:
            assert tool_name not in registered, f"{tool_name} should be hidden"
        assert registered == WRITE_TOOLS | DELETE_TOOLS

    def test_all_permissions_false(self):
        """No tools should be registered when all permissions are disabled."""
        perms = PermissionConfig(read=False, write=False, delete=False)
        registered = _register_and_collect(perms)
        assert len(registered) == 0

    def test_atomic_deny_overrides_category(self):
        """Atomic deny removes specific tools even if category is enabled."""
        perms = PermissionConfig(
            read=True,
            write=True,
            delete=True,
            deny_tools=frozenset({"send_message", "delete_message"}),
        )
        registered = _register_and_collect(perms)
        assert "send_message" not in registered
        assert "delete_message" not in registered
        # Other tools in same categories still registered
        assert "list_messages" in registered
        assert "delete_folder" in registered

    def test_atomic_allow_overrides_category(self):
        """Atomic allow enables specific tools even if category is disabled."""
        perms = PermissionConfig(
            read=True,
            write=False,
            delete=False,
            allow_tools=frozenset({"send_message", "delete_message"}),
        )
        registered = _register_and_collect(perms)
        assert "send_message" in registered
        assert "delete_message" in registered
        # Other write/delete tools still hidden
        assert "create_folder" not in registered
        assert "delete_folder" not in registered

    def test_atomic_deny_beats_atomic_allow(self):
        """Atomic deny takes precedence over atomic allow for the same tool."""
        perms = PermissionConfig(
            read=True,
            write=True,
            delete=True,
            allow_tools=frozenset({"send_message"}),
            deny_tools=frozenset({"send_message"}),
        )
        registered = _register_and_collect(perms)
        assert "send_message" not in registered


class TestPermissionSystem:
    """Verify the permission system correctly gates tools (email-specific names)."""

    def test_delete_denied_by_default(self):
        """Default config denies DELETE tools."""
        config = PermissionConfig()  # defaults: read=True, write=True, delete=False
        assert not is_tool_permitted("delete_message", PermissionCategory.DELETE, config)
        assert not is_tool_permitted("delete_folder", PermissionCategory.DELETE, config)
        assert not is_tool_permitted("delete_draft", PermissionCategory.DELETE, config)
        assert not is_tool_permitted("delete_rule", PermissionCategory.DELETE, config)
        assert not is_tool_permitted("batch_delete_messages", PermissionCategory.DELETE, config)

    def test_read_write_allowed_by_default(self):
        """Default config allows READ and WRITE tools."""
        config = PermissionConfig()
        assert is_tool_permitted("list_messages", PermissionCategory.READ, config)
        assert is_tool_permitted("send_message", PermissionCategory.WRITE, config)
        assert is_tool_permitted("mark_read", PermissionCategory.WRITE, config)
        assert is_tool_permitted("search_messages", PermissionCategory.READ, config)

    def test_atomic_deny_overrides_meta(self):
        """Atomic deny wins over meta category."""
        config = PermissionConfig(write=True, deny_tools=frozenset({"send_message"}))
        assert not is_tool_permitted("send_message", PermissionCategory.WRITE, config)
        # Other write tools still allowed
        assert is_tool_permitted("create_draft", PermissionCategory.WRITE, config)

    def test_atomic_allow_overrides_meta(self):
        """Atomic allow overrides meta category denial."""
        config = PermissionConfig(delete=False, allow_tools=frozenset({"delete_message"}))
        assert is_tool_permitted("delete_message", PermissionCategory.DELETE, config)
        # Other delete tools still denied
        assert not is_tool_permitted("delete_folder", PermissionCategory.DELETE, config)

    def test_deny_beats_allow(self):
        """Atomic deny beats atomic allow."""
        config = PermissionConfig(
            allow_tools=frozenset({"send_message"}),
            deny_tools=frozenset({"send_message"}),
        )
        assert not is_tool_permitted("send_message", PermissionCategory.WRITE, config)
