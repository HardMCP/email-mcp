"""Inbox analysis tools — batch email data to Anthropic for AI analysis."""

from fastmcp import FastMCP

from hardmcp.batch import (
    BatchStatus,
    check_batch,
    list_batches,
    register_batch,
    submit_batch,
    update_batch,
)
from hardmcp.models.email import Message
from hardmcp.permissions import PermissionCategory, PermissionConfig
from hardmcp.server import tool_with_permission

_ANALYSIS_PROMPT = """\
You are analyzing email metadata (sender, subject, date, snippet) from a user's inbox.

Your tasks:
1. Identify distinct TEAMS or groups of senders (e.g. "US Bond RV", "MBS", "Macro RV", "Repo")
   by inferring team membership from sender names, email addresses, and subject patterns.
   Do not cap the number of teams — identify as many distinct groups as the data supports.
2. Recommend an optimal folder structure — one folder per team/topic.
3. For each folder, provide routing RULES: patterns (sender domain, subject keywords, sender name)
   that an LLM or email rule system can use to route emails automatically.
4. Flag any emails requiring human attention vs. automated/script-generated emails.

Format:
## <Folder Name>
- Rule: <routing criteria>
- Rule: <routing criteria>
[NEEDS ATTENTION: <list message IDs if any emails here need action>]

Then:
## EMAILS NEEDING ATTENTION
- <id> | <from> | <subject> | <date> | <reason>
"""


def register(mcp: FastMCP, perms: PermissionConfig, client) -> None:
    @tool_with_permission(mcp, perms, PermissionCategory.WRITE)
    async def submit_inbox_analysis(
        folder_id: str = "INBOX",
        max_messages: int = 200,
        prompt: str = "",
    ) -> str:
        """Fetch inbox messages and submit for AI analysis via Anthropic Batch API.

        Returns a BatchStatus. If ANTHROPIC_API_KEY is set, the batch is submitted
        directly (status=submitted). Otherwise a payload file is written for external
        submission (status=pending_submission) — call register_inbox_batch after
        submitting the payload file.

        Check results with check_inbox_analysis using the returned id.

        Args:
            folder_id: Folder to analyze (default INBOX).
            max_messages: Maximum messages to include (default 200).
            prompt: Custom analysis prompt (uses default if empty).
        """
        data = await client.list_messages(folder_id, max_messages, 0)
        msgs = []
        for d in data:
            m = Message(**d)
            # Strip body fields — not needed for routing/organization analysis
            m = m.model_copy(update={"body_text": "", "body_html": ""})
            msgs.append(m)

        status = await submit_batch(
            msgs,
            prompt or _ANALYSIS_PROMPT,
            description=f"Inbox analysis: {folder_id} ({len(msgs)} messages)",
        )
        return str(status)

    @tool_with_permission(mcp, perms, PermissionCategory.WRITE)
    def register_inbox_batch(
        batch_id: str,
        local_id: str = "",
        description: str = "",
    ) -> str:
        """Register an externally submitted Anthropic batch by its Anthropic batch ID.

        Call this after a local LLM submits a pending_submission payload.

        Args:
            batch_id: The Anthropic batch ID (e.g. "msgbatch_01abc...").
            local_id: The local ID from the pending BatchStatus (optional).
            description: Optional description.
        """
        status = register_batch(batch_id, local_id or None, description=description)
        return str(status)

    @tool_with_permission(mcp, perms, PermissionCategory.READ)
    async def check_inbox_analysis(local_id: str) -> str:
        """Check the status of a submitted inbox analysis batch.

        Polls Anthropic API if ANTHROPIC_API_KEY is set and batch is in-flight.
        Returns cached state for pending_submission, completed, or failed batches.

        Args:
            local_id: The local batch ID from submit_inbox_analysis.
        """
        status = await check_batch(local_id)
        return str(status)

    @tool_with_permission(mcp, perms, PermissionCategory.WRITE)
    def update_inbox_batch(
        local_id: str,
        batch_id: str = "",
        status: str = "",
        result: str = "",
    ) -> str:
        """Update a batch entry after external submission or out-of-band result delivery.

        Args:
            local_id: The local batch ID to update.
            batch_id: Anthropic batch ID to record (if submitted externally).
            status: New status string (e.g. "submitted", "completed", "failed").
            result: Result text to store (if obtained out-of-band).
        """
        updated = update_batch(
            local_id,
            batch_id=batch_id or None,
            status=status or None,
            result=result or None,
        )
        return str(updated)

    @tool_with_permission(mcp, perms, PermissionCategory.READ)
    def list_inbox_analyses() -> str:
        """List all inbox analysis batches, most recent first."""
        batches = list_batches()
        if not batches:
            return "No inbox analyses found."
        return "\n---\n".join(str(b) for b in batches)
