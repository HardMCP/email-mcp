"""Abstract base class for email provider clients."""

from __future__ import annotations

from abc import abstractmethod

from hardmcp.client import BaseClient


class EmailClient(BaseClient):
    """Abstract email provider client.

    All provider-specific API mapping happens in the provider implementation.
    """

    # --- Folders / Labels ---

    @abstractmethod
    async def list_folders(self) -> list[dict]: ...

    @abstractmethod
    async def get_folder(self, folder_id: str) -> dict: ...

    @abstractmethod
    async def create_folder(self, name: str, parent_id: str | None = None) -> dict: ...

    @abstractmethod
    async def rename_folder(self, folder_id: str, new_name: str) -> dict: ...

    @abstractmethod
    async def delete_folder(self, folder_id: str) -> None: ...

    # --- Messages ---

    @abstractmethod
    async def list_messages(
        self, folder_id: str, limit: int = 50, offset: int = 0
    ) -> list[dict]: ...

    @abstractmethod
    async def get_message(self, message_id: str) -> dict: ...

    @abstractmethod
    async def get_message_raw(self, message_id: str) -> str: ...

    @abstractmethod
    async def get_message_headers(self, message_id: str) -> dict: ...

    @abstractmethod
    async def send_message(
        self,
        to: list[str],
        subject: str,
        body: str,
        cc: list[str] | None = None,
        bcc: list[str] | None = None,
        html: bool = False,
    ) -> dict: ...

    @abstractmethod
    async def reply_message(
        self, message_id: str, body: str, reply_all: bool = False
    ) -> dict: ...

    @abstractmethod
    async def forward_message(
        self, message_id: str, to: list[str], body: str = ""
    ) -> dict: ...

    @abstractmethod
    async def move_message(self, message_id: str, folder_id: str) -> dict: ...

    @abstractmethod
    async def trash_message(self, message_id: str) -> dict: ...

    @abstractmethod
    async def untrash_message(self, message_id: str) -> dict: ...

    @abstractmethod
    async def delete_message(self, message_id: str) -> None: ...

    # --- Drafts ---

    @abstractmethod
    async def list_drafts(self, limit: int = 50) -> list[dict]: ...

    @abstractmethod
    async def get_draft(self, draft_id: str) -> dict: ...

    @abstractmethod
    async def create_draft(
        self,
        to: list[str],
        subject: str,
        body: str,
        cc: list[str] | None = None,
        bcc: list[str] | None = None,
        html: bool = False,
    ) -> dict: ...

    @abstractmethod
    async def update_draft(self, draft_id: str, data: dict) -> dict: ...

    @abstractmethod
    async def send_draft(self, draft_id: str) -> dict: ...

    @abstractmethod
    async def delete_draft(self, draft_id: str) -> None: ...

    # --- Threads ---

    @abstractmethod
    async def list_threads(self, limit: int = 50) -> list[dict]: ...

    @abstractmethod
    async def get_thread(self, thread_id: str) -> dict: ...

    # --- Attachments ---

    @abstractmethod
    async def list_attachments(self, message_id: str) -> list[dict]: ...

    @abstractmethod
    async def get_attachment(self, message_id: str, attachment_id: str) -> dict: ...

    # --- Search ---

    @abstractmethod
    async def search_messages(
        self, query: str, folder_id: str | None = None, limit: int = 50
    ) -> list[dict]: ...

    # --- Flags ---

    @abstractmethod
    async def mark_read(self, message_id: str) -> dict: ...

    @abstractmethod
    async def mark_unread(self, message_id: str) -> dict: ...

    @abstractmethod
    async def flag_message(self, message_id: str) -> dict: ...

    @abstractmethod
    async def unflag_message(self, message_id: str) -> dict: ...

    # --- Rules ---

    @abstractmethod
    async def list_rules(self) -> list[dict]: ...

    @abstractmethod
    async def get_rule(self, rule_id: str) -> dict: ...

    @abstractmethod
    async def create_rule(self, criteria: dict, action: dict, exceptions: dict | None = None) -> dict: ...

    @abstractmethod
    async def delete_rule(self, rule_id: str) -> None: ...

    # --- Settings ---

    @abstractmethod
    async def get_vacation_settings(self) -> dict: ...

    @abstractmethod
    async def update_vacation_settings(self, settings: dict) -> dict: ...

    @abstractmethod
    async def get_profile(self) -> dict: ...
