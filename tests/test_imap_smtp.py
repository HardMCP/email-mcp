"""Tests for IMAP/SMTP provider."""

import email
from email.mime.text import MIMEText

import pytest
from unittest.mock import MagicMock, patch, call

from hardmcp.config import ProviderConfig
from tests.conftest import (
    TEST_IMAP_HOST,
    TEST_IMAP_PASSWORD,
    TEST_IMAP_USER,
    TEST_SMTP_HOST,
)


class TestImapSmtpClient:
    """Verify ImapSmtpClient maps IMAP/SMTP interactions correctly."""

    @pytest.fixture
    def mock_imap(self):
        with patch("mcp_email.providers.imap_smtp.imaplib") as mock_lib:
            imap = MagicMock()
            mock_lib.IMAP4_SSL.return_value = imap
            imap.login.return_value = ("OK", [b"LOGIN completed"])
            yield imap

    @pytest.fixture
    def mock_smtp(self):
        with patch("mcp_email.providers.imap_smtp.smtplib") as mock_lib:
            smtp = MagicMock()
            mock_lib.SMTP_SSL.return_value.__enter__ = MagicMock(return_value=smtp)
            mock_lib.SMTP_SSL.return_value.__exit__ = MagicMock(return_value=False)
            yield smtp

    @pytest.fixture
    def client(self, mock_imap):
        from mcp_email.providers.imap_smtp import ImapSmtpClient

        config = ProviderConfig(
            provider_type="imap_smtp",
            base_url=TEST_IMAP_HOST,
            token=TEST_IMAP_PASSWORD,
            extra={
                "username": TEST_IMAP_USER,
                "imap_host": TEST_IMAP_HOST,
                "smtp_host": TEST_SMTP_HOST,
            },
        )
        return ImapSmtpClient(config)

    # ------------------------------------------------------------------
    # Helpers
    # ------------------------------------------------------------------

    @staticmethod
    def _make_raw_email(
        subject="Test Subject",
        from_addr="sender@example.com",
        to_addr="user@example.com",
        body="Hello, this is a test.",
        msg_id="<test@example.com>",
    ) -> bytes:
        msg = MIMEText(body)
        msg["Subject"] = subject
        msg["From"] = from_addr
        msg["To"] = to_addr
        msg["Date"] = "Mon, 01 Jan 2024 10:00:00 +0000"
        msg["Message-ID"] = msg_id
        return msg.as_bytes()

    # ------------------------------------------------------------------
    # Folders
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_list_folders(self, client, mock_imap):
        mock_imap.list.return_value = (
            "OK",
            [
                b'(\\HasNoChildren) "/" INBOX',
                b'(\\HasNoChildren) "/" Sent',
                b'(\\HasNoChildren) "/" Drafts',
            ],
        )
        result = await client.list_folders()
        assert len(result) == 3
        assert result[0]["name"] == "INBOX"
        assert result[1]["name"] == "Sent"

    @pytest.mark.asyncio
    async def test_get_folder(self, client, mock_imap):
        mock_imap.select.return_value = ("OK", [b"42"])
        result = await client.get_folder("INBOX")
        assert result["id"] == "INBOX"
        assert result["messages_total"] == 42

    @pytest.mark.asyncio
    async def test_create_folder(self, client, mock_imap):
        mock_imap.create.return_value = ("OK", [b"CREATE completed"])
        result = await client.create_folder("NewFolder")
        assert result["id"] == "NewFolder"
        assert result["name"] == "NewFolder"

    @pytest.mark.asyncio
    async def test_create_folder_with_parent(self, client, mock_imap):
        mock_imap.create.return_value = ("OK", [b"CREATE completed"])
        result = await client.create_folder("Sub", parent_id="Parent")
        assert result["id"] == "Parent/Sub"

    @pytest.mark.asyncio
    async def test_rename_folder(self, client, mock_imap):
        mock_imap.rename.return_value = ("OK", [b"RENAME completed"])
        result = await client.rename_folder("OldName", "NewName")
        assert result["name"] == "NewName"

    @pytest.mark.asyncio
    async def test_delete_folder(self, client, mock_imap):
        mock_imap.delete.return_value = ("OK", [b"DELETE completed"])
        await client.delete_folder("OldFolder")
        mock_imap.delete.assert_called_once()

    # ------------------------------------------------------------------
    # Messages
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_list_messages(self, client, mock_imap):
        mock_imap.select.return_value = ("OK", [b"5"])
        mock_imap.uid.return_value = ("OK", [b"1 2 3"])
        raw = self._make_raw_email()
        # uid fetch returns data in IMAP format: [(b"response", raw_bytes), b")"]
        mock_imap.uid.side_effect = [
            ("OK", [b"1 2 3"]),  # search
            ("OK", [(b"1 (RFC822 {100})", raw)]),  # fetch uid 3
            ("OK", [(b"2 (RFC822 {100})", raw)]),  # fetch uid 2
            ("OK", [(b"3 (RFC822 {100})", raw)]),  # fetch uid 1
        ]
        result = await client.list_messages("INBOX", limit=3)
        assert len(result) == 3
        assert result[0]["subject"] == "Test Subject"
        assert result[0]["from"] == "sender@example.com"

    @pytest.mark.asyncio
    async def test_get_message(self, client, mock_imap):
        raw = self._make_raw_email(subject="Important Email", body="Read this.")
        mock_imap.uid.return_value = ("OK", [(b"1 (RFC822 {200})", raw)])
        result = await client.get_message("1")
        assert result["id"] == "1"
        assert result["subject"] == "Important Email"
        assert "Read this." in result["body"]

    @pytest.mark.asyncio
    async def test_get_message_raw(self, client, mock_imap):
        raw = self._make_raw_email()
        mock_imap.uid.return_value = ("OK", [(b"1 (RFC822 {200})", raw)])
        result = await client.get_message_raw("1")
        assert "sender@example.com" in result
        assert "Test Subject" in result

    @pytest.mark.asyncio
    async def test_get_message_headers(self, client, mock_imap):
        raw = self._make_raw_email()
        mock_imap.uid.return_value = ("OK", [(b"1 (BODY[HEADER] {200})", raw)])
        result = await client.get_message_headers("1")
        assert "Subject" in result
        assert result["Subject"] == "Test Subject"
        assert "From" in result

    # ------------------------------------------------------------------
    # Send message
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_send_message(self, client, mock_imap, mock_smtp):
        result = await client.send_message(
            to=["recipient@example.com"],
            subject="Hello",
            body="Test body",
        )
        assert result["to"] == "recipient@example.com"
        assert result["subject"] == "Hello"
        assert "message_id" in result
        mock_smtp.login.assert_called_once()
        mock_smtp.send_message.assert_called_once()

    @pytest.mark.asyncio
    async def test_send_message_html(self, client, mock_imap, mock_smtp):
        result = await client.send_message(
            to=["recipient@example.com"],
            subject="HTML Email",
            body="<h1>Hello</h1>",
            html=True,
        )
        assert result["subject"] == "HTML Email"

    # ------------------------------------------------------------------
    # Search
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_search_messages_freetext(self, client, mock_imap):
        mock_imap.select.return_value = ("OK", [b"10"])
        raw = self._make_raw_email(subject="Invoice from Acme")
        mock_imap.uid.side_effect = [
            ("OK", [b"5 8"]),  # search
            ("OK", [(b"8 (BODY[HEADER] {200})", raw)]),
            ("OK", [(b"5 (BODY[HEADER] {200})", raw)]),
        ]
        result = await client.search_messages("invoice")
        assert len(result) == 2
        assert result[0]["subject"] == "Invoice from Acme"

    @pytest.mark.asyncio
    async def test_search_messages_imap_criteria(self, client, mock_imap):
        mock_imap.select.return_value = ("OK", [b"10"])
        raw = self._make_raw_email(subject="Flagged mail")
        mock_imap.uid.side_effect = [
            ("OK", [b"3"]),  # search
            ("OK", [(b"3 (BODY[HEADER] {200})", raw)]),
        ]
        result = await client.search_messages("FLAGGED", folder_id="INBOX")
        assert len(result) == 1

    @pytest.mark.asyncio
    async def test_search_messages_empty(self, client, mock_imap):
        mock_imap.select.return_value = ("OK", [b"0"])
        mock_imap.uid.return_value = ("OK", [b""])
        result = await client.search_messages("nonexistent")
        assert len(result) == 0

    # ------------------------------------------------------------------
    # Flags
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_mark_read(self, client, mock_imap):
        mock_imap.uid.return_value = ("OK", [b"1"])
        result = await client.mark_read("1")
        assert result["id"] == "1"
        assert "\\Seen" in result["flags"]

    @pytest.mark.asyncio
    async def test_mark_unread(self, client, mock_imap):
        mock_imap.uid.return_value = ("OK", [b"1"])
        result = await client.mark_unread("1")
        assert result["id"] == "1"
        assert "\\Seen" in result["flags_removed"]

    @pytest.mark.asyncio
    async def test_flag_message(self, client, mock_imap):
        mock_imap.uid.return_value = ("OK", [b"1"])
        result = await client.flag_message("1")
        assert result["id"] == "1"
        assert "\\Flagged" in result["flags"]

    @pytest.mark.asyncio
    async def test_unflag_message(self, client, mock_imap):
        mock_imap.uid.return_value = ("OK", [b"1"])
        result = await client.unflag_message("1")
        assert result["id"] == "1"
        assert "\\Flagged" in result["flags_removed"]

    # ------------------------------------------------------------------
    # Move / Trash / Delete
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_move_message(self, client, mock_imap):
        mock_imap.uid.return_value = ("OK", [b"1"])
        mock_imap.expunge.return_value = ("OK", [])
        result = await client.move_message("1", "Archive")
        assert result["id"] == "1"
        assert result["folder_id"] == "Archive"

    @pytest.mark.asyncio
    async def test_trash_message(self, client, mock_imap):
        mock_imap.uid.return_value = ("OK", [b"1"])
        mock_imap.expunge.return_value = ("OK", [])
        result = await client.trash_message("1")
        assert result["id"] == "1"
        assert result["folder_id"] == "Trash"

    @pytest.mark.asyncio
    async def test_delete_message(self, client, mock_imap):
        mock_imap.uid.return_value = ("OK", [b"1"])
        mock_imap.expunge.return_value = ("OK", [])
        await client.delete_message("1")
        # Verify store +FLAGS \\Deleted was called
        mock_imap.uid.assert_called()
        mock_imap.expunge.assert_called_once()

    # ------------------------------------------------------------------
    # Drafts
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_list_drafts(self, client, mock_imap):
        mock_imap.select.return_value = ("OK", [b"2"])
        raw = self._make_raw_email(subject="My Draft")
        mock_imap.uid.side_effect = [
            ("OK", [b"10 11"]),  # search
            ("OK", [(b"11 (BODY[HEADER] {200})", raw)]),
            ("OK", [(b"10 (BODY[HEADER] {200})", raw)]),
        ]
        result = await client.list_drafts()
        assert len(result) == 2
        assert result[0]["subject"] == "My Draft"

    @pytest.mark.asyncio
    async def test_create_draft(self, client, mock_imap):
        mock_imap.append.return_value = ("OK", [b"APPEND completed"])
        result = await client.create_draft(
            to=["recipient@example.com"],
            subject="Draft Subject",
            body="Draft body",
        )
        assert result["subject"] == "Draft Subject"
        assert result["to"] == "recipient@example.com"
        mock_imap.append.assert_called_once()

    @pytest.mark.asyncio
    async def test_get_draft(self, client, mock_imap):
        raw = self._make_raw_email(subject="Saved Draft", body="Draft content")
        mock_imap.select.return_value = ("OK", [b"1"])
        mock_imap.uid.return_value = ("OK", [(b"10 (RFC822 {200})", raw)])
        result = await client.get_draft("10")
        assert result["id"] == "10"
        assert result["subject"] == "Saved Draft"

    # ------------------------------------------------------------------
    # Threads (not supported)
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_list_threads_raises(self, client):
        with pytest.raises(NotImplementedError, match="not supported by IMAP"):
            await client.list_threads()

    @pytest.mark.asyncio
    async def test_get_thread_raises(self, client):
        with pytest.raises(NotImplementedError, match="not supported by IMAP"):
            await client.get_thread("thread001")

    # ------------------------------------------------------------------
    # Filters (not supported)
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_list_rules_raises(self, client):
        with pytest.raises(NotImplementedError, match="not supported by IMAP"):
            await client.list_rules()

    @pytest.mark.asyncio
    async def test_get_rule_raises(self, client):
        with pytest.raises(NotImplementedError, match="not supported by IMAP"):
            await client.get_rule("1")

    # ------------------------------------------------------------------
    # Vacation settings (not supported)
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_get_vacation_settings_raises(self, client):
        with pytest.raises(NotImplementedError, match="not supported by IMAP"):
            await client.get_vacation_settings()

    # ------------------------------------------------------------------
    # Profile
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_get_profile(self, client):
        result = await client.get_profile()
        assert result["username"] == TEST_IMAP_USER
        assert result["imap_host"] == TEST_IMAP_HOST
        assert result["smtp_host"] == TEST_SMTP_HOST

    # ------------------------------------------------------------------
    # Close
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_close(self, client, mock_imap):
        # Force connection
        client._get_imap()
        await client.close()
        assert client._imap is None
