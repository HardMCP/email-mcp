"""Tests for Outlook COM provider."""

import pytest
from unittest.mock import MagicMock, patch

from hardmcp.config import ProviderConfig


def _make_mail_item(
    entry_id="entry001",
    subject="Test Subject",
    sender="sender@example.com",
    body="Hello world",
    html_body="<p>Hello world</p>",
    unread=True,
    flag_status=0,
    conversation_id="conv001",
    conversation_topic="Test Subject",
    recipients_list=None,
    attachment_count=0,
):
    """Create a mock Outlook MailItem.

    All numeric COM properties are set to concrete integers so that
    comparisons like ``Attachments.Count > 0`` work correctly.
    """
    item = MagicMock()
    item.EntryID = entry_id
    item.Subject = subject
    item.SenderEmailAddress = sender
    item.Body = body
    item.HTMLBody = html_body
    item.UnRead = unread
    item.FlagStatus = flag_status
    item.Class = 43  # olMail
    item.ConversationID = conversation_id
    item.ConversationTopic = conversation_topic
    item.ReceivedTime = "2024-01-01 10:00:00"

    # Recipients -- use side_effect so a fresh iterator is created each call
    if recipients_list is None:
        recipient = MagicMock()
        recipient.Address = "recipient@example.com"
        recipients_list = [recipient]

    recipients = MagicMock()
    recipients.__iter__ = MagicMock(side_effect=lambda: iter(recipients_list))
    recipients.Count = len(recipients_list)
    item.Recipients = recipients

    # Attachments -- Count must be a real int for ``> 0`` comparisons
    attachments = MagicMock()
    attachments.Count = attachment_count
    item.Attachments = attachments

    return item


def _make_folder(name="INBOX", entry_id="folder001", unread=5, total=100, subfolders=None):
    """Create a mock Outlook Folder.

    ``Folders`` is set up as a MagicMock that is iterable (via __iter__),
    matching how ``_collect_folders`` iterates ``parent.Folders``.
    """
    folder = MagicMock()
    folder.Name = name
    folder.EntryID = entry_id
    folder.UnReadItemCount = unread

    items = MagicMock()
    items.Count = total
    folder.Items = items

    # Sub-folders -- iterable mock, empty by default
    subfolder_list = subfolders or []
    folders_mock = MagicMock()
    folders_mock.__iter__ = MagicMock(side_effect=lambda: iter(subfolder_list))
    folder.Folders = folders_mock

    return folder


class TestOutlookComClient:
    """Verify OutlookComClient maps Outlook COM interactions correctly."""

    @pytest.fixture
    def mock_outlook(self):
        """Mock win32com.client so that ``import win32com.client`` works.

        Uses ``patch.dict`` on ``sys.modules`` so the mock is scoped to the
        test and cleaned up automatically.  The parent mock's ``.client``
        attribute IS the child module mock, matching real package semantics.
        """
        mock_win32 = MagicMock()
        outlook_app = MagicMock()
        mock_win32.client.Dispatch.return_value = outlook_app
        ns = MagicMock()
        outlook_app.GetNamespace.return_value = ns

        mock_pythoncom = MagicMock()
        # gencache.EnsureDispatch must return the same outlook_app as Dispatch
        mock_win32.client.gencache = MagicMock()
        mock_win32.client.gencache.EnsureDispatch.return_value = outlook_app
        with patch.dict(
            "sys.modules",
            {
                "win32com": mock_win32,
                "win32com.client": mock_win32.client,
                "win32com.client.gencache": mock_win32.client.gencache,
                "pythoncom": mock_pythoncom,
            },
        ):
            yield outlook_app, ns

    @pytest.fixture
    def client(self, mock_outlook):
        from mcp_email.providers.outlook_com import OutlookComClient

        config = ProviderConfig(provider_type="outlook_com", token="")
        return OutlookComClient(config)

    @pytest.fixture
    def ns(self, mock_outlook):
        """Return the MAPI namespace mock."""
        return mock_outlook[1]

    @pytest.fixture
    def outlook_app(self, mock_outlook):
        """Return the Outlook application mock."""
        return mock_outlook[0]

    # ------------------------------------------------------------------
    # Folders
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_list_folders(self, client, ns):
        inbox_folder = _make_folder("Inbox", "fld_inbox")
        sent_folder = _make_folder("Sent Items", "fld_sent", unread=0, total=50)

        root = MagicMock()
        root_folders = [inbox_folder, sent_folder]
        root.Folders = MagicMock()
        root.Folders.__iter__ = MagicMock(side_effect=lambda: iter(root_folders))

        ns.GetDefaultFolder.return_value.Parent = root

        result = await client.list_folders()
        assert len(result) == 2
        assert result[0]["name"] == "Inbox"
        assert result[1]["name"] == "Sent Items"

    @pytest.mark.asyncio
    async def test_get_folder(self, client, ns):
        folder = _make_folder("INBOX", "fld_inbox", unread=3, total=42)
        ns.GetDefaultFolder.return_value = folder
        result = await client.get_folder("INBOX")
        assert result["name"] == "INBOX"
        assert result["unread_count"] == 3
        assert result["total_count"] == 42

    @pytest.mark.asyncio
    async def test_create_folder(self, client, ns):
        new_folder = _make_folder("NewFolder", "fld_new", unread=0, total=0)
        root = MagicMock()
        root.Folders.Add.return_value = new_folder
        ns.GetDefaultFolder.return_value.Parent = root

        result = await client.create_folder("NewFolder")
        assert result["name"] == "NewFolder"

    @pytest.mark.asyncio
    async def test_rename_folder(self, client, ns):
        folder = _make_folder("OldName", "fld_old")
        ns.GetDefaultFolder.return_value = folder
        result = await client.rename_folder("INBOX", "NewName")
        assert folder.Name == "NewName"

    @pytest.mark.asyncio
    async def test_delete_folder(self, client, ns):
        folder = _make_folder("ToDelete", "fld_del")
        ns.GetDefaultFolder.return_value = folder
        await client.delete_folder("INBOX")
        folder.Delete.assert_called_once()

    # ------------------------------------------------------------------
    # Messages
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_list_messages(self, client, ns):
        item = _make_mail_item()
        folder = _make_folder()
        items_mock = MagicMock()
        items_mock.Count = 1
        items_mock.Item.return_value = item
        folder.Items = items_mock
        ns.GetDefaultFolder.return_value = folder

        result = await client.list_messages("INBOX", limit=10)
        assert len(result) == 1
        assert result[0]["subject"] == "Test Subject"
        assert result[0]["is_read"] is False  # UnRead=True => is_read=False

    @pytest.mark.asyncio
    async def test_get_message(self, client, ns):
        item = _make_mail_item(subject="Important Email")
        ns.GetItemFromID.return_value = item
        result = await client.get_message("entry001")
        assert result["subject"] == "Important Email"
        assert result["id"] == "entry001"

    @pytest.mark.asyncio
    async def test_send_message(self, client, outlook_app):
        mail = MagicMock()
        outlook_app.CreateItem.return_value = mail
        result = await client.send_message(
            to=["recipient@example.com"],
            subject="Hello",
            body="Test body",
        )
        assert result["subject"] == "Hello"
        assert result["status"] == "sent"
        mail.Send.assert_called_once()

    @pytest.mark.asyncio
    async def test_send_message_html(self, client, outlook_app):
        mail = MagicMock()
        outlook_app.CreateItem.return_value = mail
        result = await client.send_message(
            to=["recipient@example.com"],
            subject="HTML Email",
            body="<h1>Hello</h1>",
            html=True,
        )
        assert result["subject"] == "HTML Email"
        assert mail.HTMLBody == "<h1>Hello</h1>"

    @pytest.mark.asyncio
    async def test_reply_message(self, client, ns):
        item = _make_mail_item()
        reply = MagicMock()
        reply.Body = "Original body"
        item.Reply.return_value = reply
        ns.GetItemFromID.return_value = item

        result = await client.reply_message("entry001", "My reply")
        assert result["status"] == "sent"
        reply.Send.assert_called_once()

    @pytest.mark.asyncio
    async def test_forward_message(self, client, ns):
        item = _make_mail_item()
        fwd = MagicMock()
        fwd.Body = "Original body"
        item.Forward.return_value = fwd
        ns.GetItemFromID.return_value = item

        result = await client.forward_message("entry001", to=["other@example.com"])
        assert result["status"] == "sent"
        fwd.Send.assert_called_once()

    # ------------------------------------------------------------------
    # Move / Trash / Delete
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_move_message(self, client, ns):
        item = _make_mail_item(entry_id="entry001")
        moved_item = _make_mail_item(entry_id="entry001_moved")
        item.Move.return_value = moved_item
        target_folder = _make_folder("Archive")
        ns.GetItemFromID.return_value = item
        ns.GetDefaultFolder.return_value = target_folder

        result = await client.move_message("entry001", "INBOX")
        assert result["id"] == "entry001_moved"

    @pytest.mark.asyncio
    async def test_trash_message(self, client, ns):
        item = _make_mail_item(entry_id="entry001")
        ns.GetItemFromID.return_value = item
        result = await client.trash_message("entry001")
        assert result["status"] == "trashed"
        item.Delete.assert_called_once()

    @pytest.mark.asyncio
    async def test_delete_message(self, client, ns):
        item = _make_mail_item()
        ns.GetItemFromID.return_value = item
        await client.delete_message("entry001")
        item.Delete.assert_called_once()

    # ------------------------------------------------------------------
    # Search
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_search_messages(self, client, ns):
        item = _make_mail_item(subject="Invoice from Acme")
        folder = _make_folder()
        filtered = MagicMock()
        filtered.Count = 1
        filtered.Item.return_value = item
        folder.Items.Restrict.return_value = filtered
        ns.GetDefaultFolder.return_value = folder

        result = await client.search_messages("Invoice")
        assert len(result) == 1
        assert result[0]["subject"] == "Invoice from Acme"

    @pytest.mark.asyncio
    async def test_search_messages_empty(self, client, ns):
        folder = _make_folder()
        filtered = MagicMock()
        filtered.Count = 0
        folder.Items.Restrict.return_value = filtered
        ns.GetDefaultFolder.return_value = folder

        result = await client.search_messages("nonexistent")
        assert len(result) == 0

    # ------------------------------------------------------------------
    # Flags
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_mark_read(self, client, ns):
        item = _make_mail_item(unread=True)
        ns.GetItemFromID.return_value = item
        result = await client.mark_read("entry001")
        assert item.UnRead is False
        item.Save.assert_called_once()

    @pytest.mark.asyncio
    async def test_mark_unread(self, client, ns):
        item = _make_mail_item(unread=False)
        ns.GetItemFromID.return_value = item
        result = await client.mark_unread("entry001")
        assert item.UnRead is True
        item.Save.assert_called_once()

    @pytest.mark.asyncio
    async def test_flag_message(self, client, ns):
        from mcp_email.providers.outlook_com import OL_FLAG_MARKED

        item = _make_mail_item(flag_status=0)
        ns.GetItemFromID.return_value = item
        result = await client.flag_message("entry001")
        assert item.FlagStatus == OL_FLAG_MARKED
        item.Save.assert_called_once()

    @pytest.mark.asyncio
    async def test_unflag_message(self, client, ns):
        from mcp_email.providers.outlook_com import OL_NO_FLAG

        item = _make_mail_item(flag_status=2)
        ns.GetItemFromID.return_value = item
        result = await client.unflag_message("entry001")
        assert item.FlagStatus == OL_NO_FLAG
        item.Save.assert_called_once()

    # ------------------------------------------------------------------
    # Drafts
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_list_drafts(self, client, ns):
        item = _make_mail_item(subject="My Draft")
        drafts_folder = _make_folder("Drafts")
        items_mock = MagicMock()
        items_mock.Count = 1
        items_mock.Item.return_value = item
        drafts_folder.Items = items_mock
        ns.GetDefaultFolder.return_value = drafts_folder

        result = await client.list_drafts()
        assert len(result) == 1
        assert result[0]["subject"] == "My Draft"

    @pytest.mark.asyncio
    async def test_create_draft(self, client, outlook_app):
        mail = MagicMock()
        mail.EntryID = "draft_entry001"
        mail.Subject = "New Draft"
        mail.Body = "Draft content"
        mail.HTMLBody = ""
        # Recipients -- provider sets mail.To but _draft_to_dict reads mail.Recipients
        recipients = MagicMock()
        recipients.__iter__ = MagicMock(side_effect=lambda: iter([]))
        recipients.Count = 0
        mail.Recipients = recipients
        # Attachments -- Count must be a real int
        attachments = MagicMock()
        attachments.Count = 0
        mail.Attachments = attachments
        outlook_app.CreateItem.return_value = mail

        result = await client.create_draft(
            to=["recipient@example.com"],
            subject="New Draft",
            body="Draft content",
        )
        mail.Save.assert_called_once()
        assert result["subject"] == "New Draft"

    @pytest.mark.asyncio
    async def test_send_draft(self, client, ns):
        item = _make_mail_item(subject="Draft to Send")
        item.Body = "Draft body"
        item.HTMLBody = ""
        ns.GetItemFromID.return_value = item
        result = await client.send_draft("draft_entry001")
        assert result["status"] == "sent"
        item.Send.assert_called_once()

    @pytest.mark.asyncio
    async def test_delete_draft(self, client, ns):
        item = _make_mail_item()
        ns.GetItemFromID.return_value = item
        await client.delete_draft("draft_entry001")
        item.Delete.assert_called_once()

    # ------------------------------------------------------------------
    # Profile
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_get_profile(self, client, ns):
        account = MagicMock()
        account.DisplayName = "Test User"
        account.SmtpAddress = "test@example.com"
        account.AccountType = "0"
        account.UserName = "testuser"
        accounts = MagicMock()
        accounts.Count = 1
        accounts.Item.return_value = account
        ns.Accounts = accounts

        result = await client.get_profile()
        assert result["display_name"] == "Test User"
        assert result["email"] == "test@example.com"

    # ------------------------------------------------------------------
    # Vacation settings (not supported via COM)
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_get_vacation_settings_raises(self, client):
        with pytest.raises(NotImplementedError, match="not accessible via Outlook COM"):
            await client.get_vacation_settings()

    @pytest.mark.asyncio
    async def test_update_vacation_settings_raises(self, client):
        with pytest.raises(NotImplementedError, match="not accessible via Outlook COM"):
            await client.update_vacation_settings({"enable_auto_reply": True})

    # ------------------------------------------------------------------
    # Close (no-op for COM)
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_close(self, client):
        await client.close()  # Should not raise
