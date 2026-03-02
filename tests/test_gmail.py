"""Tests for Gmail provider."""

import pytest
from unittest.mock import MagicMock, patch

from hardmcp.config import ProviderConfig
from tests.conftest import (
    SAMPLE_DRAFTS,
    SAMPLE_FOLDERS,
    SAMPLE_MESSAGES,
    SAMPLE_THREADS,
    TEST_TOKEN,
)


class TestGmailClient:
    """Verify GmailClient maps Gmail API responses correctly."""

    @pytest.fixture
    def mock_service(self):
        with patch("googleapiclient.discovery.build") as mock_build:
            service = MagicMock()
            mock_build.return_value = service
            yield service

    @pytest.fixture
    def client(self, mock_service):
        from mcp_email.providers.gmail import GmailClient

        config = ProviderConfig(provider_type="gmail", token=TEST_TOKEN)
        with patch("google.oauth2.credentials.Credentials"):
            return GmailClient(config)

    # ------------------------------------------------------------------
    # Folders / Labels
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_list_folders(self, client, mock_service):
        mock_service.users.return_value.labels.return_value.list.return_value.execute.return_value = {
            "labels": SAMPLE_FOLDERS
        }
        result = await client.list_folders()
        assert len(result) == 3
        assert result[0]["id"] == "INBOX"
        assert result[0]["name"] == "INBOX"
        assert result[2]["name"] == "Work"

    @pytest.mark.asyncio
    async def test_get_folder(self, client, mock_service):
        mock_service.users.return_value.labels.return_value.get.return_value.execute.return_value = SAMPLE_FOLDERS[0]
        result = await client.get_folder("INBOX")
        assert result["id"] == "INBOX"
        assert result["messages_total"] == 100
        assert result["messages_unread"] == 5

    @pytest.mark.asyncio
    async def test_create_folder(self, client, mock_service):
        created_label = {"id": "Label_2", "name": "NewFolder", "type": "user"}
        mock_service.users.return_value.labels.return_value.create.return_value.execute.return_value = created_label
        result = await client.create_folder("NewFolder")
        assert result["id"] == "Label_2"
        assert result["name"] == "NewFolder"

    @pytest.mark.asyncio
    async def test_rename_folder(self, client, mock_service):
        renamed_label = {"id": "Label_1", "name": "Personal", "type": "user"}
        mock_service.users.return_value.labels.return_value.patch.return_value.execute.return_value = renamed_label
        result = await client.rename_folder("Label_1", "Personal")
        assert result["name"] == "Personal"

    @pytest.mark.asyncio
    async def test_delete_folder(self, client, mock_service):
        mock_service.users.return_value.labels.return_value.delete.return_value.execute.return_value = None
        await client.delete_folder("Label_1")
        mock_service.users.return_value.labels.return_value.delete.assert_called_once()

    # ------------------------------------------------------------------
    # Messages
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_list_messages(self, client, mock_service):
        mock_service.users.return_value.messages.return_value.list.return_value.execute.return_value = {
            "messages": [{"id": "msg001"}, {"id": "msg002"}]
        }
        # Each stub triggers a .get() call for metadata
        mock_service.users.return_value.messages.return_value.get.return_value.execute.side_effect = [
            SAMPLE_MESSAGES[0],
            SAMPLE_MESSAGES[1],
        ]
        result = await client.list_messages("INBOX", limit=50)
        assert len(result) == 2
        assert result[0]["id"] == "msg001"
        assert result[0]["subject"] == "Test Subject"

    @pytest.mark.asyncio
    async def test_get_message(self, client, mock_service):
        mock_service.users.return_value.messages.return_value.get.return_value.execute.return_value = SAMPLE_MESSAGES[0]
        result = await client.get_message("msg001")
        assert result["id"] == "msg001"
        assert result["subject"] == "Test Subject"
        assert result["from"] == "sender@example.com"
        assert "test message" in result["body"]

    @pytest.mark.asyncio
    async def test_get_message_raw(self, client, mock_service):
        import base64

        raw_email = "From: sender@example.com\r\nTo: recipient@example.com\r\nSubject: Test\r\n\r\nBody"
        encoded = base64.urlsafe_b64encode(raw_email.encode()).decode()
        mock_service.users.return_value.messages.return_value.get.return_value.execute.return_value = {
            "raw": encoded
        }
        result = await client.get_message_raw("msg001")
        assert "sender@example.com" in result
        assert "Body" in result

    @pytest.mark.asyncio
    async def test_get_message_headers(self, client, mock_service):
        mock_service.users.return_value.messages.return_value.get.return_value.execute.return_value = {
            "payload": {
                "headers": [
                    {"name": "Subject", "value": "Test Subject"},
                    {"name": "From", "value": "sender@example.com"},
                    {"name": "X-Custom", "value": "custom-value"},
                ],
            },
        }
        result = await client.get_message_headers("msg001")
        assert result["Subject"] == "Test Subject"
        assert result["From"] == "sender@example.com"
        assert result["X-Custom"] == "custom-value"

    @pytest.mark.asyncio
    async def test_send_message(self, client, mock_service):
        mock_service.users.return_value.messages.return_value.send.return_value.execute.return_value = {
            "id": "sent001",
            "threadId": "thread_new",
            "labelIds": ["SENT"],
        }
        result = await client.send_message(
            to=["recipient@example.com"],
            subject="Hello",
            body="Test body",
        )
        assert result["id"] == "sent001"
        assert result["thread_id"] == "thread_new"
        mock_service.users.return_value.messages.return_value.send.assert_called_once()

    @pytest.mark.asyncio
    async def test_send_message_with_cc_bcc(self, client, mock_service):
        mock_service.users.return_value.messages.return_value.send.return_value.execute.return_value = {
            "id": "sent002",
            "threadId": "thread_new2",
            "labelIds": ["SENT"],
        }
        result = await client.send_message(
            to=["to@example.com"],
            subject="With CC",
            body="Body text",
            cc=["cc@example.com"],
            bcc=["bcc@example.com"],
        )
        assert result["id"] == "sent002"

    # ------------------------------------------------------------------
    # Search
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_search_messages(self, client, mock_service):
        mock_service.users.return_value.messages.return_value.list.return_value.execute.return_value = {
            "messages": [{"id": "msg001"}]
        }
        mock_service.users.return_value.messages.return_value.get.return_value.execute.return_value = SAMPLE_MESSAGES[0]
        result = await client.search_messages("test query")
        assert len(result) == 1
        assert result[0]["id"] == "msg001"
        assert result[0]["subject"] == "Test Subject"

    @pytest.mark.asyncio
    async def test_search_messages_with_folder(self, client, mock_service):
        mock_service.users.return_value.messages.return_value.list.return_value.execute.return_value = {
            "messages": [{"id": "msg002"}]
        }
        mock_service.users.return_value.messages.return_value.get.return_value.execute.return_value = SAMPLE_MESSAGES[1]
        result = await client.search_messages("reply", folder_id="INBOX", limit=10)
        assert len(result) == 1

    @pytest.mark.asyncio
    async def test_search_messages_empty(self, client, mock_service):
        mock_service.users.return_value.messages.return_value.list.return_value.execute.return_value = {
            "messages": []
        }
        result = await client.search_messages("nonexistent query")
        assert len(result) == 0

    # ------------------------------------------------------------------
    # Flags
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_mark_read(self, client, mock_service):
        mock_service.users.return_value.messages.return_value.modify.return_value.execute.return_value = {
            "id": "msg001",
            "labelIds": ["INBOX"],
        }
        result = await client.mark_read("msg001")
        assert result["id"] == "msg001"
        assert "UNREAD" not in result["label_ids"]

    @pytest.mark.asyncio
    async def test_mark_unread(self, client, mock_service):
        mock_service.users.return_value.messages.return_value.modify.return_value.execute.return_value = {
            "id": "msg001",
            "labelIds": ["INBOX", "UNREAD"],
        }
        result = await client.mark_unread("msg001")
        assert result["id"] == "msg001"
        assert "UNREAD" in result["label_ids"]

    @pytest.mark.asyncio
    async def test_flag_message(self, client, mock_service):
        mock_service.users.return_value.messages.return_value.modify.return_value.execute.return_value = {
            "id": "msg001",
            "labelIds": ["INBOX", "STARRED"],
        }
        result = await client.flag_message("msg001")
        assert "STARRED" in result["label_ids"]

    @pytest.mark.asyncio
    async def test_unflag_message(self, client, mock_service):
        mock_service.users.return_value.messages.return_value.modify.return_value.execute.return_value = {
            "id": "msg001",
            "labelIds": ["INBOX"],
        }
        result = await client.unflag_message("msg001")
        assert "STARRED" not in result["label_ids"]

    # ------------------------------------------------------------------
    # Drafts
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_list_drafts(self, client, mock_service):
        mock_service.users.return_value.drafts.return_value.list.return_value.execute.return_value = {
            "drafts": [{"id": "draft001"}, {"id": "draft002"}]
        }
        mock_service.users.return_value.drafts.return_value.get.return_value.execute.side_effect = [
            SAMPLE_DRAFTS[0],
            SAMPLE_DRAFTS[1],
        ]
        result = await client.list_drafts()
        assert len(result) == 2
        assert result[0]["id"] == "draft001"
        assert result[0]["subject"] == "Draft Subject"

    @pytest.mark.asyncio
    async def test_get_draft(self, client, mock_service):
        mock_service.users.return_value.drafts.return_value.get.return_value.execute.return_value = SAMPLE_DRAFTS[0]
        result = await client.get_draft("draft001")
        assert result["id"] == "draft001"
        assert "message" in result

    @pytest.mark.asyncio
    async def test_create_draft(self, client, mock_service):
        mock_service.users.return_value.drafts.return_value.create.return_value.execute.return_value = {
            "id": "draft003",
            "message": {"id": "msg_draft003"},
        }
        result = await client.create_draft(
            to=["recipient@example.com"],
            subject="New Draft",
            body="Draft body",
        )
        assert result["id"] == "draft003"
        assert result["message_id"] == "msg_draft003"

    @pytest.mark.asyncio
    async def test_send_draft(self, client, mock_service):
        mock_service.users.return_value.drafts.return_value.send.return_value.execute.return_value = {
            "id": "sent_draft001",
            "threadId": "thread002",
            "labelIds": ["SENT"],
        }
        result = await client.send_draft("draft001")
        assert result["id"] == "sent_draft001"
        assert result["thread_id"] == "thread002"

    @pytest.mark.asyncio
    async def test_delete_draft(self, client, mock_service):
        mock_service.users.return_value.drafts.return_value.delete.return_value.execute.return_value = None
        await client.delete_draft("draft001")
        mock_service.users.return_value.drafts.return_value.delete.assert_called_once()

    # ------------------------------------------------------------------
    # Threads
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_list_threads(self, client, mock_service):
        mock_service.users.return_value.threads.return_value.list.return_value.execute.return_value = {
            "threads": SAMPLE_THREADS
        }
        result = await client.list_threads()
        assert len(result) == 2
        assert result[0]["id"] == "thread001"
        assert result[0]["snippet"] == "Hello, this is a test message..."

    @pytest.mark.asyncio
    async def test_get_thread(self, client, mock_service):
        mock_service.users.return_value.threads.return_value.get.return_value.execute.return_value = {
            "id": "thread001",
            "historyId": "12345",
            "messages": SAMPLE_MESSAGES,
        }
        result = await client.get_thread("thread001")
        assert result["id"] == "thread001"
        assert len(result["messages"]) == 2

    # ------------------------------------------------------------------
    # Move / Trash
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_move_message(self, client, mock_service):
        mock_service.users.return_value.messages.return_value.get.return_value.execute.return_value = {
            "labelIds": ["INBOX", "UNREAD"],
        }
        mock_service.users.return_value.messages.return_value.modify.return_value.execute.return_value = {
            "id": "msg001",
            "labelIds": ["Label_1"],
        }
        result = await client.move_message("msg001", "Label_1")
        assert result["id"] == "msg001"
        assert "Label_1" in result["label_ids"]

    @pytest.mark.asyncio
    async def test_trash_message(self, client, mock_service):
        mock_service.users.return_value.messages.return_value.trash.return_value.execute.return_value = {
            "id": "msg001",
            "labelIds": ["TRASH"],
        }
        result = await client.trash_message("msg001")
        assert result["id"] == "msg001"

    @pytest.mark.asyncio
    async def test_untrash_message(self, client, mock_service):
        mock_service.users.return_value.messages.return_value.untrash.return_value.execute.return_value = {
            "id": "msg001",
            "labelIds": ["INBOX"],
        }
        result = await client.untrash_message("msg001")
        assert result["id"] == "msg001"
        assert "INBOX" in result["label_ids"]

    @pytest.mark.asyncio
    async def test_delete_message(self, client, mock_service):
        mock_service.users.return_value.messages.return_value.delete.return_value.execute.return_value = None
        await client.delete_message("msg001")
        mock_service.users.return_value.messages.return_value.delete.assert_called_once()

    # ------------------------------------------------------------------
    # Rules
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_list_rules(self, client, mock_service):
        mock_service.users.return_value.settings.return_value.filters.return_value.list.return_value.execute.return_value = {
            "filter": [
                {"id": "f1", "criteria": {"from": "test@example.com"}, "action": {"addLabelIds": ["Label_1"]}},
            ]
        }
        result = await client.list_rules()
        assert len(result) == 1
        assert result[0]["id"] == "f1"

    @pytest.mark.asyncio
    async def test_get_rule(self, client, mock_service):
        mock_service.users.return_value.settings.return_value.filters.return_value.get.return_value.execute.return_value = {
            "id": "f1",
            "criteria": {"from": "test@example.com"},
            "action": {"addLabelIds": ["Label_1"]},
        }
        result = await client.get_rule("f1")
        assert result["id"] == "f1"
        assert result["criteria"]["from"] == "test@example.com"
        assert result["action"]["addLabelIds"] == ["Label_1"]

    @pytest.mark.asyncio
    async def test_create_rule(self, client, mock_service):
        mock_service.users.return_value.settings.return_value.filters.return_value.create.return_value.execute.return_value = {
            "id": "f2",
            "criteria": {"from": "news@example.com"},
            "action": {"addLabelIds": ["Label_1"]},
        }
        result = await client.create_rule(
            criteria={"from": "news@example.com"},
            action={"addLabelIds": ["Label_1"]},
        )
        assert result["id"] == "f2"

    # ------------------------------------------------------------------
    # Settings / Profile
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_get_vacation_settings(self, client, mock_service):
        mock_service.users.return_value.settings.return_value.getVacation.return_value.execute.return_value = {
            "enableAutoReply": True,
            "responseSubject": "Out of office",
            "responseBodyPlainText": "I am away.",
        }
        result = await client.get_vacation_settings()
        assert result["enable_auto_reply"] is True
        assert result["response_subject"] == "Out of office"

    @pytest.mark.asyncio
    async def test_get_profile(self, client, mock_service):
        mock_service.users.return_value.getProfile.return_value.execute.return_value = {
            "emailAddress": "testuser@gmail.com",
            "messagesTotal": 1000,
            "threadsTotal": 500,
            "historyId": "99999",
        }
        result = await client.get_profile()
        assert result["email_address"] == "testuser@gmail.com"
        assert result["messages_total"] == 1000

    # ------------------------------------------------------------------
    # Attachments
    # ------------------------------------------------------------------

    @pytest.mark.asyncio
    async def test_list_attachments(self, client, mock_service):
        mock_service.users.return_value.messages.return_value.get.return_value.execute.return_value = {
            "payload": {
                "parts": [
                    {
                        "filename": "report.pdf",
                        "mimeType": "application/pdf",
                        "body": {"attachmentId": "att001", "size": 5000},
                    },
                    {
                        "filename": "",
                        "mimeType": "text/plain",
                        "body": {"data": "dGV4dA=="},
                    },
                ],
            },
        }
        result = await client.list_attachments("msg001")
        assert len(result) == 1
        assert result[0]["filename"] == "report.pdf"
        assert result[0]["id"] == "att001"

    @pytest.mark.asyncio
    async def test_get_attachment(self, client, mock_service):
        mock_service.users.return_value.messages.return_value.attachments.return_value.get.return_value.execute.return_value = {
            "data": "SGVsbG8gV29ybGQ=",
            "size": 11,
        }
        result = await client.get_attachment("msg001", "att001")
        assert result["id"] == "att001"
        assert result["size"] == 11
        assert result["data"] == "SGVsbG8gV29ybGQ="
