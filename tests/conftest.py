"""Shared test fixtures for mcp-email.

Unit tests use unittest.mock to mock provider-specific APIs (Google API, imaplib, etc.).
"""

import pytest

from hardmcp.config import ProviderConfig
import mcp_email.providers as providers_mod


# --- Test constants ---

TEST_TOKEN = "test-token-secret"
TEST_GMAIL_USER = "testuser@gmail.com"
TEST_IMAP_HOST = "imap.example.com"
TEST_SMTP_HOST = "smtp.example.com"
TEST_IMAP_USER = "user@example.com"
TEST_IMAP_PASSWORD = "test-password"


@pytest.fixture(autouse=True)
def reset_client():
    """Reset cached clients between tests."""
    providers_mod._client = None
    yield
    providers_mod._client = None


@pytest.fixture
def test_settings(monkeypatch):
    """Provide test settings with dummy values for Gmail."""
    monkeypatch.setenv("MCP_PROVIDER_TYPE", "gmail")
    monkeypatch.setenv("MCP_PROVIDER_TOKEN", TEST_TOKEN)


@pytest.fixture
def test_settings_imap(monkeypatch):
    """Provide test settings with dummy values for IMAP/SMTP."""
    monkeypatch.setenv("MCP_PROVIDER_TYPE", "imap_smtp")
    monkeypatch.setenv("MCP_PROVIDER_URL", TEST_IMAP_HOST)
    monkeypatch.setenv("MCP_PROVIDER_TOKEN", TEST_IMAP_PASSWORD)
    monkeypatch.setenv("MCP_PROVIDER_USERNAME", TEST_IMAP_USER)
    monkeypatch.setenv("MCP_PROVIDER_IMAP_HOST", TEST_IMAP_HOST)
    monkeypatch.setenv("MCP_PROVIDER_SMTP_HOST", TEST_SMTP_HOST)


@pytest.fixture
def test_settings_outlook(monkeypatch):
    """Provide test settings with dummy values for Outlook COM."""
    monkeypatch.setenv("MCP_PROVIDER_TYPE", "outlook_com")
    monkeypatch.setenv("MCP_PROVIDER_TOKEN", "")


# --- Sample response data ---

SAMPLE_FOLDERS = [
    {"id": "INBOX", "name": "INBOX", "type": "system", "messageListVisibility": "show", "labelListVisibility": "labelShow", "messagesTotal": 100, "messagesUnread": 5, "threadsTotal": 80, "threadsUnread": 3},
    {"id": "SENT", "name": "SENT", "type": "system", "messagesTotal": 50, "messagesUnread": 0},
    {"id": "Label_1", "name": "Work", "type": "user", "messagesTotal": 20, "messagesUnread": 2},
]

SAMPLE_MESSAGES = [
    {
        "id": "msg001",
        "threadId": "thread001",
        "labelIds": ["INBOX", "UNREAD"],
        "snippet": "Hello, this is a test message...",
        "sizeEstimate": 2048,
        "internalDate": "1700000000000",
        "payload": {
            "headers": [
                {"name": "Subject", "value": "Test Subject"},
                {"name": "From", "value": "sender@example.com"},
                {"name": "To", "value": "recipient@example.com"},
                {"name": "Cc", "value": "cc@example.com"},
                {"name": "Date", "value": "Mon, 01 Jan 2024 10:00:00 +0000"},
                {"name": "Message-ID", "value": "<msg001@example.com>"},
            ],
            "mimeType": "text/plain",
            "body": {"data": "SGVsbG8sIHRoaXMgaXMgYSB0ZXN0IG1lc3NhZ2U="},
        },
    },
    {
        "id": "msg002",
        "threadId": "thread001",
        "labelIds": ["INBOX"],
        "snippet": "Thanks for your message...",
        "sizeEstimate": 1024,
        "internalDate": "1700100000000",
        "payload": {
            "headers": [
                {"name": "Subject", "value": "Re: Test Subject"},
                {"name": "From", "value": "recipient@example.com"},
                {"name": "To", "value": "sender@example.com"},
                {"name": "Date", "value": "Tue, 02 Jan 2024 10:00:00 +0000"},
                {"name": "Message-ID", "value": "<msg002@example.com>"},
            ],
            "mimeType": "text/plain",
            "body": {"data": "VGhhbmtzIGZvciB5b3VyIG1lc3NhZ2U="},
        },
    },
]

SAMPLE_DRAFTS = [
    {
        "id": "draft001",
        "message": {
            "id": "msg_draft001",
            "threadId": "thread002",
            "snippet": "Draft message content...",
            "payload": {
                "headers": [
                    {"name": "Subject", "value": "Draft Subject"},
                    {"name": "To", "value": "recipient@example.com"},
                ],
            },
        },
    },
    {
        "id": "draft002",
        "message": {
            "id": "msg_draft002",
            "threadId": "thread003",
            "snippet": "Another draft...",
            "payload": {
                "headers": [
                    {"name": "Subject", "value": "Another Draft"},
                    {"name": "To", "value": "other@example.com"},
                ],
            },
        },
    },
]

SAMPLE_THREADS = [
    {
        "id": "thread001",
        "snippet": "Hello, this is a test message...",
        "historyId": "12345",
    },
    {
        "id": "thread002",
        "snippet": "Draft message content...",
        "historyId": "12346",
    },
]
