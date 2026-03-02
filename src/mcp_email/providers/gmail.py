"""Gmail API v1 client."""

from __future__ import annotations

import asyncio
import base64
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart

from hardmcp.client import BaseClient
from hardmcp.config import ProviderConfig
from mcp_email.client import EmailClient


class GmailClient(EmailClient, BaseClient):
    """Gmail API v1 client using google-api-python-client SDK."""

    def __init__(self, config: ProviderConfig):
        super().__init__(config)
        from google.oauth2.credentials import Credentials
        from googleapiclient.discovery import build

        creds = Credentials(
            token=config.token,
            refresh_token=config.extra.get("refresh_token", ""),
            client_id=config.extra.get("client_id", ""),
            client_secret=config.extra.get("client_secret", ""),
            token_uri="https://oauth2.googleapis.com/token",
        )
        self._service = build("gmail", "v1", credentials=creds)
        self._user = "me"

    async def close(self) -> None:
        self._service.close()

    async def _run(self, request):
        """Execute a Google API request in a thread."""
        return await asyncio.to_thread(request.execute)

    # ------------------------------------------------------------------
    # Helpers
    # ------------------------------------------------------------------

    def _build_mime(
        self,
        to: list[str],
        subject: str,
        body: str,
        cc: list[str] | None = None,
        bcc: list[str] | None = None,
        html: bool = False,
        extra_headers: dict[str, str] | None = None,
    ) -> str:
        """Build a MIME message and return base64url-encoded raw bytes."""
        if html:
            msg = MIMEMultipart("alternative")
            msg.attach(MIMEText(body, "html"))
        else:
            msg = MIMEText(body)

        msg["To"] = ", ".join(to)
        msg["Subject"] = subject
        if cc:
            msg["Cc"] = ", ".join(cc)
        if bcc:
            msg["Bcc"] = ", ".join(bcc)
        if extra_headers:
            for k, v in extra_headers.items():
                msg[k] = v

        raw = base64.urlsafe_b64encode(msg.as_bytes()).decode("ascii")
        return raw

    @staticmethod
    def _header(msg: dict, name: str) -> str:
        """Extract a header value from a Gmail API message resource."""
        for h in msg.get("payload", {}).get("headers", []):
            if h.get("name", "").lower() == name.lower():
                return h.get("value", "")
        return ""

    @staticmethod
    def _parse_body(payload: dict) -> str:
        """Recursively extract the text body from a Gmail payload."""
        if payload.get("body", {}).get("data"):
            return base64.urlsafe_b64decode(payload["body"]["data"]).decode(
                "utf-8", errors="replace"
            )
        for part in payload.get("parts", []):
            mime = part.get("mimeType", "")
            if mime == "text/plain":
                data = part.get("body", {}).get("data", "")
                if data:
                    return base64.urlsafe_b64decode(data).decode(
                        "utf-8", errors="replace"
                    )
            elif mime.startswith("multipart/"):
                result = GmailClient._parse_body(part)
                if result:
                    return result
        # Fallback: try text/html
        for part in payload.get("parts", []):
            if part.get("mimeType") == "text/html":
                data = part.get("body", {}).get("data", "")
                if data:
                    return base64.urlsafe_b64decode(data).decode(
                        "utf-8", errors="replace"
                    )
        return ""

    def _map_message(self, msg: dict) -> dict:
        """Map a Gmail API message resource to a normalised dict."""
        payload = msg.get("payload", {})
        return {
            "id": msg.get("id", ""),
            "thread_id": msg.get("threadId", ""),
            "label_ids": msg.get("labelIds", []),
            "snippet": msg.get("snippet", ""),
            "subject": self._header(msg, "Subject"),
            "from": self._header(msg, "From"),
            "to": self._header(msg, "To"),
            "cc": self._header(msg, "Cc"),
            "date": self._header(msg, "Date"),
            "body": self._parse_body(payload),
            "size_estimate": msg.get("sizeEstimate", 0),
            "internal_date": msg.get("internalDate", ""),
        }

    def _map_label(self, label: dict) -> dict:
        """Map a Gmail label resource to a normalised dict."""
        return {
            "id": label.get("id", ""),
            "name": label.get("name", ""),
            "type": label.get("type", ""),
            "message_list_visibility": label.get("messageListVisibility", ""),
            "label_list_visibility": label.get("labelListVisibility", ""),
            "messages_total": label.get("messagesTotal", 0),
            "messages_unread": label.get("messagesUnread", 0),
            "threads_total": label.get("threadsTotal", 0),
            "threads_unread": label.get("threadsUnread", 0),
        }

    # ------------------------------------------------------------------
    # Folders / Labels
    # ------------------------------------------------------------------

    async def list_folders(self) -> list[dict]:
        resp = await self._run(
            self._service.users().labels().list(userId=self._user)
        )
        return [self._map_label(l) for l in resp.get("labels", [])]

    async def get_folder(self, folder_id: str) -> dict:
        resp = await self._run(
            self._service.users().labels().get(userId=self._user, id=folder_id)
        )
        return self._map_label(resp)

    async def create_folder(
        self, name: str, parent_id: str | None = None
    ) -> dict:
        body: dict = {"name": name, "labelListVisibility": "labelShow", "messageListVisibility": "show"}
        resp = await self._run(
            self._service.users().labels().create(userId=self._user, body=body)
        )
        return self._map_label(resp)

    async def rename_folder(self, folder_id: str, new_name: str) -> dict:
        resp = await self._run(
            self._service.users()
            .labels()
            .patch(userId=self._user, id=folder_id, body={"name": new_name})
        )
        return self._map_label(resp)

    async def delete_folder(self, folder_id: str) -> None:
        await self._run(
            self._service.users().labels().delete(userId=self._user, id=folder_id)
        )

    # ------------------------------------------------------------------
    # Messages
    # ------------------------------------------------------------------

    async def list_messages(
        self, folder_id: str, limit: int = 50, offset: int = 0
    ) -> list[dict]:
        req = self._service.users().messages().list(
            userId=self._user, labelIds=[folder_id], maxResults=limit
        )
        resp = await self._run(req)
        messages = resp.get("messages", [])

        result: list[dict] = []
        for stub in messages:
            full = await self._run(
                self._service.users()
                .messages()
                .get(userId=self._user, id=stub["id"], format="metadata")
            )
            result.append({
                "id": full.get("id", ""),
                "thread_id": full.get("threadId", ""),
                "label_ids": full.get("labelIds", []),
                "snippet": full.get("snippet", ""),
                "subject": self._header(full, "Subject"),
                "from": self._header(full, "From"),
                "to": self._header(full, "To"),
                "date": self._header(full, "Date"),
                "size_estimate": full.get("sizeEstimate", 0),
            })
        return result

    async def get_message(self, message_id: str) -> dict:
        resp = await self._run(
            self._service.users()
            .messages()
            .get(userId=self._user, id=message_id, format="full")
        )
        return self._map_message(resp)

    async def get_message_raw(self, message_id: str) -> str:
        resp = await self._run(
            self._service.users()
            .messages()
            .get(userId=self._user, id=message_id, format="raw")
        )
        raw_data = resp.get("raw", "")
        return base64.urlsafe_b64decode(raw_data).decode("utf-8", errors="replace")

    async def get_message_headers(self, message_id: str) -> dict:
        resp = await self._run(
            self._service.users()
            .messages()
            .get(userId=self._user, id=message_id, format="metadata")
        )
        headers: dict[str, str] = {}
        for h in resp.get("payload", {}).get("headers", []):
            headers[h["name"]] = h.get("value", "")
        return headers

    async def send_message(
        self,
        to: list[str],
        subject: str,
        body: str,
        cc: list[str] | None = None,
        bcc: list[str] | None = None,
        html: bool = False,
    ) -> dict:
        raw = self._build_mime(to, subject, body, cc=cc, bcc=bcc, html=html)
        resp = await self._run(
            self._service.users()
            .messages()
            .send(userId=self._user, body={"raw": raw})
        )
        return {"id": resp.get("id", ""), "thread_id": resp.get("threadId", ""), "label_ids": resp.get("labelIds", [])}

    async def reply_message(
        self, message_id: str, body: str, reply_all: bool = False
    ) -> dict:
        original = await self.get_message(message_id)
        subject = original.get("subject", "")
        if not subject.lower().startswith("re:"):
            subject = f"Re: {subject}"

        to_addr = [original["from"]] if original.get("from") else []
        cc_addrs: list[str] | None = None
        if reply_all and original.get("cc"):
            cc_addrs = [a.strip() for a in original["cc"].split(",") if a.strip()]

        headers = await self.get_message_headers(message_id)
        extra: dict[str, str] = {}
        msg_id_header = headers.get("Message-Id") or headers.get("Message-ID", "")
        if msg_id_header:
            extra["In-Reply-To"] = msg_id_header
            extra["References"] = msg_id_header

        raw = self._build_mime(
            to_addr, subject, body, cc=cc_addrs, extra_headers=extra
        )
        resp = await self._run(
            self._service.users()
            .messages()
            .send(
                userId=self._user,
                body={"raw": raw, "threadId": original.get("thread_id", "")},
            )
        )
        return {"id": resp.get("id", ""), "thread_id": resp.get("threadId", ""), "label_ids": resp.get("labelIds", [])}

    async def forward_message(
        self, message_id: str, to: list[str], body: str = ""
    ) -> dict:
        original = await self.get_message(message_id)
        subject = original.get("subject", "")
        if not subject.lower().startswith("fwd:"):
            subject = f"Fwd: {subject}"

        fwd_body = body
        fwd_body += "\n\n---------- Forwarded message ----------\n"
        fwd_body += f"From: {original.get('from', '')}\n"
        fwd_body += f"Date: {original.get('date', '')}\n"
        fwd_body += f"Subject: {original.get('subject', '')}\n"
        fwd_body += f"To: {original.get('to', '')}\n\n"
        fwd_body += original.get("body", "")

        raw = self._build_mime(to, subject, fwd_body)
        resp = await self._run(
            self._service.users()
            .messages()
            .send(userId=self._user, body={"raw": raw})
        )
        return {"id": resp.get("id", ""), "thread_id": resp.get("threadId", ""), "label_ids": resp.get("labelIds", [])}

    async def move_message(self, message_id: str, folder_id: str) -> dict:
        # First get current labels to know which to remove
        msg = await self._run(
            self._service.users()
            .messages()
            .get(userId=self._user, id=message_id, format="minimal")
        )
        current_labels = msg.get("labelIds", [])
        # Remove user-visible labels (keep system ones like UNREAD, STARRED, IMPORTANT)
        system_labels = {"UNREAD", "STARRED", "IMPORTANT", "DRAFT", "SENT"}
        remove_labels = [l for l in current_labels if l not in system_labels]

        resp = await self._run(
            self._service.users()
            .messages()
            .modify(
                userId=self._user,
                id=message_id,
                body={
                    "addLabelIds": [folder_id],
                    "removeLabelIds": remove_labels,
                },
            )
        )
        return {"id": resp.get("id", ""), "label_ids": resp.get("labelIds", [])}

    async def trash_message(self, message_id: str) -> dict:
        resp = await self._run(
            self._service.users()
            .messages()
            .trash(userId=self._user, id=message_id)
        )
        return {"id": resp.get("id", ""), "label_ids": resp.get("labelIds", [])}

    async def untrash_message(self, message_id: str) -> dict:
        resp = await self._run(
            self._service.users()
            .messages()
            .untrash(userId=self._user, id=message_id)
        )
        return {"id": resp.get("id", ""), "label_ids": resp.get("labelIds", [])}

    async def delete_message(self, message_id: str) -> None:
        await self._run(
            self._service.users()
            .messages()
            .delete(userId=self._user, id=message_id)
        )

    # ------------------------------------------------------------------
    # Drafts
    # ------------------------------------------------------------------

    async def list_drafts(self, limit: int = 50) -> list[dict]:
        resp = await self._run(
            self._service.users()
            .drafts()
            .list(userId=self._user, maxResults=limit)
        )
        drafts = resp.get("drafts", [])
        result: list[dict] = []
        for d in drafts:
            full = await self._run(
                self._service.users()
                .drafts()
                .get(userId=self._user, id=d["id"], format="metadata")
            )
            msg = full.get("message", {})
            result.append({
                "id": full.get("id", ""),
                "message_id": msg.get("id", ""),
                "thread_id": msg.get("threadId", ""),
                "snippet": msg.get("snippet", ""),
                "subject": self._header(msg, "Subject"),
                "to": self._header(msg, "To"),
            })
        return result

    async def get_draft(self, draft_id: str) -> dict:
        resp = await self._run(
            self._service.users()
            .drafts()
            .get(userId=self._user, id=draft_id, format="full")
        )
        msg = resp.get("message", {})
        return {
            "id": resp.get("id", ""),
            "message": self._map_message(msg),
        }

    async def create_draft(
        self,
        to: list[str],
        subject: str,
        body: str,
        cc: list[str] | None = None,
        bcc: list[str] | None = None,
        html: bool = False,
    ) -> dict:
        raw = self._build_mime(to, subject, body, cc=cc, bcc=bcc, html=html)
        resp = await self._run(
            self._service.users()
            .drafts()
            .create(userId=self._user, body={"message": {"raw": raw}})
        )
        return {"id": resp.get("id", ""), "message_id": resp.get("message", {}).get("id", "")}

    async def update_draft(self, draft_id: str, data: dict) -> dict:
        raw = self._build_mime(
            to=data.get("to", []),
            subject=data.get("subject", ""),
            body=data.get("body", ""),
            cc=data.get("cc"),
            bcc=data.get("bcc"),
            html=data.get("html", False),
        )
        resp = await self._run(
            self._service.users()
            .drafts()
            .update(
                userId=self._user,
                id=draft_id,
                body={"message": {"raw": raw}},
            )
        )
        return {"id": resp.get("id", ""), "message_id": resp.get("message", {}).get("id", "")}

    async def send_draft(self, draft_id: str) -> dict:
        resp = await self._run(
            self._service.users()
            .drafts()
            .send(userId=self._user, body={"id": draft_id})
        )
        return {"id": resp.get("id", ""), "thread_id": resp.get("threadId", ""), "label_ids": resp.get("labelIds", [])}

    async def delete_draft(self, draft_id: str) -> None:
        await self._run(
            self._service.users()
            .drafts()
            .delete(userId=self._user, id=draft_id)
        )

    # ------------------------------------------------------------------
    # Threads
    # ------------------------------------------------------------------

    async def list_threads(self, limit: int = 50) -> list[dict]:
        resp = await self._run(
            self._service.users()
            .threads()
            .list(userId=self._user, maxResults=limit)
        )
        threads = resp.get("threads", [])
        return [
            {
                "id": t.get("id", ""),
                "snippet": t.get("snippet", ""),
                "history_id": t.get("historyId", ""),
            }
            for t in threads
        ]

    async def get_thread(self, thread_id: str) -> dict:
        resp = await self._run(
            self._service.users()
            .threads()
            .get(userId=self._user, id=thread_id, format="full")
        )
        messages = [self._map_message(m) for m in resp.get("messages", [])]
        return {
            "id": resp.get("id", ""),
            "history_id": resp.get("historyId", ""),
            "messages": messages,
        }

    # ------------------------------------------------------------------
    # Attachments
    # ------------------------------------------------------------------

    async def list_attachments(self, message_id: str) -> list[dict]:
        resp = await self._run(
            self._service.users()
            .messages()
            .get(userId=self._user, id=message_id, format="full")
        )
        attachments: list[dict] = []
        self._collect_attachments(resp.get("payload", {}), attachments)
        return attachments

    @staticmethod
    def _collect_attachments(payload: dict, result: list[dict]) -> None:
        """Recursively walk MIME parts to find attachments."""
        filename = payload.get("filename", "")
        body = payload.get("body", {})
        if filename and body.get("attachmentId"):
            result.append({
                "id": body["attachmentId"],
                "filename": filename,
                "mime_type": payload.get("mimeType", ""),
                "size": body.get("size", 0),
            })
        for part in payload.get("parts", []):
            GmailClient._collect_attachments(part, result)

    async def get_attachment(
        self, message_id: str, attachment_id: str
    ) -> dict:
        resp = await self._run(
            self._service.users()
            .messages()
            .attachments()
            .get(userId=self._user, messageId=message_id, id=attachment_id)
        )
        data = resp.get("data", "")
        return {
            "id": attachment_id,
            "size": resp.get("size", 0),
            "data": data,
        }

    # ------------------------------------------------------------------
    # Search
    # ------------------------------------------------------------------

    async def search_messages(
        self, query: str, folder_id: str | None = None, limit: int = 50
    ) -> list[dict]:
        kwargs: dict = {"userId": self._user, "q": query, "maxResults": limit}
        if folder_id:
            kwargs["labelIds"] = [folder_id]
        resp = await self._run(
            self._service.users().messages().list(**kwargs)
        )
        messages = resp.get("messages", [])

        result: list[dict] = []
        for stub in messages:
            full = await self._run(
                self._service.users()
                .messages()
                .get(userId=self._user, id=stub["id"], format="metadata")
            )
            result.append({
                "id": full.get("id", ""),
                "thread_id": full.get("threadId", ""),
                "snippet": full.get("snippet", ""),
                "subject": self._header(full, "Subject"),
                "from": self._header(full, "From"),
                "date": self._header(full, "Date"),
            })
        return result

    # ------------------------------------------------------------------
    # Flags
    # ------------------------------------------------------------------

    async def mark_read(self, message_id: str) -> dict:
        resp = await self._run(
            self._service.users()
            .messages()
            .modify(
                userId=self._user,
                id=message_id,
                body={"removeLabelIds": ["UNREAD"]},
            )
        )
        return {"id": resp.get("id", ""), "label_ids": resp.get("labelIds", [])}

    async def mark_unread(self, message_id: str) -> dict:
        resp = await self._run(
            self._service.users()
            .messages()
            .modify(
                userId=self._user,
                id=message_id,
                body={"addLabelIds": ["UNREAD"]},
            )
        )
        return {"id": resp.get("id", ""), "label_ids": resp.get("labelIds", [])}

    async def flag_message(self, message_id: str) -> dict:
        resp = await self._run(
            self._service.users()
            .messages()
            .modify(
                userId=self._user,
                id=message_id,
                body={"addLabelIds": ["STARRED"]},
            )
        )
        return {"id": resp.get("id", ""), "label_ids": resp.get("labelIds", [])}

    async def unflag_message(self, message_id: str) -> dict:
        resp = await self._run(
            self._service.users()
            .messages()
            .modify(
                userId=self._user,
                id=message_id,
                body={"removeLabelIds": ["STARRED"]},
            )
        )
        return {"id": resp.get("id", ""), "label_ids": resp.get("labelIds", [])}

    # ------------------------------------------------------------------
    # Rules (Gmail filters)
    # ------------------------------------------------------------------

    async def list_rules(self) -> list[dict]:
        resp = await self._run(
            self._service.users().settings().filters().list(userId=self._user)
        )
        filters = resp.get("filter", [])
        return [
            {
                "id": f.get("id", ""),
                "criteria": f.get("criteria", {}),
                "action": f.get("action", {}),
            }
            for f in filters
        ]

    async def get_rule(self, rule_id: str) -> dict:
        resp = await self._run(
            self._service.users()
            .settings()
            .filters()
            .get(userId=self._user, id=rule_id)
        )
        return {
            "id": resp.get("id", ""),
            "criteria": resp.get("criteria", {}),
            "action": resp.get("action", {}),
        }

    async def create_rule(self, criteria: dict, action: dict) -> dict:
        body = {"criteria": criteria, "action": action}
        resp = await self._run(
            self._service.users()
            .settings()
            .filters()
            .create(userId=self._user, body=body)
        )
        return {
            "id": resp.get("id", ""),
            "criteria": resp.get("criteria", {}),
            "action": resp.get("action", {}),
        }

    async def delete_rule(self, rule_id: str) -> None:
        await self._run(
            self._service.users()
            .settings()
            .filters()
            .delete(userId=self._user, id=rule_id)
        )

    # ------------------------------------------------------------------
    # Settings
    # ------------------------------------------------------------------

    async def get_vacation_settings(self) -> dict:
        resp = await self._run(
            self._service.users().settings().getVacation(userId=self._user)
        )
        return {
            "enable_auto_reply": resp.get("enableAutoReply", False),
            "response_subject": resp.get("responseSubject", ""),
            "response_body_plain_text": resp.get("responseBodyPlainText", ""),
            "response_body_html": resp.get("responseBodyHtml", ""),
            "restrict_to_contacts": resp.get("restrictToContacts", False),
            "restrict_to_domain": resp.get("restrictToDomain", False),
            "start_time": resp.get("startTime", ""),
            "end_time": resp.get("endTime", ""),
        }

    async def update_vacation_settings(self, settings: dict) -> dict:
        body: dict = {}
        key_map = {
            "enable_auto_reply": "enableAutoReply",
            "response_subject": "responseSubject",
            "response_body_plain_text": "responseBodyPlainText",
            "response_body_html": "responseBodyHtml",
            "restrict_to_contacts": "restrictToContacts",
            "restrict_to_domain": "restrictToDomain",
            "start_time": "startTime",
            "end_time": "endTime",
        }
        for snake, camel in key_map.items():
            if snake in settings:
                body[camel] = settings[snake]

        resp = await self._run(
            self._service.users()
            .settings()
            .updateVacation(userId=self._user, body=body)
        )
        return {
            "enable_auto_reply": resp.get("enableAutoReply", False),
            "response_subject": resp.get("responseSubject", ""),
            "response_body_plain_text": resp.get("responseBodyPlainText", ""),
            "response_body_html": resp.get("responseBodyHtml", ""),
            "restrict_to_contacts": resp.get("restrictToContacts", False),
            "restrict_to_domain": resp.get("restrictToDomain", False),
            "start_time": resp.get("startTime", ""),
            "end_time": resp.get("endTime", ""),
        }

    async def get_profile(self) -> dict:
        resp = await self._run(
            self._service.users().getProfile(userId=self._user)
        )
        return {
            "email_address": resp.get("emailAddress", ""),
            "messages_total": resp.get("messagesTotal", 0),
            "threads_total": resp.get("threadsTotal", 0),
            "history_id": resp.get("historyId", ""),
        }
