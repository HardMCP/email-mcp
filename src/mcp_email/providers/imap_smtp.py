"""IMAP/SMTP email client using stdlib."""

from __future__ import annotations

import asyncio
import email
import imaplib
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.utils import formatdate, make_msgid

from hardmcp.client import BaseClient
from hardmcp.config import ProviderConfig
from mcp_email.client import EmailClient


class ImapSmtpClient(EmailClient, BaseClient):
    """IMAP/SMTP client using Python stdlib."""

    def __init__(self, config: ProviderConfig):
        super().__init__(config)
        self._imap_host = config.extra.get("imap_host", config.base_url)
        self._imap_port = int(config.extra.get("imap_port", "993"))
        self._smtp_host = config.extra.get("smtp_host", config.base_url)
        self._smtp_port = int(config.extra.get("smtp_port", "465"))
        self._username = config.extra.get("username", "")
        self._password = config.extra.get("password", config.token)
        self._imap: imaplib.IMAP4_SSL | None = None

    def _get_imap(self) -> imaplib.IMAP4_SSL:
        if self._imap is None:
            self._imap = imaplib.IMAP4_SSL(self._imap_host, self._imap_port)
            self._imap.login(self._username, self._password)
        return self._imap

    async def close(self) -> None:
        if self._imap:
            try:
                await asyncio.to_thread(self._imap.logout)
            except Exception:
                pass
            self._imap = None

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
    ) -> MIMEText | MIMEMultipart:
        """Build a MIME message ready for sending or storing."""
        if html:
            msg = MIMEMultipart("alternative")
            msg.attach(MIMEText(body, "html"))
        else:
            msg = MIMEText(body)

        msg["From"] = self._username
        msg["To"] = ", ".join(to)
        msg["Subject"] = subject
        msg["Date"] = formatdate(localtime=True)
        msg["Message-ID"] = make_msgid()
        if cc:
            msg["Cc"] = ", ".join(cc)
        if extra_headers:
            for k, v in extra_headers.items():
                msg[k] = v

        return msg

    def _send_mime(self, msg: MIMEText | MIMEMultipart, bcc: list[str] | None = None) -> None:
        """Send a MIME message via SMTP_SSL."""
        recipients: list[str] = []
        if msg["To"]:
            recipients.extend(a.strip() for a in msg["To"].split(","))
        if msg["Cc"]:
            recipients.extend(a.strip() for a in msg["Cc"].split(","))
        if bcc:
            recipients.extend(bcc)

        with smtplib.SMTP_SSL(self._smtp_host, self._smtp_port) as smtp:
            smtp.login(self._username, self._password)
            smtp.send_message(msg, to_addrs=recipients if bcc else None)

    @staticmethod
    def _parse_msg(raw_bytes: bytes) -> email.message.Message:
        """Parse raw bytes into an email.message.Message."""
        return email.message_from_bytes(raw_bytes)

    @staticmethod
    def _get_body(msg: email.message.Message) -> str:
        """Extract the text body from a parsed message."""
        if msg.is_multipart():
            for part in msg.walk():
                ct = part.get_content_type()
                disp = str(part.get("Content-Disposition", ""))
                if ct == "text/plain" and "attachment" not in disp:
                    payload = part.get_payload(decode=True)
                    if payload:
                        return payload.decode("utf-8", errors="replace")
            # Fallback to text/html
            for part in msg.walk():
                if part.get_content_type() == "text/html" and "attachment" not in str(part.get("Content-Disposition", "")):
                    payload = part.get_payload(decode=True)
                    if payload:
                        return payload.decode("utf-8", errors="replace")
            return ""
        payload = msg.get_payload(decode=True)
        if payload:
            return payload.decode("utf-8", errors="replace")
        return ""

    def _map_message(self, uid: str, msg: email.message.Message) -> dict:
        """Map a parsed email message to a normalised dict."""
        return {
            "id": uid,
            "subject": msg.get("Subject", ""),
            "from": msg.get("From", ""),
            "to": msg.get("To", ""),
            "cc": msg.get("Cc", ""),
            "date": msg.get("Date", ""),
            "message_id": msg.get("Message-ID", ""),
            "body": self._get_body(msg),
        }

    @staticmethod
    def _parse_folder_list(raw_list: list[bytes | None]) -> list[dict]:
        """Parse the result of IMAP LIST into folder dicts."""
        folders: list[dict] = []
        for item in raw_list:
            if item is None:
                continue
            if isinstance(item, bytes):
                decoded = item.decode("utf-8", errors="replace")
            else:
                decoded = str(item)
            # Format: (\\flags) "delimiter" "name"
            # e.g. (\\HasNoChildren) "/" "INBOX"
            parts = decoded.rsplit('"', 2)
            if len(parts) >= 2:
                name = parts[-1].strip().strip('"')
            else:
                name = decoded.split()[-1] if decoded.split() else decoded
            folders.append({"id": name, "name": name})
        return folders

    def _fetch_uids(self, imap: imaplib.IMAP4_SSL, criteria: str = "ALL", limit: int = 50, offset: int = 0) -> list[str]:
        """Search and return UIDs within limit/offset bounds."""
        _status, data = imap.uid("search", None, criteria)
        all_uids = data[0].split() if data[0] else []
        # UIDs are returned oldest-first; reverse for newest-first
        all_uids.reverse()
        start = offset
        end = offset + limit
        return [u.decode("ascii") for u in all_uids[start:end]]

    # ------------------------------------------------------------------
    # Folders
    # ------------------------------------------------------------------

    async def list_folders(self) -> list[dict]:
        def _do() -> list[dict]:
            imap = self._get_imap()
            _status, data = imap.list()
            return self._parse_folder_list(data)
        return await asyncio.to_thread(_do)

    async def get_folder(self, folder_id: str) -> dict:
        def _do() -> dict:
            imap = self._get_imap()
            status, data = imap.select(f'"{folder_id}"')
            if status != "OK":
                raise ValueError(f"Cannot select folder '{folder_id}': {data}")
            count = int(data[0]) if data[0] else 0
            return {"id": folder_id, "name": folder_id, "messages_total": count}
        return await asyncio.to_thread(_do)

    async def create_folder(self, name: str, parent_id: str | None = None) -> dict:
        def _do() -> dict:
            imap = self._get_imap()
            folder_name = f"{parent_id}/{name}" if parent_id else name
            status, data = imap.create(f'"{folder_name}"')
            if status != "OK":
                raise ValueError(f"Cannot create folder '{folder_name}': {data}")
            return {"id": folder_name, "name": folder_name}
        return await asyncio.to_thread(_do)

    async def rename_folder(self, folder_id: str, new_name: str) -> dict:
        def _do() -> dict:
            imap = self._get_imap()
            status, data = imap.rename(f'"{folder_id}"', f'"{new_name}"')
            if status != "OK":
                raise ValueError(f"Cannot rename folder '{folder_id}' to '{new_name}': {data}")
            return {"id": new_name, "name": new_name}
        return await asyncio.to_thread(_do)

    async def delete_folder(self, folder_id: str) -> None:
        def _do() -> None:
            imap = self._get_imap()
            status, data = imap.delete(f'"{folder_id}"')
            if status != "OK":
                raise ValueError(f"Cannot delete folder '{folder_id}': {data}")
        await asyncio.to_thread(_do)

    # ------------------------------------------------------------------
    # Messages
    # ------------------------------------------------------------------

    async def list_messages(
        self, folder_id: str, limit: int = 50, offset: int = 0
    ) -> list[dict]:
        def _do() -> list[dict]:
            imap = self._get_imap()
            imap.select(f'"{folder_id}"')
            uids = self._fetch_uids(imap, "ALL", limit, offset)
            if not uids:
                return []

            result: list[dict] = []
            for uid in uids:
                _status, data = imap.uid("fetch", uid, "(BODY.PEEK[HEADER])")
                if data[0] is None:
                    continue
                raw = data[0][1] if isinstance(data[0], tuple) else data[0]
                msg = email.message_from_bytes(raw)
                result.append({
                    "id": uid,
                    "subject": msg.get("Subject", ""),
                    "from": msg.get("From", ""),
                    "to": msg.get("To", ""),
                    "date": msg.get("Date", ""),
                })
            return result
        return await asyncio.to_thread(_do)

    async def get_message(self, message_id: str) -> dict:
        def _do() -> dict:
            imap = self._get_imap()
            _status, data = imap.uid("fetch", message_id, "(RFC822)")
            if data[0] is None:
                raise ValueError(f"Message '{message_id}' not found")
            raw = data[0][1] if isinstance(data[0], tuple) else data[0]
            msg = self._parse_msg(raw)
            return self._map_message(message_id, msg)
        return await asyncio.to_thread(_do)

    async def get_message_raw(self, message_id: str) -> str:
        def _do() -> str:
            imap = self._get_imap()
            _status, data = imap.uid("fetch", message_id, "(RFC822)")
            if data[0] is None:
                raise ValueError(f"Message '{message_id}' not found")
            raw = data[0][1] if isinstance(data[0], tuple) else data[0]
            return raw.decode("utf-8", errors="replace")
        return await asyncio.to_thread(_do)

    async def get_message_headers(self, message_id: str) -> dict:
        def _do() -> dict:
            imap = self._get_imap()
            _status, data = imap.uid("fetch", message_id, "(BODY.PEEK[HEADER])")
            if data[0] is None:
                raise ValueError(f"Message '{message_id}' not found")
            raw = data[0][1] if isinstance(data[0], tuple) else data[0]
            msg = email.message_from_bytes(raw)
            headers: dict[str, str] = {}
            for key in msg.keys():
                headers[key] = msg[key]
            return headers
        return await asyncio.to_thread(_do)

    async def send_message(
        self,
        to: list[str],
        subject: str,
        body: str,
        cc: list[str] | None = None,
        bcc: list[str] | None = None,
        html: bool = False,
    ) -> dict:
        def _do() -> dict:
            msg = self._build_mime(to, subject, body, cc=cc, bcc=bcc, html=html)
            self._send_mime(msg, bcc=bcc)
            return {
                "message_id": msg["Message-ID"],
                "to": msg["To"],
                "subject": msg["Subject"],
            }
        return await asyncio.to_thread(_do)

    async def reply_message(
        self, message_id: str, body: str, reply_all: bool = False
    ) -> dict:
        def _do() -> dict:
            imap = self._get_imap()
            _status, data = imap.uid("fetch", message_id, "(RFC822)")
            if data[0] is None:
                raise ValueError(f"Message '{message_id}' not found")
            raw = data[0][1] if isinstance(data[0], tuple) else data[0]
            original = self._parse_msg(raw)

            subject = original.get("Subject", "")
            if not subject.lower().startswith("re:"):
                subject = f"Re: {subject}"

            to_addr = [original.get("From", "")]
            cc_addrs: list[str] | None = None
            if reply_all:
                orig_to = original.get("To", "")
                orig_cc = original.get("Cc", "")
                all_addrs = [a.strip() for a in (orig_to + "," + orig_cc).split(",") if a.strip()]
                # Remove ourselves from CC
                cc_addrs = [a for a in all_addrs if self._username.lower() not in a.lower()]

            extra_headers: dict[str, str] = {}
            orig_msg_id = original.get("Message-ID", "")
            if orig_msg_id:
                extra_headers["In-Reply-To"] = orig_msg_id
                extra_headers["References"] = orig_msg_id

            msg = self._build_mime(to_addr, subject, body, cc=cc_addrs, extra_headers=extra_headers)
            self._send_mime(msg)
            return {
                "message_id": msg["Message-ID"],
                "to": msg["To"],
                "subject": msg["Subject"],
            }
        return await asyncio.to_thread(_do)

    async def forward_message(
        self, message_id: str, to: list[str], body: str = ""
    ) -> dict:
        def _do() -> dict:
            imap = self._get_imap()
            _status, data = imap.uid("fetch", message_id, "(RFC822)")
            if data[0] is None:
                raise ValueError(f"Message '{message_id}' not found")
            raw = data[0][1] if isinstance(data[0], tuple) else data[0]
            original = self._parse_msg(raw)

            subject = original.get("Subject", "")
            if not subject.lower().startswith("fwd:"):
                subject = f"Fwd: {subject}"

            fwd_body = body
            fwd_body += "\n\n---------- Forwarded message ----------\n"
            fwd_body += f"From: {original.get('From', '')}\n"
            fwd_body += f"Date: {original.get('Date', '')}\n"
            fwd_body += f"Subject: {original.get('Subject', '')}\n"
            fwd_body += f"To: {original.get('To', '')}\n\n"
            fwd_body += self._get_body(original)

            msg = self._build_mime(to, subject, fwd_body)
            self._send_mime(msg)
            return {
                "message_id": msg["Message-ID"],
                "to": msg["To"],
                "subject": msg["Subject"],
            }
        return await asyncio.to_thread(_do)

    async def move_message(self, message_id: str, folder_id: str) -> dict:
        def _do() -> dict:
            imap = self._get_imap()
            status, _data = imap.uid("copy", message_id, f'"{folder_id}"')
            if status != "OK":
                raise ValueError(f"Cannot copy message to '{folder_id}': {_data}")
            imap.uid("store", message_id, "+FLAGS", "(\\Deleted)")
            imap.expunge()
            return {"id": message_id, "folder_id": folder_id}
        return await asyncio.to_thread(_do)

    async def trash_message(self, message_id: str) -> dict:
        return await self.move_message(message_id, "Trash")

    async def untrash_message(self, message_id: str) -> dict:
        def _do() -> dict:
            imap = self._get_imap()
            imap.select('"Trash"')
            status, _data = imap.uid("copy", message_id, "INBOX")
            if status != "OK":
                raise ValueError(f"Cannot move message from Trash: {_data}")
            imap.uid("store", message_id, "+FLAGS", "(\\Deleted)")
            imap.expunge()
            return {"id": message_id, "folder_id": "INBOX"}
        return await asyncio.to_thread(_do)

    async def delete_message(self, message_id: str) -> None:
        def _do() -> None:
            imap = self._get_imap()
            imap.uid("store", message_id, "+FLAGS", "(\\Deleted)")
            imap.expunge()
        await asyncio.to_thread(_do)

    # ------------------------------------------------------------------
    # Drafts
    # ------------------------------------------------------------------

    async def list_drafts(self, limit: int = 50) -> list[dict]:
        def _do() -> list[dict]:
            imap = self._get_imap()
            imap.select('"Drafts"')
            uids = self._fetch_uids(imap, "ALL", limit)
            if not uids:
                return []

            result: list[dict] = []
            for uid in uids:
                _status, data = imap.uid("fetch", uid, "(BODY.PEEK[HEADER])")
                if data[0] is None:
                    continue
                raw = data[0][1] if isinstance(data[0], tuple) else data[0]
                msg = email.message_from_bytes(raw)
                result.append({
                    "id": uid,
                    "subject": msg.get("Subject", ""),
                    "to": msg.get("To", ""),
                    "date": msg.get("Date", ""),
                })
            return result
        return await asyncio.to_thread(_do)

    async def get_draft(self, draft_id: str) -> dict:
        def _do() -> dict:
            imap = self._get_imap()
            imap.select('"Drafts"')
            _status, data = imap.uid("fetch", draft_id, "(RFC822)")
            if data[0] is None:
                raise ValueError(f"Draft '{draft_id}' not found")
            raw = data[0][1] if isinstance(data[0], tuple) else data[0]
            msg = self._parse_msg(raw)
            return self._map_message(draft_id, msg)
        return await asyncio.to_thread(_do)

    async def create_draft(
        self,
        to: list[str],
        subject: str,
        body: str,
        cc: list[str] | None = None,
        bcc: list[str] | None = None,
        html: bool = False,
    ) -> dict:
        def _do() -> dict:
            msg = self._build_mime(to, subject, body, cc=cc, bcc=bcc, html=html)
            imap = self._get_imap()
            msg_bytes = msg.as_bytes()
            status, data = imap.append('"Drafts"', "\\Draft", None, msg_bytes)
            if status != "OK":
                raise ValueError(f"Cannot create draft: {data}")
            return {
                "message_id": msg["Message-ID"],
                "to": msg["To"],
                "subject": msg["Subject"],
            }
        return await asyncio.to_thread(_do)

    async def update_draft(self, draft_id: str, data: dict) -> dict:
        # IMAP has no native draft update; delete old and create new
        def _do_delete() -> None:
            imap = self._get_imap()
            imap.select('"Drafts"')
            imap.uid("store", draft_id, "+FLAGS", "(\\Deleted)")
            imap.expunge()
        await asyncio.to_thread(_do_delete)

        return await self.create_draft(
            to=data.get("to", []),
            subject=data.get("subject", ""),
            body=data.get("body", ""),
            cc=data.get("cc"),
            bcc=data.get("bcc"),
            html=data.get("html", False),
        )

    async def send_draft(self, draft_id: str) -> dict:
        def _do() -> dict:
            imap = self._get_imap()
            imap.select('"Drafts"')
            _status, data = imap.uid("fetch", draft_id, "(RFC822)")
            if data[0] is None:
                raise ValueError(f"Draft '{draft_id}' not found")
            raw = data[0][1] if isinstance(data[0], tuple) else data[0]
            msg = self._parse_msg(raw)

            # Send via SMTP
            recipients: list[str] = []
            if msg["To"]:
                recipients.extend(a.strip() for a in msg["To"].split(","))
            if msg["Cc"]:
                recipients.extend(a.strip() for a in msg["Cc"].split(","))

            with smtplib.SMTP_SSL(self._smtp_host, self._smtp_port) as smtp:
                smtp.login(self._username, self._password)
                smtp.send_message(msg)

            # Delete the draft
            imap.uid("store", draft_id, "+FLAGS", "(\\Deleted)")
            imap.expunge()

            return {
                "message_id": msg.get("Message-ID", ""),
                "to": msg.get("To", ""),
                "subject": msg.get("Subject", ""),
            }
        return await asyncio.to_thread(_do)

    async def delete_draft(self, draft_id: str) -> None:
        def _do() -> None:
            imap = self._get_imap()
            imap.select('"Drafts"')
            imap.uid("store", draft_id, "+FLAGS", "(\\Deleted)")
            imap.expunge()
        await asyncio.to_thread(_do)

    # ------------------------------------------------------------------
    # Threads (not supported by IMAP)
    # ------------------------------------------------------------------

    async def list_threads(self, limit: int = 50) -> list[dict]:
        raise NotImplementedError("Thread listing is not supported by IMAP")

    async def get_thread(self, thread_id: str) -> dict:
        raise NotImplementedError("Thread retrieval is not supported by IMAP")

    # ------------------------------------------------------------------
    # Attachments
    # ------------------------------------------------------------------

    async def list_attachments(self, message_id: str) -> list[dict]:
        def _do() -> list[dict]:
            imap = self._get_imap()
            _status, data = imap.uid("fetch", message_id, "(RFC822)")
            if data[0] is None:
                raise ValueError(f"Message '{message_id}' not found")
            raw = data[0][1] if isinstance(data[0], tuple) else data[0]
            msg = self._parse_msg(raw)

            attachments: list[dict] = []
            for idx, part in enumerate(msg.walk()):
                disp = str(part.get("Content-Disposition", ""))
                if "attachment" in disp:
                    filename = part.get_filename() or f"attachment_{idx}"
                    attachments.append({
                        "id": str(idx),
                        "filename": filename,
                        "mime_type": part.get_content_type(),
                        "size": len(part.get_payload(decode=True) or b""),
                    })
            return attachments
        return await asyncio.to_thread(_do)

    async def get_attachment(self, message_id: str, attachment_id: str) -> dict:
        def _do() -> dict:
            imap = self._get_imap()
            _status, data = imap.uid("fetch", message_id, "(RFC822)")
            if data[0] is None:
                raise ValueError(f"Message '{message_id}' not found")
            raw = data[0][1] if isinstance(data[0], tuple) else data[0]
            msg = self._parse_msg(raw)

            target_idx = int(attachment_id)
            for idx, part in enumerate(msg.walk()):
                disp = str(part.get("Content-Disposition", ""))
                if "attachment" in disp and idx == target_idx:
                    payload = part.get_payload(decode=True) or b""
                    import base64 as b64
                    return {
                        "id": attachment_id,
                        "filename": part.get_filename() or f"attachment_{idx}",
                        "mime_type": part.get_content_type(),
                        "size": len(payload),
                        "data": b64.b64encode(payload).decode("ascii"),
                    }
            raise ValueError(f"Attachment '{attachment_id}' not found in message '{message_id}'")
        return await asyncio.to_thread(_do)

    # ------------------------------------------------------------------
    # Search
    # ------------------------------------------------------------------

    async def search_messages(
        self, query: str, folder_id: str | None = None, limit: int = 50
    ) -> list[dict]:
        def _do() -> list[dict]:
            imap = self._get_imap()
            folder = folder_id or "INBOX"
            imap.select(f'"{folder}"')

            # Build IMAP search criteria from the query string.
            # If the query looks like raw IMAP criteria (contains uppercase
            # IMAP keywords) pass it through; otherwise wrap as a text search.
            imap_keywords = {"FROM", "TO", "SUBJECT", "BODY", "SINCE", "BEFORE", "ON", "SEEN", "UNSEEN", "FLAGGED", "UNFLAGGED", "ALL"}
            tokens = query.strip().split()
            is_imap_criteria = any(t.upper() in imap_keywords for t in tokens)

            if is_imap_criteria:
                criteria = query
            else:
                # Use OR of SUBJECT / FROM / BODY for free-text search
                escaped = query.replace('"', '\\"')
                criteria = f'(OR OR SUBJECT "{escaped}" FROM "{escaped}" BODY "{escaped}")'

            _status, data = imap.uid("search", None, criteria)
            all_uids = data[0].split() if data[0] else []
            all_uids.reverse()  # newest first
            uids = [u.decode("ascii") for u in all_uids[:limit]]

            result: list[dict] = []
            for uid in uids:
                _s, d = imap.uid("fetch", uid, "(BODY.PEEK[HEADER])")
                if d[0] is None:
                    continue
                raw = d[0][1] if isinstance(d[0], tuple) else d[0]
                msg = email.message_from_bytes(raw)
                result.append({
                    "id": uid,
                    "subject": msg.get("Subject", ""),
                    "from": msg.get("From", ""),
                    "to": msg.get("To", ""),
                    "date": msg.get("Date", ""),
                })
            return result
        return await asyncio.to_thread(_do)

    # ------------------------------------------------------------------
    # Flags
    # ------------------------------------------------------------------

    async def mark_read(self, message_id: str) -> dict:
        def _do() -> dict:
            imap = self._get_imap()
            imap.uid("store", message_id, "+FLAGS", "(\\Seen)")
            return {"id": message_id, "flags": ["\\Seen"]}
        return await asyncio.to_thread(_do)

    async def mark_unread(self, message_id: str) -> dict:
        def _do() -> dict:
            imap = self._get_imap()
            imap.uid("store", message_id, "-FLAGS", "(\\Seen)")
            return {"id": message_id, "flags_removed": ["\\Seen"]}
        return await asyncio.to_thread(_do)

    async def flag_message(self, message_id: str) -> dict:
        def _do() -> dict:
            imap = self._get_imap()
            imap.uid("store", message_id, "+FLAGS", "(\\Flagged)")
            return {"id": message_id, "flags": ["\\Flagged"]}
        return await asyncio.to_thread(_do)

    async def unflag_message(self, message_id: str) -> dict:
        def _do() -> dict:
            imap = self._get_imap()
            imap.uid("store", message_id, "-FLAGS", "(\\Flagged)")
            return {"id": message_id, "flags_removed": ["\\Flagged"]}
        return await asyncio.to_thread(_do)

    # ------------------------------------------------------------------
    # Rules (not supported by IMAP)
    # ------------------------------------------------------------------

    async def list_rules(self) -> list[dict]:
        raise NotImplementedError("Mail rules are not supported by IMAP")

    async def get_rule(self, rule_id: str) -> dict:
        raise NotImplementedError("Mail rules are not supported by IMAP")

    async def create_rule(self, criteria: dict, action: dict) -> dict:
        raise NotImplementedError("Mail rules are not supported by IMAP")

    async def delete_rule(self, rule_id: str) -> None:
        raise NotImplementedError("Mail rules are not supported by IMAP")

    # ------------------------------------------------------------------
    # Settings (not supported by IMAP)
    # ------------------------------------------------------------------

    async def get_vacation_settings(self) -> dict:
        raise NotImplementedError("Vacation settings are not supported by IMAP")

    async def update_vacation_settings(self, settings: dict) -> dict:
        raise NotImplementedError("Vacation settings are not supported by IMAP")

    # ------------------------------------------------------------------
    # Profile
    # ------------------------------------------------------------------

    async def get_profile(self) -> dict:
        return {
            "username": self._username,
            "imap_host": self._imap_host,
            "smtp_host": self._smtp_host,
        }
