"""Outlook Email client via COM automation (Windows only)."""

from __future__ import annotations

import asyncio
import base64
from concurrent.futures import ThreadPoolExecutor

from hardmcp.client import BaseClient
from hardmcp.config import ProviderConfig
from mcp_email.client import EmailClient


# Outlook folder type constants
OL_FOLDER_INBOX = 6
OL_FOLDER_DRAFTS = 16
OL_FOLDER_SENT = 5
OL_FOLDER_DELETED = 3
OL_FOLDER_JUNK = 23

# Outlook rule type constants (OlRuleType)
OL_RULE_RECEIVE = 1
OL_RULE_SEND = 2

# Outlook item types
OL_MAIL_ITEM = 43

# Outlook flag constants
OL_NO_FLAG = 0
OL_FLAG_MARKED = 2

# Outlook body format
OL_FORMAT_HTML = 2
OL_FORMAT_PLAIN = 1

# MAPI header property tag
PR_TRANSPORT_MESSAGE_HEADERS = "http://schemas.microsoft.com/mapi/proptag/0x007D001F"


class OutlookComClient(EmailClient, BaseClient):
    """Outlook Email client using pywin32 COM automation."""

    def __init__(self, config: ProviderConfig):
        super().__init__(config)
        # COM is STA (Single-Threaded Apartment): objects must be used on the
        # thread that created them. A single-worker executor guarantees every
        # _sync closure runs on the same thread where CoInitialize was called.
        self._executor = ThreadPoolExecutor(max_workers=1)
        self._executor.submit(self._init_com).result()

    def _init_com(self) -> None:
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        self._outlook = win32com.client.Dispatch("Outlook.Application")
        self._ns = self._outlook.GetNamespace("MAPI")

    async def _run(self, fn):
        """Run a blocking COM callable on the dedicated COM thread."""
        loop = asyncio.get_event_loop()
        return await loop.run_in_executor(self._executor, fn)

    async def close(self) -> None:
        self._executor.shutdown(wait=False)

    # ------------------------------------------------------------------
    # Internal helpers
    # ------------------------------------------------------------------

    def _get_folder(self, folder_id: str):
        """Get a folder by ID (name or default folder type).

        Searches by exact name match (first hit wins) or by EntryID anywhere in
        the full folder tree — so deeply-nested folders like Inbox/Risk/VaR are
        always reachable via their EntryID.
        """
        defaults = {
            "INBOX": OL_FOLDER_INBOX,
            "Drafts": OL_FOLDER_DRAFTS,
            "Sent": OL_FOLDER_SENT,
            "Deleted": OL_FOLDER_DELETED,
            "Junk": OL_FOLDER_JUNK,
        }
        if folder_id in defaults:
            return self._ns.GetDefaultFolder(defaults[folder_id])

        root = self._ns.GetDefaultFolder(OL_FOLDER_INBOX).Parent

        # Determine if caller is using an EntryID (long hex string) or a name.
        # EntryIDs are matched recursively anywhere in the tree; names are
        # matched shallowly (first top-level or direct-inbox-child hit) to
        # preserve previous behaviour and avoid ambiguity.
        is_entry_id = len(folder_id) > 40 and all(
            c in "0123456789ABCDEFabcdef" for c in folder_id
        )

        if is_entry_id:
            # Recursive EntryID search across the full tree.
            def _find_by_id(parent) -> object | None:
                for f in parent.Folders:
                    if f.EntryID == folder_id:
                        return f
                    found = _find_by_id(f)
                    if found is not None:
                        return found
                return None

            result = _find_by_id(root)
            if result is not None:
                return result
        else:
            # Shallow name search: top-level first, then one level of subfolders.
            for folder in root.Folders:
                if folder.Name == folder_id:
                    return folder
                for sub in folder.Folders:
                    if sub.Name == folder_id:
                        return sub

        raise ValueError(f"Folder not found: {folder_id}")

    def _folder_to_dict(self, folder) -> dict:
        """Convert an Outlook folder to a dict."""
        return {
            "id": folder.EntryID,
            "name": folder.Name,
            "unread_count": folder.UnReadItemCount,
            "total_count": folder.Items.Count,
        }

    @staticmethod
    def _resolve_recipient(r) -> str:
        """Resolve a Recipient to SMTP address, falling back to display name."""
        try:
            entry = r.AddressEntry
            if entry.Type == "EX":
                user = entry.GetExchangeUser()
                if user:
                    smtp = user.PrimarySmtpAddress
                    if smtp:
                        return smtp
            elif entry.Type == "SMTP":
                return entry.Address
        except Exception:
            pass
        try:
            name = r.Name
            if name:
                return name
        except Exception:
            pass
        return r.Address or ""

    def _mail_to_dict(self, item) -> dict:
        """Convert an Outlook MailItem to a dict."""
        to, cc, bcc = [], [], []
        if item.Recipients:
            for r in item.Recipients:
                addr = OutlookComClient._resolve_recipient(r)
                rtype = getattr(r, "Type", 1)
                if rtype == 2:
                    cc.append(addr)
                elif rtype == 3:
                    bcc.append(addr)
                else:
                    to.append(addr)
        return {
            "id": item.EntryID,
            "subject": item.Subject or "",
            "from_": str(item.SenderEmailAddress or ""),
            "to": to,
            "cc": cc,
            "date": str(item.ReceivedTime) if item.ReceivedTime else "",
            "body_text": item.Body or "",
            "body_html": item.HTMLBody or "",
            "has_attachments": item.Attachments.Count > 0 if item.Attachments else False,
            "is_read": not item.UnRead,
            "is_flagged": item.FlagStatus == OL_FLAG_MARKED
            if hasattr(item, "FlagStatus")
            else False,
            "conversation_id": item.ConversationID if hasattr(item, "ConversationID") else "",
            "conversation_topic": item.ConversationTopic if hasattr(item, "ConversationTopic") else "",
        }

    def _draft_to_dict(self, item) -> dict:
        """Convert a draft MailItem to a dict."""
        return {
            "id": item.EntryID,
            "subject": item.Subject or "",
            "to": [r.Address for r in item.Recipients] if item.Recipients else [],
            "body_text": item.Body or "",
            "body_html": item.HTMLBody or "",
            "has_attachments": item.Attachments.Count > 0 if item.Attachments else False,
        }

    def _attachment_to_dict(self, att, index: int) -> dict:
        """Convert an Outlook Attachment to a dict."""
        return {
            "id": str(index),
            "filename": att.FileName or "",
            "size": att.Size if hasattr(att, "Size") else 0,
            "content_type": att.Type if hasattr(att, "Type") else "",
        }

    def _collect_folders(self, parent, results: list[dict]) -> None:
        """Recursively collect all folders under *parent*."""
        for folder in parent.Folders:
            results.append(self._folder_to_dict(folder))
            self._collect_folders(folder, results)

    # ------------------------------------------------------------------
    # Folders / Labels
    # ------------------------------------------------------------------

    async def list_folders(self) -> list[dict]:
        def _sync() -> list[dict]:
            results: list[dict] = []
            root = self._ns.GetDefaultFolder(OL_FOLDER_INBOX).Parent
            self._collect_folders(root, results)
            return results

        return await self._run(_sync)

    async def get_folder(self, folder_id: str) -> dict:
        def _sync() -> dict:
            folder = self._get_folder(folder_id)
            return self._folder_to_dict(folder)

        return await self._run(_sync)

    async def create_folder(self, name: str, parent_id: str | None = None) -> dict:
        def _sync() -> dict:
            if parent_id:
                parent = self._get_folder(parent_id)
            else:
                parent = self._ns.GetDefaultFolder(OL_FOLDER_INBOX).Parent
            new_folder = parent.Folders.Add(name)
            return self._folder_to_dict(new_folder)

        return await self._run(_sync)

    async def rename_folder(self, folder_id: str, new_name: str) -> dict:
        def _sync() -> dict:
            folder = self._get_folder(folder_id)
            folder.Name = new_name
            return self._folder_to_dict(folder)

        return await self._run(_sync)

    async def delete_folder(self, folder_id: str) -> None:
        def _sync() -> None:
            folder = self._get_folder(folder_id)
            folder.Delete()

        await self._run(_sync)

    # ------------------------------------------------------------------
    # Messages
    # ------------------------------------------------------------------

    async def list_messages(
        self, folder_id: str, limit: int = 50, offset: int = 0
    ) -> list[dict]:
        def _sync() -> list[dict]:
            folder = self._get_folder(folder_id)
            items = folder.Items
            items.Sort("[ReceivedTime]", True)
            results: list[dict] = []
            count = items.Count
            start = offset + 1  # COM is 1-indexed
            end = min(offset + limit, count)
            for i in range(start, end + 1):
                try:
                    item = items.Item(i)
                    if item.Class == OL_MAIL_ITEM:
                        results.append(self._mail_to_dict(item))
                except Exception:
                    continue
            return results

        return await self._run(_sync)

    async def get_message(self, message_id: str) -> dict:
        def _sync() -> dict:
            item = self._ns.GetItemFromID(message_id)
            return self._mail_to_dict(item)

        return await self._run(_sync)

    async def get_message_raw(self, message_id: str) -> str:
        def _sync() -> str:
            item = self._ns.GetItemFromID(message_id)
            # COM does not expose raw RFC822; return the best approximation.
            try:
                headers = item.PropertyAccessor.GetProperty(
                    PR_TRANSPORT_MESSAGE_HEADERS
                )
            except Exception:
                headers = ""
            return f"{headers}\n\n{item.Body or ''}"

        return await self._run(_sync)

    async def get_message_headers(self, message_id: str) -> dict:
        def _sync() -> dict:
            item = self._ns.GetItemFromID(message_id)
            try:
                raw_headers: str = item.PropertyAccessor.GetProperty(
                    PR_TRANSPORT_MESSAGE_HEADERS
                )
            except Exception:
                return {}
            headers: dict[str, str] = {}
            current_key: str | None = None
            for line in raw_headers.splitlines():
                if not line:
                    continue
                if line[0] in (" ", "\t") and current_key:
                    # Continuation of previous header
                    headers[current_key] += " " + line.strip()
                elif ":" in line:
                    key, _, value = line.partition(":")
                    current_key = key.strip()
                    headers[current_key] = value.strip()
            return headers

        return await self._run(_sync)

    async def send_message(
        self,
        to: list[str],
        subject: str,
        body: str,
        cc: list[str] | None = None,
        bcc: list[str] | None = None,
        html: bool = False,
    ) -> dict:
        def _sync() -> dict:
            mail = self._outlook.CreateItem(OL_MAIL_ITEM)
            mail.To = "; ".join(to)
            mail.Subject = subject
            if html:
                mail.HTMLBody = body
                mail.BodyFormat = OL_FORMAT_HTML
            else:
                mail.Body = body
                mail.BodyFormat = OL_FORMAT_PLAIN
            if cc:
                mail.CC = "; ".join(cc)
            if bcc:
                mail.BCC = "; ".join(bcc)
            mail.Send()
            return {
                "subject": subject,
                "to": to,
                "cc": cc or [],
                "bcc": bcc or [],
                "status": "sent",
            }

        return await self._run(_sync)

    async def reply_message(
        self, message_id: str, body: str, reply_all: bool = False
    ) -> dict:
        def _sync() -> dict:
            item = self._ns.GetItemFromID(message_id)
            reply = item.ReplyAll() if reply_all else item.Reply()
            reply.Body = body + "\n" + reply.Body
            reply.Send()
            return {
                "original_id": message_id,
                "reply_all": reply_all,
                "status": "sent",
            }

        return await self._run(_sync)

    async def forward_message(
        self, message_id: str, to: list[str], body: str = ""
    ) -> dict:
        def _sync() -> dict:
            item = self._ns.GetItemFromID(message_id)
            fwd = item.Forward()
            fwd.To = "; ".join(to)
            if body:
                fwd.Body = body + "\n" + fwd.Body
            fwd.Send()
            return {
                "original_id": message_id,
                "to": to,
                "status": "sent",
            }

        return await self._run(_sync)

    async def move_message(self, message_id: str, folder_id: str) -> dict:
        def _sync() -> dict:
            item = self._ns.GetItemFromID(message_id)
            target = self._get_folder(folder_id)
            moved = item.Move(target)
            return self._mail_to_dict(moved)

        return await self._run(_sync)

    async def trash_message(self, message_id: str) -> dict:
        def _sync() -> dict:
            item = self._ns.GetItemFromID(message_id)
            result = self._mail_to_dict(item)
            item.Delete()  # Moves to Deleted Items
            result["status"] = "trashed"
            return result

        return await self._run(_sync)

    async def untrash_message(self, message_id: str) -> dict:
        def _sync() -> dict:
            item = self._ns.GetItemFromID(message_id)
            inbox = self._ns.GetDefaultFolder(OL_FOLDER_INBOX)
            moved = item.Move(inbox)
            return self._mail_to_dict(moved)

        return await self._run(_sync)

    async def delete_message(self, message_id: str) -> None:
        def _sync() -> None:
            item = self._ns.GetItemFromID(message_id)
            # First Delete() moves to Deleted Items; if already there, it
            # permanently deletes.  We call Delete() which is the standard
            # Outlook behaviour — a second call from the Deleted Items folder
            # would permanently remove it.
            item.Delete()

        await self._run(_sync)

    # ------------------------------------------------------------------
    # Drafts
    # ------------------------------------------------------------------

    async def list_drafts(self, limit: int = 50) -> list[dict]:
        def _sync() -> list[dict]:
            folder = self._ns.GetDefaultFolder(OL_FOLDER_DRAFTS)
            items = folder.Items
            items.Sort("[CreationTime]", True)
            results: list[dict] = []
            count = min(items.Count, limit)
            for i in range(1, count + 1):
                try:
                    item = items.Item(i)
                    if item.Class == 43:  # olMail
                        results.append(self._draft_to_dict(item))
                except Exception:
                    continue
            return results

        return await self._run(_sync)

    async def get_draft(self, draft_id: str) -> dict:
        def _sync() -> dict:
            item = self._ns.GetItemFromID(draft_id)
            return self._draft_to_dict(item)

        return await self._run(_sync)

    async def create_draft(
        self,
        to: list[str],
        subject: str,
        body: str,
        cc: list[str] | None = None,
        bcc: list[str] | None = None,
        html: bool = False,
    ) -> dict:
        def _sync() -> dict:
            mail = self._outlook.CreateItem(OL_MAIL_ITEM)
            mail.To = "; ".join(to)
            mail.Subject = subject
            if html:
                mail.HTMLBody = body
                mail.BodyFormat = OL_FORMAT_HTML
            else:
                mail.Body = body
                mail.BodyFormat = OL_FORMAT_PLAIN
            if cc:
                mail.CC = "; ".join(cc)
            if bcc:
                mail.BCC = "; ".join(bcc)
            mail.Save()
            return self._draft_to_dict(mail)

        return await self._run(_sync)

    async def update_draft(self, draft_id: str, data: dict) -> dict:
        def _sync() -> dict:
            item = self._ns.GetItemFromID(draft_id)
            if "to" in data:
                item.To = "; ".join(data["to"]) if isinstance(data["to"], list) else data["to"]
            if "subject" in data:
                item.Subject = data["subject"]
            if "body" in data:
                if data.get("html", False):
                    item.HTMLBody = data["body"]
                    item.BodyFormat = OL_FORMAT_HTML
                else:
                    item.Body = data["body"]
                    item.BodyFormat = OL_FORMAT_PLAIN
            if "cc" in data:
                item.CC = "; ".join(data["cc"]) if isinstance(data["cc"], list) else data["cc"]
            if "bcc" in data:
                item.BCC = "; ".join(data["bcc"]) if isinstance(data["bcc"], list) else data["bcc"]
            item.Save()
            return self._draft_to_dict(item)

        return await self._run(_sync)

    async def send_draft(self, draft_id: str) -> dict:
        def _sync() -> dict:
            item = self._ns.GetItemFromID(draft_id)
            result = self._draft_to_dict(item)
            item.Send()
            result["status"] = "sent"
            return result

        return await self._run(_sync)

    async def delete_draft(self, draft_id: str) -> None:
        def _sync() -> None:
            item = self._ns.GetItemFromID(draft_id)
            item.Delete()

        await self._run(_sync)

    # ------------------------------------------------------------------
    # Threads
    # ------------------------------------------------------------------

    async def list_threads(self, limit: int = 50) -> list[dict]:
        def _sync() -> list[dict]:
            inbox = self._ns.GetDefaultFolder(OL_FOLDER_INBOX)
            items = inbox.Items
            items.Sort("[ReceivedTime]", True)
            conversations: dict[str, dict] = {}
            for i in range(1, items.Count + 1):
                if len(conversations) >= limit:
                    break
                try:
                    item = items.Item(i)
                    if item.Class != 43:  # olMail
                        continue
                    conv_id = item.ConversationID if hasattr(item, "ConversationID") else ""
                    topic = item.ConversationTopic if hasattr(item, "ConversationTopic") else ""
                    if not conv_id:
                        continue
                    if conv_id not in conversations:
                        conversations[conv_id] = {
                            "id": conv_id,
                            "subject": topic,
                            "message_count": 0,
                            "last_date": "",
                            "snippet": "",
                        }
                    conversations[conv_id]["message_count"] += 1
                    date_str = str(item.ReceivedTime) if item.ReceivedTime else ""
                    if not conversations[conv_id]["last_date"]:
                        conversations[conv_id]["last_date"] = date_str
                    if not conversations[conv_id]["snippet"]:
                        conversations[conv_id]["snippet"] = (item.Subject or "")[:100]
                except Exception:
                    continue
            return list(conversations.values())[:limit]

        return await self._run(_sync)

    async def get_thread(self, thread_id: str) -> dict:
        def _sync() -> dict:
            inbox = self._ns.GetDefaultFolder(OL_FOLDER_INBOX)
            items = inbox.Items
            restriction = f"@SQL=\"http://schemas.microsoft.com/mapi/proptag/0x00710102\" = '{thread_id}'"
            try:
                filtered = items.Restrict(restriction)
            except Exception:
                # Fall back to iterating and matching ConversationID
                filtered = None

            messages: list[dict] = []
            if filtered and filtered.Count > 0:
                for i in range(1, filtered.Count + 1):
                    try:
                        item = filtered.Item(i)
                        messages.append(self._mail_to_dict(item))
                    except Exception:
                        continue
            else:
                # Brute-force scan
                for i in range(1, items.Count + 1):
                    try:
                        item = items.Item(i)
                        if hasattr(item, "ConversationID") and item.ConversationID == thread_id:
                            messages.append(self._mail_to_dict(item))
                    except Exception:
                        continue

            return {
                "id": thread_id,
                "messages": messages,
                "message_count": len(messages),
            }

        return await self._run(_sync)

    # ------------------------------------------------------------------
    # Attachments
    # ------------------------------------------------------------------

    async def list_attachments(self, message_id: str) -> list[dict]:
        def _sync() -> list[dict]:
            item = self._ns.GetItemFromID(message_id)
            results: list[dict] = []
            if item.Attachments:
                for i in range(1, item.Attachments.Count + 1):
                    att = item.Attachments.Item(i)
                    results.append(self._attachment_to_dict(att, i))
            return results

        return await self._run(_sync)

    async def get_attachment(self, message_id: str, attachment_id: str) -> dict:
        def _sync() -> dict:
            item = self._ns.GetItemFromID(message_id)
            index = int(attachment_id)
            att = item.Attachments.Item(index)
            import tempfile
            import os

            # Save to a temp file to read content bytes
            tmp_path = os.path.join(tempfile.gettempdir(), att.FileName or "attachment")
            att.SaveAsFile(tmp_path)
            try:
                with open(tmp_path, "rb") as f:
                    content = f.read()
            finally:
                try:
                    os.unlink(tmp_path)
                except OSError:
                    pass

            result = self._attachment_to_dict(att, index)
            result["content_base64"] = base64.b64encode(content).decode("ascii")
            return result

        return await self._run(_sync)

    # ------------------------------------------------------------------
    # Search
    # ------------------------------------------------------------------

    async def search_messages(
        self, query: str, folder_id: str | None = None, limit: int = 50
    ) -> list[dict]:
        def _sync() -> list[dict]:
            if folder_id:
                folder = self._get_folder(folder_id)
            else:
                folder = self._ns.GetDefaultFolder(OL_FOLDER_INBOX)

            items = folder.Items
            # Build a DASL restriction for subject or body containing the query
            escaped = query.replace("'", "''")
            restriction = (
                f"@SQL=\"urn:schemas:httpmail:subject\" LIKE '%{escaped}%' OR "
                f"\"urn:schemas:httpmail:textdescription\" LIKE '%{escaped}%'"
            )
            try:
                filtered = items.Restrict(restriction)
            except Exception:
                # Fall back to simple subject filter
                try:
                    filtered = items.Restrict(f"[Subject] = '{escaped}'")
                except Exception:
                    filtered = items

            results: list[dict] = []
            count = min(filtered.Count, limit) if filtered.Count else 0
            for i in range(1, count + 1):
                try:
                    item = filtered.Item(i)
                    if item.Class == OL_MAIL_ITEM:
                        results.append(self._mail_to_dict(item))
                except Exception:
                    continue
            return results

        return await self._run(_sync)

    # ------------------------------------------------------------------
    # Flags
    # ------------------------------------------------------------------

    async def mark_read(self, message_id: str) -> dict:
        def _sync() -> dict:
            item = self._ns.GetItemFromID(message_id)
            item.UnRead = False
            item.Save()
            return self._mail_to_dict(item)

        return await self._run(_sync)

    async def mark_unread(self, message_id: str) -> dict:
        def _sync() -> dict:
            item = self._ns.GetItemFromID(message_id)
            item.UnRead = True
            item.Save()
            return self._mail_to_dict(item)

        return await self._run(_sync)

    async def flag_message(self, message_id: str) -> dict:
        def _sync() -> dict:
            item = self._ns.GetItemFromID(message_id)
            item.FlagStatus = OL_FLAG_MARKED
            item.Save()
            return self._mail_to_dict(item)

        return await self._run(_sync)

    async def unflag_message(self, message_id: str) -> dict:
        def _sync() -> dict:
            item = self._ns.GetItemFromID(message_id)
            item.FlagStatus = OL_NO_FLAG
            item.Save()
            return self._mail_to_dict(item)

        return await self._run(_sync)

    # ------------------------------------------------------------------
    # Rules
    # ------------------------------------------------------------------

    @staticmethod
    def _rule_to_dict(rule, index: int) -> dict:
        """Decompose an Outlook COM rule into canonical criteria/action format."""
        criteria: dict = {}
        action: dict = {}

        # --- Conditions -> criteria ---
        try:
            cond = rule.Conditions
            if hasattr(cond, "Subject") and cond.Subject.Enabled:
                text = list(cond.Subject.Text) if cond.Subject.Text else []
                criteria["subject"] = text[0] if len(text) == 1 else text
            if hasattr(cond, "SenderAddress") and cond.SenderAddress.Enabled:
                addrs = list(cond.SenderAddress.Address) if cond.SenderAddress.Address else []
                criteria["from"] = addrs[0] if len(addrs) == 1 else addrs
            if hasattr(cond, "HasAttachment") and cond.HasAttachment.Enabled:
                criteria["hasAttachment"] = True
        except Exception:
            pass

        # --- Actions -> action ---
        try:
            acts = rule.Actions
            if hasattr(acts, "MoveToFolder") and acts.MoveToFolder.Enabled:
                try:
                    folder_name = acts.MoveToFolder.Folder.Name
                    action["addLabelIds"] = [folder_name]
                except Exception:
                    pass
            if hasattr(acts, "MarkAsRead") and acts.MarkAsRead.Enabled:
                action["removeLabelIds"] = ["UNREAD"]
            if hasattr(acts, "Forward") and acts.Forward.Enabled:
                try:
                    recipients = acts.Forward.Recipients
                    if recipients and recipients.Count > 0:
                        action["forward"] = recipients.Item(1).Address
                except Exception:
                    pass
        except Exception:
            pass

        return {
            "id": str(index),
            "criteria": criteria,
            "action": action,
        }

    async def list_rules(self) -> list[dict]:
        def _sync() -> list[dict]:
            try:
                rules = self._ns.DefaultStore.GetRules()
                results: list[dict] = []
                for i in range(1, rules.Count + 1):
                    rule = rules.Item(i)
                    results.append(OutlookComClient._rule_to_dict(rule, i))
                return results
            except Exception:
                return []

        return await self._run(_sync)

    async def get_rule(self, rule_id: str) -> dict:
        def _sync() -> dict:
            rules = self._ns.DefaultStore.GetRules()
            index = int(rule_id)
            rule = rules.Item(index)
            return OutlookComClient._rule_to_dict(rule, index)

        return await self._run(_sync)

    async def create_rule(self, criteria: dict, action: dict, exceptions: dict | None = None) -> dict:
        def _sync() -> dict:
            rules = self._ns.DefaultStore.GetRules()
            name = criteria.get("name", "MCP Rule")
            rule = rules.Create(name, OL_RULE_RECEIVE)

            # Apply subject condition (set Text before Enabled — Outlook validates on enable)
            if "subject" in criteria:
                subject = criteria["subject"]
                condition = rule.Conditions.Subject
                condition.Text = [subject] if isinstance(subject, str) else subject
                condition.Enabled = True

            # Apply sender condition (set Address before Enabled — Outlook validates on enable)
            sender = criteria.get("from")
            if sender:
                condition = rule.Conditions.SenderAddress
                condition.Address = [sender] if isinstance(sender, str) else sender
                condition.Enabled = True

            # Apply hasAttachment condition
            if criteria.get("hasAttachment"):
                rule.Conditions.HasAttachment.Enabled = True

            # Apply exceptions (Outlook-specific — provider-agnostic callers pass via criteria dict)
            exc = exceptions or criteria.get("exceptions") or {}
            exc_subject = exc.get("subject")
            if exc_subject:
                exc_cond = rule.Exceptions.Subject
                exc_cond.Text = [exc_subject] if isinstance(exc_subject, str) else exc_subject
                exc_cond.Enabled = True
            exc_to_or_cc = exc.get("to_or_cc")
            if exc_to_or_cc:
                exc_cond = rule.Exceptions.RecipientAddress
                exc_cond.Address = [exc_to_or_cc] if isinstance(exc_to_or_cc, str) else exc_to_or_cc
                exc_cond.Enabled = True

            # Apply move-to-folder action (set Folder before Enabled — Outlook validates on enable)
            label_ids = action.get("addLabelIds")
            if label_ids:
                folder = self._get_folder(label_ids[0])
                move_action = rule.Actions.MoveToFolder
                move_action.Folder = folder
                move_action.Enabled = True

            # MarkAsRead is NOT programmatically creatable for new rules via the COM
            # object model — only supported on existing Wizard-created rules.
            # Attempting to set it on a new rule raises AttributeError and blocks Save().

            # Apply forward action
            fwd = action.get("forward")
            if fwd:
                fwd_action = rule.Actions.Forward
                fwd_action.Enabled = True
                fwd_action.Recipients.Add(fwd)
                fwd_action.Recipients.ResolveAll()

            rules.Save()
            return OutlookComClient._rule_to_dict(rule, rules.Count)

        return await self._run(_sync)

    async def delete_rule(self, rule_id: str) -> None:
        def _sync() -> None:
            rules = self._ns.DefaultStore.GetRules()
            index = int(rule_id)
            rules.Remove(index)
            rules.Save()

        await self._run(_sync)

    # ------------------------------------------------------------------
    # Settings
    # ------------------------------------------------------------------

    async def get_vacation_settings(self) -> dict:
        raise NotImplementedError(
            "Vacation / out-of-office settings are not accessible via Outlook COM automation. "
            "Use Exchange Web Services (EWS) or Microsoft Graph API instead."
        )

    async def update_vacation_settings(self, settings: dict) -> dict:
        raise NotImplementedError(
            "Vacation / out-of-office settings are not accessible via Outlook COM automation. "
            "Use Exchange Web Services (EWS) or Microsoft Graph API instead."
        )

    async def get_profile(self) -> dict:
        def _sync() -> dict:
            accounts = self._ns.Accounts
            if accounts.Count == 0:
                return {"error": "No accounts configured in Outlook"}
            account = accounts.Item(1)
            return {
                "display_name": account.DisplayName if hasattr(account, "DisplayName") else "",
                "email": account.SmtpAddress if hasattr(account, "SmtpAddress") else "",
                "account_type": str(account.AccountType) if hasattr(account, "AccountType") else "",
                "username": account.UserName if hasattr(account, "UserName") else "",
            }

        return await self._run(_sync)
