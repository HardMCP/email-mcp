"""Outlook Email client via COM automation (Windows only).

Uses pywin32 (win32com.client) to drive a locally-running Outlook instance over
COM.  All COM calls are marshalled onto a single STA thread so that Outlook's
apartment-threading requirements are met.

Key Outlook VBA / COM references
---------------------------------
Application:      https://learn.microsoft.com/en-us/office/vba/api/outlook.application
NameSpace (MAPI): https://learn.microsoft.com/en-us/office/vba/api/outlook.namespace
MAPIFolder:       https://learn.microsoft.com/en-us/office/vba/api/outlook.mapifolder
MailItem:         https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem
Items collection: https://learn.microsoft.com/en-us/office/vba/api/outlook.items
Rules object model overview:
  https://learn.microsoft.com/en-us/office/vba/outlook/how-to/rules/managing-rules-in-the-outlook-object-model
"""

from __future__ import annotations

import asyncio
import base64
from concurrent.futures import ThreadPoolExecutor

from hardmcp.client import BaseClient
from hardmcp.config import ProviderConfig
from mcp_email.client import EmailClient


# OlDefaultFolders — https://learn.microsoft.com/en-us/office/vba/api/outlook.oldefaultfolders
OL_FOLDER_INBOX = 6    # olFolderInbox
OL_FOLDER_DRAFTS = 16  # olFolderDrafts
OL_FOLDER_SENT = 5     # olFolderSentMail
OL_FOLDER_DELETED = 3  # olFolderDeletedItems
OL_FOLDER_JUNK = 23    # olFolderJunk

# OlRuleType — https://learn.microsoft.com/en-us/office/vba/api/outlook.olruletype
OL_RULE_RECEIVE = 1  # olRuleReceive
OL_RULE_SEND = 2     # olRuleSend

# OlObjectClass — https://learn.microsoft.com/en-us/office/vba/api/outlook.olobjectclass
OL_MAIL_ITEM = 43  # olMail

# OlFlagStatus — https://learn.microsoft.com/en-us/office/vba/api/outlook.olflagstatus
OL_NO_FLAG = 0     # olNoFlag
OL_FLAG_MARKED = 2  # olFlagMarked

# OlBodyFormat — https://learn.microsoft.com/en-us/office/vba/api/outlook.olbodyformat
OL_FORMAT_HTML = 2   # olFormatHTML
OL_FORMAT_PLAIN = 1  # olFormatPlain

# OlAttachmentType — https://learn.microsoft.com/en-us/office/vba/api/outlook.olattachmenttype
OL_ATTACHMENT_BY_VALUE = 1      # olByValue  — ordinary file attachment
OL_ATTACHMENT_BY_REFERENCE = 4  # olByReference — shortcut/link
OL_ATTACHMENT_EMBEDDED = 5      # olEmbeddeditem — embedded message
OL_ATTACHMENT_OLE = 6           # olOLE — embedded OLE object

# OlMailRecipientType — https://learn.microsoft.com/en-us/office/vba/api/outlook.olmailrecipienttype
OL_RECIPIENT_TO = 1   # olTo
OL_RECIPIENT_CC = 2   # olCC
OL_RECIPIENT_BCC = 3  # olBCC

# MAPI named property tag for raw transport headers (PT_UNICODE, 0x007D)
# https://learn.microsoft.com/en-us/office/client-developer/outlook/mapi/pidtagtransportmessageheaders-canonical-property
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
        """Initialize the COM apartment and connect to a running Outlook instance.

        Uses gencache.EnsureDispatch (early binding) so pywin32 generates full
        type information from the Outlook type library.  Early binding is required
        for properties like AddressRuleCondition.Address whose setters pywin32
        cannot resolve through IDispatch late binding alone.

        Falls back to late-binding Dispatch if EnsureDispatch fails (e.g. stale
        gen_py cache — delete %LOCALAPPDATA%\\Temp\\gen_py to force regeneration).

        pythoncom.CoInitialize:
          https://learn.microsoft.com/en-us/windows/win32/api/objbase/nf-objbase-coinitialize
        gencache.EnsureDispatch:
          https://timgolden.me.uk/python/win32_how_do_i/generate-a-static-com-proxy.html
        """
        import pythoncom
        import win32com.client
        import win32com.client.gencache

        pythoncom.CoInitialize()
        try:
            self._outlook = win32com.client.gencache.EnsureDispatch("Outlook.Application")
        except Exception:
            # Stale gen_py cache or type library not registered — fall back to
            # late binding.  Most operations work; AddressRuleCondition.Address
            # setter may fail (rules with sender conditions won't be creatable).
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
        """Convert an Outlook MAPIFolder COM object to a plain dict.

        MAPIFolder: https://learn.microsoft.com/en-us/office/vba/api/outlook.mapifolder
        Properties used: EntryID, Name, UnReadItemCount, Items.Count
        """
        return {
            "id": folder.EntryID,
            "name": folder.Name,
            "unread_count": folder.UnReadItemCount,
            "total_count": folder.Items.Count,
        }

    @staticmethod
    def _resolve_recipient(r) -> str:
        """Resolve a Recipient COM object to an SMTP address string.

        For Exchange recipients (AddressEntry.Type == "EX") we follow the
        AddressEntry → ExchangeUser → PrimarySmtpAddress chain.  For plain
        SMTP recipients we return AddressEntry.Address directly.  Falls back
        to Recipient.Name then Recipient.Address on any failure.

        Recipient:    https://learn.microsoft.com/en-us/office/vba/api/outlook.recipient
        AddressEntry: https://learn.microsoft.com/en-us/office/vba/api/outlook.addressentry
          .Type values: "EX" = Exchange, "SMTP" = Internet SMTP
        ExchangeUser: https://learn.microsoft.com/en-us/office/vba/api/outlook.exchangeuser
          .PrimarySmtpAddress — the routable SMTP address for an Exchange mailbox
        """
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
        """Convert an Outlook MailItem COM object to a plain dict.

        MailItem:          https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem
        OlMailRecipientType (Recipient.Type):
          https://learn.microsoft.com/en-us/office/vba/api/outlook.olmailrecipienttype
          1 = olTo, 2 = olCC, 3 = olBCC
        OlFlagStatus (FlagStatus):
          https://learn.microsoft.com/en-us/office/vba/api/outlook.olflagstatus
          0 = olNoFlag, 2 = olFlagMarked
        """
        to, cc, bcc = [], [], []
        if item.Recipients:
            for r in item.Recipients:
                addr = OutlookComClient._resolve_recipient(r)
                rtype = getattr(r, "Type", OL_RECIPIENT_TO)
                if rtype == OL_RECIPIENT_CC:
                    cc.append(addr)
                elif rtype == OL_RECIPIENT_BCC:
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
        """Convert a draft MailItem COM object to a plain dict.

        Same object type as a sent/received message; no ReceivedTime or
        ConversationID on unsent items.
        MailItem: https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem
        """
        return {
            "id": item.EntryID,
            "subject": item.Subject or "",
            "to": [r.Address for r in item.Recipients] if item.Recipients else [],
            "body_text": item.Body or "",
            "body_html": item.HTMLBody or "",
            "has_attachments": item.Attachments.Count > 0 if item.Attachments else False,
        }

    def _attachment_to_dict(self, att, index: int) -> dict:
        """Convert an Outlook Attachment COM object to a plain dict.

        Attachment:      https://learn.microsoft.com/en-us/office/vba/api/outlook.attachment
        OlAttachmentType (att.Type):
          https://learn.microsoft.com/en-us/office/vba/api/outlook.olattachmenttype
          1 = olByValue (file), 4 = olByReference (link),
          5 = olEmbeddeditem (embedded message), 6 = olOLE

        Note: ``attachment_type`` is an OlAttachmentType integer, NOT a MIME
        content-type string.  Use Attachment.FileName extension to infer MIME type.
        """
        return {
            "id": str(index),
            "filename": att.FileName or "",
            "size": att.Size if hasattr(att, "Size") else 0,
            "attachment_type": att.Type if hasattr(att, "Type") else 0,
        }

    def _collect_folders(self, parent, results: list[dict]) -> None:
        """Recursively collect all MAPIFolder objects under *parent* into *results*.

        Folders collection: https://learn.microsoft.com/en-us/office/vba/api/outlook.folders
        """
        for folder in parent.Folders:
            results.append(self._folder_to_dict(folder))
            self._collect_folders(folder, results)

    # ------------------------------------------------------------------
    # Folders / Labels
    # ------------------------------------------------------------------

    async def list_folders(self) -> list[dict]:
        """Return all folders in the mailbox as a flat list (recursive).

        Walks the entire folder tree starting from the mailbox root
        (NameSpace.GetDefaultFolder(olFolderInbox).Parent).

        NameSpace.GetDefaultFolder: https://learn.microsoft.com/en-us/office/vba/api/outlook.namespace.getdefaultfolder
        MAPIFolder.Parent:          https://learn.microsoft.com/en-us/office/vba/api/outlook.mapifolder.parent
        Folders collection:         https://learn.microsoft.com/en-us/office/vba/api/outlook.folders
        """
        def _sync() -> list[dict]:
            results: list[dict] = []
            root = self._ns.GetDefaultFolder(OL_FOLDER_INBOX).Parent
            self._collect_folders(root, results)
            return results

        return await self._run(_sync)

    async def get_folder(self, folder_id: str) -> dict:
        """Return metadata for a single folder by name or EntryID.

        NameSpace.GetDefaultFolder: https://learn.microsoft.com/en-us/office/vba/api/outlook.namespace.getdefaultfolder
        MAPIFolder:                 https://learn.microsoft.com/en-us/office/vba/api/outlook.mapifolder
        """
        def _sync() -> dict:
            folder = self._get_folder(folder_id)
            return self._folder_to_dict(folder)

        return await self._run(_sync)

    async def create_folder(self, name: str, parent_id: str | None = None) -> dict:
        """Create a new folder.  Defaults to a child of the mailbox root.

        Pass ``parent_id`` (name or EntryID) to nest under a specific folder,
        e.g. ``parent_id="INBOX"`` to create under the Inbox.

        Folders.Add: https://learn.microsoft.com/en-us/office/vba/api/outlook.folders.add
        """
        def _sync() -> dict:
            if parent_id:
                parent = self._get_folder(parent_id)
            else:
                parent = self._ns.GetDefaultFolder(OL_FOLDER_INBOX).Parent
            new_folder = parent.Folders.Add(name)
            return self._folder_to_dict(new_folder)

        return await self._run(_sync)

    async def rename_folder(self, folder_id: str, new_name: str) -> dict:
        """Rename a folder by setting MAPIFolder.Name.

        MAPIFolder.Name: https://learn.microsoft.com/en-us/office/vba/api/outlook.mapifolder.name
        """
        def _sync() -> dict:
            folder = self._get_folder(folder_id)
            folder.Name = new_name
            return self._folder_to_dict(folder)

        return await self._run(_sync)

    async def delete_folder(self, folder_id: str) -> None:
        """Delete a folder (moves to Deleted Items).

        MAPIFolder.Delete: https://learn.microsoft.com/en-us/office/vba/api/outlook.mapifolder.delete
        """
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
        """Return messages from a folder sorted by ReceivedTime descending.

        Skips non-MailItem entries (calendar, contacts, etc.) by checking
        MailItem.Class == olMail (43).  The Items collection is 1-indexed.

        Items collection: https://learn.microsoft.com/en-us/office/vba/api/outlook.items
        Items.Sort:       https://learn.microsoft.com/en-us/office/vba/api/outlook.items.sort
        OlObjectClass:    https://learn.microsoft.com/en-us/office/vba/api/outlook.olobjectclass
        """
        def _sync() -> list[dict]:
            folder = self._get_folder(folder_id)
            items = folder.Items
            items.Sort("[ReceivedTime]", True)
            results: list[dict] = []
            count = items.Count
            start = offset + 1  # COM collections are 1-indexed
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
        """Return a single message by its EntryID.

        NameSpace.GetItemFromID: https://learn.microsoft.com/en-us/office/vba/api/outlook.namespace.getitemfromid
        MailItem:                https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem
        """
        def _sync() -> dict:
            item = self._ns.GetItemFromID(message_id)
            return self._mail_to_dict(item)

        return await self._run(_sync)

    async def get_message_raw(self, message_id: str) -> str:
        """Return the raw RFC 2822 transport headers + plain-text body.

        Outlook COM does not expose a true RFC 2822 message stream.  The
        transport headers are read via PropertyAccessor using the MAPI
        property PR_TRANSPORT_MESSAGE_HEADERS (0x007D, PT_UNICODE).

        PropertyAccessor.GetProperty:
          https://learn.microsoft.com/en-us/office/vba/api/outlook.propertyaccessor.getproperty
        PR_TRANSPORT_MESSAGE_HEADERS canonical property:
          https://learn.microsoft.com/en-us/office/client-developer/outlook/mapi/pidtagtransportmessageheaders-canonical-property
        """
        def _sync() -> str:
            item = self._ns.GetItemFromID(message_id)
            try:
                headers = item.PropertyAccessor.GetProperty(
                    PR_TRANSPORT_MESSAGE_HEADERS
                )
            except Exception:
                headers = ""
            return f"{headers}\n\n{item.Body or ''}"

        return await self._run(_sync)

    async def get_message_headers(self, message_id: str) -> dict:
        """Return parsed RFC 2822 headers as a {name: value} dict.

        Reads PR_TRANSPORT_MESSAGE_HEADERS via PropertyAccessor and parses
        the multi-line header block (RFC 2822 folded headers are unfolded).

        PropertyAccessor.GetProperty:
          https://learn.microsoft.com/en-us/office/vba/api/outlook.propertyaccessor.getproperty
        PR_TRANSPORT_MESSAGE_HEADERS:
          https://learn.microsoft.com/en-us/office/client-developer/outlook/mapi/pidtagtransportmessageheaders-canonical-property
        """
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
                    # Continuation of previous header (RFC 2822 folding)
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
        """Create and immediately send a new message.

        Addresses are semicolon-joined strings as expected by Outlook COM.
        BodyFormat is set explicitly alongside the body to avoid ambiguity
        when both Body and HTMLBody are populated.

        Application.CreateItem: https://learn.microsoft.com/en-us/office/vba/api/outlook.application.createitem
        OlItemType:             https://learn.microsoft.com/en-us/office/vba/api/outlook.olitemtype
        MailItem.Send:          https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.send
        OlBodyFormat:           https://learn.microsoft.com/en-us/office/vba/api/outlook.olbodyformat
        """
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
        """Reply to a message, prepending *body* before the quoted original text.

        MailItem.Reply:    https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.reply
        MailItem.ReplyAll: https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.replyall
        MailItem.Send:     https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.send
        """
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
        """Forward a message to one or more recipients.

        MailItem.Forward: https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.forward
        MailItem.Send:    https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.send
        """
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
        """Move a message to another folder.

        MailItem.Move returns the moved item at its new EntryID (the original
        EntryID is invalidated after the move).

        MailItem.Move: https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.move
        """
        def _sync() -> dict:
            item = self._ns.GetItemFromID(message_id)
            target = self._get_folder(folder_id)
            moved = item.Move(target)
            return self._mail_to_dict(moved)

        return await self._run(_sync)

    async def trash_message(self, message_id: str) -> dict:
        """Move a message to the Deleted Items folder.

        MailItem.Delete moves the item to the Deleted Items folder (it does NOT
        permanently delete unless the item is already in Deleted Items).

        MailItem.Delete: https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.delete
        """
        def _sync() -> dict:
            item = self._ns.GetItemFromID(message_id)
            result = self._mail_to_dict(item)
            item.Delete()
            result["status"] = "trashed"
            return result

        return await self._run(_sync)

    async def untrash_message(self, message_id: str) -> dict:
        """Move a message from Deleted Items back to the Inbox.

        MailItem.Move: https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.move
        """
        def _sync() -> dict:
            item = self._ns.GetItemFromID(message_id)
            inbox = self._ns.GetDefaultFolder(OL_FOLDER_INBOX)
            moved = item.Move(inbox)
            return self._mail_to_dict(moved)

        return await self._run(_sync)

    async def delete_message(self, message_id: str) -> None:
        """Delete a message.

        MailItem.Delete moves to Deleted Items on the first call.  To
        permanently delete, the item must already be in Deleted Items when
        Delete() is called (standard Outlook two-step delete behaviour).

        MailItem.Delete: https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.delete
        """
        def _sync() -> None:
            item = self._ns.GetItemFromID(message_id)
            item.Delete()

        await self._run(_sync)

    # ------------------------------------------------------------------
    # Drafts
    # ------------------------------------------------------------------

    async def list_drafts(self, limit: int = 50) -> list[dict]:
        """Return drafts from the Drafts folder sorted by CreationTime descending.

        NameSpace.GetDefaultFolder(olFolderDrafts):
          https://learn.microsoft.com/en-us/office/vba/api/outlook.namespace.getdefaultfolder
        Items.Sort: https://learn.microsoft.com/en-us/office/vba/api/outlook.items.sort
        """
        def _sync() -> list[dict]:
            folder = self._ns.GetDefaultFolder(OL_FOLDER_DRAFTS)
            items = folder.Items
            items.Sort("[CreationTime]", True)
            results: list[dict] = []
            count = min(items.Count, limit)
            for i in range(1, count + 1):
                try:
                    item = items.Item(i)
                    if item.Class == OL_MAIL_ITEM:
                        results.append(self._draft_to_dict(item))
                except Exception:
                    continue
            return results

        return await self._run(_sync)

    async def get_draft(self, draft_id: str) -> dict:
        """Return a single draft by its EntryID.

        NameSpace.GetItemFromID: https://learn.microsoft.com/en-us/office/vba/api/outlook.namespace.getitemfromid
        """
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
        """Create a new draft (unsent MailItem saved to the Drafts folder).

        Application.CreateItem: https://learn.microsoft.com/en-us/office/vba/api/outlook.application.createitem
        MailItem.Save:          https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.save
        OlBodyFormat:           https://learn.microsoft.com/en-us/office/vba/api/outlook.olbodyformat
        """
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
        """Update fields on an existing draft and save.

        NameSpace.GetItemFromID: https://learn.microsoft.com/en-us/office/vba/api/outlook.namespace.getitemfromid
        MailItem.Save:           https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.save
        """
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
        """Send an existing draft.

        MailItem.Send: https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.send
        """
        def _sync() -> dict:
            item = self._ns.GetItemFromID(draft_id)
            result = self._draft_to_dict(item)
            item.Send()
            result["status"] = "sent"
            return result

        return await self._run(_sync)

    async def delete_draft(self, draft_id: str) -> None:
        """Delete a draft (moves to Deleted Items).

        MailItem.Delete: https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.delete
        """
        def _sync() -> None:
            item = self._ns.GetItemFromID(draft_id)
            item.Delete()

        await self._run(_sync)

    # ------------------------------------------------------------------
    # Threads
    # ------------------------------------------------------------------

    async def list_threads(self, limit: int = 50) -> list[dict]:
        """Return unique conversations from the Inbox, one entry per ConversationID.

        Groups messages by MailItem.ConversationID.  Returns conversations in
        order of the most recent message received.

        MailItem.ConversationID:    https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.conversationid
        MailItem.ConversationTopic: https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.conversationtopic
        """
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
                    if item.Class != OL_MAIL_ITEM:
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
        """Return all messages in a conversation by ConversationID.

        Scans the Inbox iterating every item and matching MailItem.ConversationID.
        A DASL/Restrict approach is not used because there is no standard MAPI
        property that can be compared directly to the string ConversationID
        returned by MailItem.ConversationID — PR_CONVERSATION_INDEX (0x0071,
        PT_BINARY) is a sort-key, not an identifier.

        MailItem.ConversationID: https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.conversationid
        Items.Restrict (DASL):   https://learn.microsoft.com/en-us/office/vba/api/outlook.items.restrict
        """
        def _sync() -> dict:
            inbox = self._ns.GetDefaultFolder(OL_FOLDER_INBOX)
            items = inbox.Items
            messages: list[dict] = []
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
        """Return all attachments on a message.

        Attachments collection is 1-indexed.  ``attachment_id`` in the
        returned dicts is the 1-based index string (not an EntryID).

        Attachments: https://learn.microsoft.com/en-us/office/vba/api/outlook.attachments
        Attachment:  https://learn.microsoft.com/en-us/office/vba/api/outlook.attachment
        """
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
        """Return attachment metadata and base64-encoded content.

        ``attachment_id`` is the 1-based index string from list_attachments.
        The attachment is saved to a temp file via Attachment.SaveAsFile and
        then read back; the temp file is always deleted afterwards.

        Attachment.SaveAsFile: https://learn.microsoft.com/en-us/office/vba/api/outlook.attachment.saveasfile
        OlAttachmentType (attachment_type field):
          https://learn.microsoft.com/en-us/office/vba/api/outlook.olattachmenttype
        """
        def _sync() -> dict:
            import os
            import tempfile

            item = self._ns.GetItemFromID(message_id)
            index = int(attachment_id)
            att = item.Attachments.Item(index)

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
        """Search messages in a folder by subject or body using a DASL restriction.

        Primary filter uses DASL @SQL syntax against httpmail subject and body
        schemas.  Falls back to a simple DAV [Subject] = filter, then to the
        full item set if both fail.

        Items.Restrict:   https://learn.microsoft.com/en-us/office/vba/api/outlook.items.restrict
        DASL filter reference:
          https://learn.microsoft.com/en-us/office/client-developer/outlook/pia/filtering-items-using-query-keywords
        """
        def _sync() -> list[dict]:
            if folder_id:
                folder = self._get_folder(folder_id)
            else:
                folder = self._ns.GetDefaultFolder(OL_FOLDER_INBOX)

            items = folder.Items
            escaped = query.replace("'", "''")
            restriction = (
                f"@SQL=\"urn:schemas:httpmail:subject\" LIKE '%{escaped}%' OR "
                f"\"urn:schemas:httpmail:textdescription\" LIKE '%{escaped}%'"
            )
            try:
                filtered = items.Restrict(restriction)
            except Exception:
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
        """Mark a message as read (MailItem.UnRead = False).

        MailItem.UnRead: https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.unread
        MailItem.Save:   https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.save
        """
        def _sync() -> dict:
            item = self._ns.GetItemFromID(message_id)
            item.UnRead = False
            item.Save()
            return self._mail_to_dict(item)

        return await self._run(_sync)

    async def mark_unread(self, message_id: str) -> dict:
        """Mark a message as unread (MailItem.UnRead = True).

        MailItem.UnRead: https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.unread
        MailItem.Save:   https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.save
        """
        def _sync() -> dict:
            item = self._ns.GetItemFromID(message_id)
            item.UnRead = True
            item.Save()
            return self._mail_to_dict(item)

        return await self._run(_sync)

    async def flag_message(self, message_id: str) -> dict:
        """Flag a message for follow-up (FlagStatus = olFlagMarked = 2).

        MailItem.FlagStatus: https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.flagstatus
        OlFlagStatus:        https://learn.microsoft.com/en-us/office/vba/api/outlook.olflagstatus
        MailItem.Save:       https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.save
        """
        def _sync() -> dict:
            item = self._ns.GetItemFromID(message_id)
            item.FlagStatus = OL_FLAG_MARKED
            item.Save()
            return self._mail_to_dict(item)

        return await self._run(_sync)

    async def unflag_message(self, message_id: str) -> dict:
        """Remove the follow-up flag from a message (FlagStatus = olNoFlag = 0).

        MailItem.FlagStatus: https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.flagstatus
        OlFlagStatus:        https://learn.microsoft.com/en-us/office/vba/api/outlook.olflagstatus
        MailItem.Save:       https://learn.microsoft.com/en-us/office/vba/api/outlook.mailitem.save
        """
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
        """Decompose an Outlook COM Rule object into canonical criteria/action format.

        Rule:           https://learn.microsoft.com/en-us/office/vba/api/outlook.rule
        RuleConditions: https://learn.microsoft.com/en-us/office/vba/api/outlook.ruleconditions
        RuleActions:    https://learn.microsoft.com/en-us/office/vba/api/outlook.ruleactions
        """
        criteria: dict = {}
        action: dict = {}

        # --- Conditions -> criteria ---
        # TextRuleCondition (Subject):
        #   https://learn.microsoft.com/en-us/office/vba/api/outlook.textrulecondition
        # AddressRuleCondition (SenderAddress — client-only, Address array):
        #   https://learn.microsoft.com/en-us/office/vba/api/outlook.addressrulecondition
        # ToOrFromRuleCondition (From — server-side, Recipients collection):
        #   https://learn.microsoft.com/en-us/office/vba/api/outlook.toorfromrulecondition
        try:
            cond = rule.Conditions
            if hasattr(cond, "Subject") and cond.Subject.Enabled:
                text = list(cond.Subject.Text) if cond.Subject.Text else []
                criteria["subject"] = text[0] if len(text) == 1 else text
            # Emit whichever sender condition is active.
            # SenderAddress uses AddressRuleCondition.Address (array of strings).
            # From uses ToOrFromRuleCondition.Recipients (Recipients collection).
            if hasattr(cond, "SenderAddress") and cond.SenderAddress.Enabled:
                addrs = list(cond.SenderAddress.Address) if cond.SenderAddress.Address else []
                criteria["from"] = addrs[0] if len(addrs) == 1 else addrs
            elif hasattr(cond, "From") and cond.From.Enabled:
                recips = cond.From.Recipients
                addrs = [recips.Item(i).Address for i in range(1, recips.Count + 1)]
                criteria["from"] = addrs[0] if len(addrs) == 1 else addrs
            if hasattr(cond, "HasAttachment") and cond.HasAttachment.Enabled:
                criteria["hasAttachment"] = True
        except Exception:
            pass

        # --- Actions -> action ---
        # MoveOrCopyRuleAction (MoveToFolder):
        #   https://learn.microsoft.com/en-us/office/vba/api/outlook.moveorcopyruleaction
        # SendRuleAction (Forward):
        #   https://learn.microsoft.com/en-us/office/vba/api/outlook.sendruleaction
        # RuleActions.MarkAsRead — supported for enumeration only; not programmatically
        # creatable on new rules:
        #   https://learn.microsoft.com/en-us/office/vba/outlook/how-to/rules/specifying-rule-actions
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
        """Return all receive rules defined in the default mail store.

        Store.GetRules: https://learn.microsoft.com/en-us/office/vba/api/outlook.store.getrules
        Rules object:   https://learn.microsoft.com/en-us/office/vba/api/outlook.rules
        Rules.Item:     https://learn.microsoft.com/en-us/office/vba/api/outlook.rules.item
        Note: Rules.Item is 1-indexed.
        """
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
        """Return a single rule by its 1-based index.

        Store.GetRules: https://learn.microsoft.com/en-us/office/vba/api/outlook.store.getrules
        Rules.Item:     https://learn.microsoft.com/en-us/office/vba/api/outlook.rules.item
        """
        def _sync() -> dict:
            rules = self._ns.DefaultStore.GetRules()
            index = int(rule_id)
            rule = rules.Item(index)
            return OutlookComClient._rule_to_dict(rule, index)

        return await self._run(_sync)

    async def create_rule(self, criteria: dict, action: dict, exceptions: dict | None = None) -> dict:
        """Create a new receive rule and save it to the default store.

        Values MUST be set on each condition/action object before .Enabled is
        set to True — Outlook validates the object on enable and raises COM
        exception 4096 ("condition cannot be enabled") if the value is empty.

        Sender condition strategy
        -------------------------
        Two overlapping conditions exist for matching senders by email address:

        - RuleConditions.SenderAddress (AddressRuleCondition, client-only)
          Matches SMTP addresses directly; evaluated on the Outlook client.
          May be blocked when Exchange AllowClientRules policy is False.
          https://learn.microsoft.com/en-us/office/vba/api/outlook.ruleconditions.senderaddress

        - RuleConditions.From (ToOrFromRuleCondition, server-side)
          Matches address-book entries; evaluated by Exchange server.
          Uses Recipients collection (Recipients.Add + ResolveAll), NOT an Address array.
          https://learn.microsoft.com/en-us/office/vba/api/outlook.ruleconditions.from
          https://learn.microsoft.com/en-us/office/vba/api/outlook.toorfromrulecondition

        We use From only (server-side). SenderAddress (client-only) is blocked by
        Exchange AllowClientRules=False and attempting it leaves the condition in a
        partially-enabled state that prevents From from being enabled afterwards.
        Crucially, From is ToOrFromRuleCondition (Recipients), not AddressRuleCondition
        (Address) — using .Address on it is silently ignored, producing an empty condition
        that Outlook rejects when Enabled is set.

        Exception conditions
        --------------------
        RuleConditions.Subject (TextRuleCondition) — applied to Exceptions:
          https://learn.microsoft.com/en-us/office/vba/api/outlook.textrulecondition
        RuleConditions.RecipientAddress (AddressRuleCondition) — applied to Exceptions:
          https://learn.microsoft.com/en-us/office/vba/api/outlook.ruleconditions.recipientaddress
          Matches any recipient field (TO/CC/BCC).

        Actions
        -------
        MoveOrCopyRuleAction (MoveToFolder):
          https://learn.microsoft.com/en-us/office/vba/api/outlook.moveorcopyruleaction
        SendRuleAction (Forward):
          https://learn.microsoft.com/en-us/office/vba/api/outlook.sendruleaction
        MarkAsRead — NOT programmatically creatable for new rules (enumerable only
        on existing Wizard-created rules):
          https://learn.microsoft.com/en-us/office/vba/outlook/how-to/rules/specifying-rule-actions

        Rules.Create: https://learn.microsoft.com/en-us/office/vba/api/outlook.rules.create
        Rules.Save:   https://learn.microsoft.com/en-us/office/vba/api/outlook.rules.save
        OlRuleType:   https://learn.microsoft.com/en-us/office/vba/api/outlook.olruletype
        """
        def _sync() -> dict:
            rules = self._ns.DefaultStore.GetRules()
            name = criteria.get("name", "MCP Rule")
            rule = rules.Create(name, OL_RULE_RECEIVE)

            # Subject condition — TextRuleCondition
            if "subject" in criteria:
                subject = criteria["subject"]
                condition = rule.Conditions.Subject
                condition.Text = [subject] if isinstance(subject, str) else subject
                condition.Enabled = True

            # Sender condition — From is ToOrFromRuleCondition; add via Recipients collection.
            # SenderAddress (AddressRuleCondition) is client-only and blocked by Exchange
            # AllowClientRules=False; attempting it and catching leaves a partially-enabled
            # state that conflicts with From. Use From exclusively (server-side).
            sender = criteria.get("from")
            if sender:
                sender_list = [sender] if isinstance(sender, str) else sender
                condition = rule.Conditions.From  # ToOrFromRuleCondition
                for addr in sender_list:
                    condition.Recipients.Add(addr)
                resolved = condition.Recipients.ResolveAll()
                recip_states = [
                    (condition.Recipients.Item(i).Name,
                     condition.Recipients.Item(i).Address,
                     condition.Recipients.Item(i).Resolved)
                    for i in range(1, condition.Recipients.Count + 1)
                ]
                _cond_names = [
                    "Account", "AnyCategory", "Body", "BodyOrSubject", "Category",
                    "CC", "FormName", "From", "FromAnyRSSFeed", "FromRSSFeed",
                    "HasAttachment", "Importance", "MeetingInviteOrUpdate",
                    "MessageHeader", "NotTo", "OnlyToMe", "RecipientAddress",
                    "SenderAddress", "SenderInAddressList", "SentTo", "Subject",
                    "To", "ToOrCc",
                ]
                _enabled_conds = []
                for _cn in _cond_names:
                    try:
                        if getattr(rule.Conditions, _cn).Enabled:
                            _enabled_conds.append(_cn)
                    except Exception:
                        pass
                try:
                    condition.Enabled = True
                except Exception as _ce:
                    raise Exception(
                        f"From.Enabled=True failed: {_ce}. "
                        f"ResolveAll={resolved}, recipients={recip_states}, "
                        f"already_enabled_conditions={_enabled_conds}"
                    ) from _ce

            # HasAttachment condition
            if criteria.get("hasAttachment"):
                rule.Conditions.HasAttachment.Enabled = True

            # Exception conditions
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

            # DEBUG: enumerate which actions are already enabled on the freshly-created rule
            _pre_enabled = []
            for _aname in ["AssignToCategory", "CC", "ClearCategories", "CopyToFolder",
                            "Delete", "DeletePermanently", "DesktopAlert", "Forward",
                            "ForwardAsAttachment", "MarkAsRead", "MarkAsTask",
                            "MoveToFolder", "NewItemAlert", "PlaySound", "Redirect", "Stop"]:
                try:
                    if getattr(rule.Actions, _aname).Enabled:
                        _pre_enabled.append(_aname)
                except Exception:
                    pass

            # MoveToFolder action — Enabled must be set before Folder (per VBA docs).
            # https://learn.microsoft.com/en-us/office/vba/api/outlook.moveorcopyruleaction
            label_ids = action.get("addLabelIds")
            if label_ids:
                folder = self._get_folder(label_ids[0])
                move_action = rule.Actions.MoveToFolder
                try:
                    move_action.Enabled = True
                    move_action.Folder = folder
                except Exception as _e:
                    raise Exception(
                        f"MoveToFolder.Enabled=True failed: {_e}. "
                        f"Pre-existing enabled actions on new rule: {_pre_enabled}"
                    ) from _e

            # Forward action — Enabled before Recipients (consistent with MoveToFolder pattern)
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
        """Delete a rule by its 1-based index and save.

        Rules.Remove: https://learn.microsoft.com/en-us/office/vba/api/outlook.rules.remove
        Rules.Save:   https://learn.microsoft.com/en-us/office/vba/api/outlook.rules.save
        """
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
        """Return display name and email for the primary Outlook account.

        NameSpace.Accounts: https://learn.microsoft.com/en-us/office/vba/api/outlook.namespace.accounts
        Account object:     https://learn.microsoft.com/en-us/office/vba/api/outlook.account
        Account.AccountType values (OlAccountType):
          https://learn.microsoft.com/en-us/office/vba/api/outlook.olaccounttype
        """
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
