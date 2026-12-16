"""Classic Outlook backend using the Outlook Object Model over COM (Windows only).

Design notes
- Every COM call happens on ONE dedicated thread (see `server.ComThread`), which
  calls CoInitialize. COM objects must never cross threads.
- Listing uses Folder.GetTable(): it reads MAPI properties without opening each
  item, which is orders of magnitude faster than iterating Folder.Items.
- Dates are read sorted newest-first and filtered in Python. This avoids DASL
  date literals, whose accepted format depends on the Windows locale.
- Nothing here modifies the mailbox: no Save/Move/Delete/Send calls.
"""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Iterable

from .backend import OutlookError, matches_keywords, safe_filename, unique_path
from .config import Settings, is_excluded_name
from .models import AttachmentInfo, FolderInfo, MessageDetail, MessageSummary

try:  # pragma: no cover - Windows only
    import pywintypes
    import win32com.client
except ImportError:  # pragma: no cover
    win32com = None  # type: ignore[assignment]
    pywintypes = None  # type: ignore[assignment]

# Outlook enums
OL_MAIL_ITEM = 0
OL_FOLDER_DELETED = 3
OL_FOLDER_OUTBOX = 4
OL_FOLDER_SENT = 5
OL_FOLDER_DRAFTS = 16
OL_FOLDER_JUNK = 23
OL_TO, OL_CC = 1, 2

PR_INTERNET_MESSAGE_ID = "http://schemas.microsoft.com/mapi/proptag/0x1035001F"
PR_SENDER_SMTP = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F"
PR_HASATTACH = "urn:schemas:httpmail:hasattachment"
PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001F"
PR_ATTACH_CONTENT_ID = "http://schemas.microsoft.com/mapi/proptag/0x3712001F"
PR_ATTACHMENT_HIDDEN = "http://schemas.microsoft.com/mapi/proptag/0x7FFE000B"

# Table columns, in GetArray order. DASL names avoid the Object Model Guard prompt
# that built-in address properties can trigger.
COLUMNS = [
    "EntryID",
    "Subject",
    "ReceivedTime",
    "SentOn",
    "SenderName",
    PR_SENDER_SMTP,
    "SenderEmailAddress",
    "To",
    "CC",
    "MessageClass",
    PR_HASATTACH,
    PR_INTERNET_MESSAGE_ID,
]


def _dt(value) -> datetime | None:
    """COM date -> naive local datetime (pywin32 tags local times as UTC; drop tz)."""
    if value is None or not hasattr(value, "year"):
        return None
    if value.year >= 4500:  # Outlook's "None" date (1/1/4501)
        return None
    return datetime(value.year, value.month, value.day, value.hour, value.minute, value.second)


def _s(value) -> str:
    return "" if value is None else str(value)


def _quote(s: str) -> str:
    return s.replace("'", "''")


class ComBackend:  # pragma: no cover - requires Windows + Outlook
    def __init__(self, settings: Settings):
        if win32com is None:
            raise OutlookError("pywin32 is not installed. The COM backend only works on Windows.")
        self.settings = settings
        self._app = None
        self._ns = None
        self._my_addresses: set[str] | None = None
        self._folder_objs: dict[str, object] = {}  # entry_id -> Folder COM object

    # ---- connection -------------------------------------------------------
    @property
    def ns(self):
        if self._ns is None:
            self._connect()
        return self._ns

    def _connect(self):
        try:
            try:
                app = win32com.client.GetActiveObject("Outlook.Application")
            except pywintypes.com_error:
                app = win32com.client.Dispatch("Outlook.Application")
            ns = app.GetNamespace("MAPI")
            ns.Logon("", "", False, False)  # no-op if a profile is already loaded
        except pywintypes.com_error as e:
            raise OutlookError(
                "Could not connect to Classic Outlook. Make sure Classic Outlook (not 'New Outlook') is "
                "installed and running, and that Claude and Outlook run at the same privilege level "
                f"(both normal, or both 'Run as administrator'). Details: {e}"
            ) from e
        self._app, self._ns = app, ns

    def my_addresses(self) -> set[str]:
        if self._my_addresses is None:
            addrs: set[str] = set()
            try:
                for acc in self.ns.Accounts:
                    if acc.SmtpAddress:
                        addrs.add(str(acc.SmtpAddress).lower())
            except pywintypes.com_error:
                pass
            try:
                cu = self.ns.CurrentUser.AddressEntry
                ex = cu.GetExchangeUser()
                if ex is not None and ex.PrimarySmtpAddress:
                    addrs.add(str(ex.PrimarySmtpAddress).lower())
            except (pywintypes.com_error, AttributeError):  # not an Exchange user
                pass
            self._my_addresses = addrs
        return self._my_addresses

    # ---- status -----------------------------------------------------------
    def status(self) -> dict:
        ns = self.ns
        stores = []
        for st in ns.Stores:
            try:
                stores.append({"name": _s(st.DisplayName), "type": int(st.ExchangeStoreType)})
            except pywintypes.com_error:
                stores.append({"name": _s(st.DisplayName)})
        try:
            profile = _s(ns.CurrentProfileName)
        except pywintypes.com_error:
            profile = ""
        return {
            "connected": True,
            "backend": "com",
            "outlook_version": _s(self._app.Version),
            "profile": profile,
            "my_addresses": sorted(self.my_addresses()),
            "stores": stores,
        }

    # ---- folders ----------------------------------------------------------
    def list_folders(self) -> list[FolderInfo]:
        excluded_names = self.settings.exclude_folders
        out: list[FolderInfo] = []
        self._folder_objs.clear()
        for store in self.ns.Stores:
            store_name = _s(store.DisplayName)
            special: dict[str, str] = {}
            for kind in (OL_FOLDER_SENT, OL_FOLDER_DELETED, OL_FOLDER_JUNK, OL_FOLDER_DRAFTS, OL_FOLDER_OUTBOX):
                try:
                    special[_s(store.GetDefaultFolder(kind).EntryID)] = "sent" if kind == OL_FOLDER_SENT else "skip"
                except pywintypes.com_error:
                    pass  # store has no such folder (e.g. PST archive)
            try:
                root = store.GetRootFolder()
            except pywintypes.com_error:
                continue
            self._walk(root, store_name, special, excluded_names, False, out)
        return out

    def _walk(self, folder, store_name, special, excluded_names, parent_excluded, out):
        for sub in folder.Folders:
            try:
                entry_id = _s(sub.EntryID)
                name = _s(sub.Name)
                kind = special.get(entry_id)
                excluded = parent_excluded or kind == "skip" or is_excluded_name(name, excluded_names)
                if int(sub.DefaultItemType) == OL_MAIL_ITEM:
                    info = FolderInfo(
                        store=store_name,
                        path=_s(sub.FolderPath),
                        name=name,
                        item_count=int(sub.Items.Count),
                        is_sent=kind == "sent",
                        excluded=excluded,
                        store_id=_s(sub.StoreID),
                        entry_id=entry_id,
                    )
                    self._folder_objs[entry_id] = sub
                    out.append(info)
                self._walk(sub, store_name, special, excluded_names, excluded, out)
            except pywintypes.com_error:
                continue  # inaccessible folder (permissions, offline shared mailbox, ...)

    def _folder(self, info: FolderInfo):
        obj = self._folder_objs.get(info.entry_id)
        if obj is None:
            obj = self.ns.GetFolderFromID(info.entry_id, info.store_id)
            self._folder_objs[info.entry_id] = obj
        return obj

    # ---- messages ---------------------------------------------------------
    def iter_messages(self, folder, since, until, keywords, search_body) -> Iterable[MessageSummary]:
        f = self._folder(folder)
        got = self._get_table(f, keywords, search_body)
        if got is None:
            return
        table, cols, server_filtered = got
        mine = self.my_addresses()
        while not table.EndOfTable:
            row = table.GetNextRow()
            if row is None:
                break
            v = dict(zip(cols, row.GetValues()))
            entry_id, subject = v.get("EntryID"), v.get("Subject")
            received, sent_on = v.get("ReceivedTime"), v.get("SentOn")
            sender_name, sender_smtp, sender_addr = v.get("SenderName"), v.get(PR_SENDER_SMTP), v.get("SenderEmailAddress")
            to, cc, msg_class = v.get("To"), v.get("CC"), v.get("MessageClass")
            has_att, inet_id = v.get(PR_HASATTACH), v.get(PR_INTERNET_MESSAGE_ID)
            if not _s(msg_class).upper().startswith("IPM.NOTE"):
                continue  # skip meeting requests, read receipts, NDRs ...
            sender_email = _s(sender_smtp) or (_s(sender_addr) if "@" in _s(sender_addr) else "")
            outgoing = folder.is_sent or (sender_email.lower() in mine if sender_email else False)
            rec, sent = _dt(received), _dt(sent_on)
            date = (sent or rec) if outgoing else (rec or sent)
            sort_date = rec or sent
            if since and sort_date and sort_date < since:
                return  # table is sorted newest-first: everything after this is older
            if until and date and date > until:
                continue
            if keywords and (not server_filtered or not search_body) and not matches_keywords(keywords, _s(subject)):
                continue  # subject-only matching (or the store rejected the server-side filter)
            yield MessageSummary(
                entry_id=_s(entry_id),
                store_id=folder.store_id,
                subject=_s(subject),
                sender_name=_s(sender_name),
                sender_email=sender_email,
                to=_s(to),
                cc=_s(cc),
                date=date,
                folder=folder.path,
                direction="outgoing" if outgoing else "incoming",
                has_attachments=bool(has_att),
                message_key=_s(inet_id) or _s(entry_id),
            )

    def _get_table(self, f, keywords, search_body):
        flt = ""
        if keywords:
            props = ['"urn:schemas:httpmail:subject"']
            if search_body:
                props.append('"urn:schemas:httpmail:textdescription"')
            clauses = [f"{p} LIKE '%{_quote(k)}%'" for k in keywords for p in props]
            flt = "@SQL=" + " OR ".join(clauses)
        server_filtered = bool(flt)
        try:
            table = f.GetTable(flt) if flt else f.GetTable()
        except pywintypes.com_error:
            if not flt:
                return None
            # Some stores reject body filters: fall back to all items, subject-only matching in Python.
            table = f.GetTable()
            server_filtered = False
        table.Columns.RemoveAll()
        cols = []
        for col in COLUMNS:
            try:
                table.Columns.Add(col)
                cols.append(col)
            except pywintypes.com_error:
                pass  # property not supported by this store; treated as empty
        try:
            table.Sort("[ReceivedTime]", True)
        except pywintypes.com_error:
            pass
        return table, cols, server_filtered

    def _item(self, store_id: str, entry_id: str):
        try:
            return self.ns.GetItemFromID(entry_id, store_id) if store_id else self.ns.GetItemFromID(entry_id)
        except pywintypes.com_error as e:
            raise OutlookError(
                "Message not found. It may have been moved or deleted since it was listed; list or scan again."
            ) from e

    def get_message(self, store_id: str, entry_id: str) -> MessageDetail:
        item = self._item(store_id, entry_id)
        pa = item.PropertyAccessor

        def prop(name):
            try:
                return pa.GetProperty(name)
            except pywintypes.com_error:
                return None

        to, cc = [], []
        for r in item.Recipients:
            addr = ""
            try:
                addr = _s(r.PropertyAccessor.GetProperty(PR_SMTP_ADDRESS))
            except pywintypes.com_error:
                addr = _s(r.Address) if "@" in _s(r.Address) else ""
            label = f"{_s(r.Name)} <{addr}>" if addr and addr != _s(r.Name) else _s(r.Name)
            (cc if int(r.Type) == OL_CC else to).append(label)

        sender_email = _s(prop(PR_SENDER_SMTP)) or (_s(item.SenderEmailAddress) if "@" in _s(item.SenderEmailAddress) else "")
        parent = item.Parent
        folder_path = _s(parent.FolderPath)
        try:
            is_sent = _s(parent.EntryID) == _s(parent.Store.GetDefaultFolder(OL_FOLDER_SENT).EntryID)
        except pywintypes.com_error:
            is_sent = False
        outgoing = is_sent or sender_email.lower() in self.my_addresses()
        rec, sent = _dt(item.ReceivedTime), _dt(item.SentOn)

        attachments = []
        for i in range(1, int(item.Attachments.Count) + 1):
            a = item.Attachments.Item(i)
            inline = False
            try:
                apa = a.PropertyAccessor
                hidden = False
                try:
                    hidden = bool(apa.GetProperty(PR_ATTACHMENT_HIDDEN))
                except pywintypes.com_error:
                    pass
                cid = ""
                try:
                    cid = _s(apa.GetProperty(PR_ATTACH_CONTENT_ID))
                except pywintypes.com_error:
                    pass
                inline = hidden or (bool(cid) and _s(a.FileName).lower().endswith((".png", ".jpg", ".jpeg", ".gif")))
            except pywintypes.com_error:
                pass
            attachments.append(AttachmentInfo(index=i, name=_s(a.FileName) or _s(a.DisplayName), size=int(a.Size), inline=inline))

        summary = MessageSummary(
            entry_id=_s(item.EntryID),
            store_id=_s(parent.StoreID),
            subject=_s(item.Subject),
            sender_name=_s(item.SenderName),
            sender_email=sender_email,
            to="; ".join(to),
            cc="; ".join(cc),
            date=(sent or rec) if outgoing else (rec or sent),
            folder=folder_path,
            direction="outgoing" if outgoing else "incoming",
            has_attachments=bool(attachments),
            message_key=_s(prop(PR_INTERNET_MESSAGE_ID)) or _s(item.EntryID),
        )
        return MessageDetail(summary=summary, body=_s(item.Body), attachments=attachments)

    def save_attachment(self, store_id: str, entry_id: str, index: int, dest_dir: Path) -> Path:
        item = self._item(store_id, entry_id)
        count = int(item.Attachments.Count)
        if not 1 <= index <= count:
            raise OutlookError(f"Attachment index {index} out of range (message has {count}).")
        a = item.Attachments.Item(index)
        name = safe_filename(_s(a.FileName) or f"attachment-{index}")
        dest_dir.mkdir(parents=True, exist_ok=True)
        target = unique_path(dest_dir / name)
        a.SaveAsFile(str(target))
        return target

