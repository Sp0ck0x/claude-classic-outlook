"""In-memory stand-in for Outlook, used by the tests and for demos off Windows.

Enable explicitly with OUTLOOK_MCP_BACKEND=fake.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Iterable

from .backend import OutlookError, matches_keywords, safe_filename, unique_path
from .config import Settings
from .models import AttachmentInfo, FolderInfo, MessageDetail, MessageSummary

STORE = "me@example.com"
STORE_ID = "STORE1"
ME = "me@example.com"


@dataclass
class FakeMessage:
    entry_id: str
    folder: str
    subject: str
    sender_name: str
    sender_email: str
    to: str
    date: datetime
    body: str
    attachments: dict[str, bytes] = field(default_factory=dict)
    cc: str = ""
    message_class: str = "IPM.Note"


def _f(name: str, path: str, **kw) -> FolderInfo:
    return FolderInfo(store=STORE, path=f"\\\\{STORE}\\{path}", name=name, item_count=0, store_id=STORE_ID, entry_id=f"F-{path}", **kw)


def sample_data() -> tuple[list[FolderInfo], list[FakeMessage]]:
    folders = [
        _f("Inbox", "Inbox"),
        _f("Customers", "Inbox\\Customers"),
        _f("Sent Items", "Sent Items", is_sent=True),
        _f("2025", "Archive\\2025"),
        _f("Deleted Items", "Deleted Items", excluded=True),
        _f("Junk Email", "Junk Email", excluded=True),
    ]
    p = lambda path: f"\\\\{STORE}\\{path}"  # noqa: E731
    msgs = [
        FakeMessage("M1", p("Inbox\\Customers"), "Order PO-1001 - 20 pcs aluminium profiles", "Anna Berzina", "anna@acme.example",
                    ME, datetime(2026, 11, 3, 9, 15),
                    "Hello,\n\nPlease accept our order PO-1001:\n- AL profile 40x40, 20 pcs\nTotal 1 240.00 EUR\nRequired delivery: 2026-11-20\n\nBest regards,\nAnna\nACME SIA"),
        FakeMessage("M2", p("Sent Items"), "RE: Order PO-1001 - 20 pcs aluminium profiles", "Me", ME,
                    "Anna Berzina <anna@acme.example>", datetime(2026, 11, 3, 11, 0),
                    "Hi Anna,\n\nConfirmed, PO-1001 will ship on 2026-11-18.\n\nFrom: Anna Berzina\nSent: 3 November 2026 09:15\nTo: Me\nSubject: Order PO-1001\n\nPlease accept our order PO-1001 ..."),
        FakeMessage("M3", p("Inbox"), "Shipment notice for PO-1001", "Logistics", "noreply@carrier.example",
                    ME, datetime(2026, 11, 18, 16, 40),
                    "Your shipment for order PO-1001 has been dispatched. Tracking: CX123456LV."),
        FakeMessage("M4", p("Sent Items"), "Pasūtījums Nr. 55/2026", "Me", ME,
                    "Supplier SIA <sales@supplier.example>", datetime(2026, 11, 5, 8, 30),
                    "Labdien!\n\nPasūtām 500 kg granulas. Pasūtījuma Nr. 55/2026.\nLūdzu apstiprināt piegādes datumu.",
                    attachments={"order-55.csv": "item;qty;unit\ngranulas;500;kg\n".encode()}),
        FakeMessage("M5", p("Inbox"), "Team lunch on Friday", "Colleague", "colleague@example.com",
                    ME, datetime(2026, 11, 6, 12, 0), "Who's in for lunch?"),
        FakeMessage("M6", p("Archive\\2025"), "Order 2025-77 invoice", "Old Customer", "buyer@old.example",
                    ME, datetime(2025, 6, 1, 10, 0), "Invoice for order 2025-77 attached.",
                    attachments={"invoice-2025-77.txt": b"Invoice 2025-77\nTotal: 300 EUR"}),
        FakeMessage("M7", p("Deleted Items"), "Order SPAM-1", "Spammer", "x@spam.example",
                    ME, datetime(2026, 11, 7, 1, 0), "Buy now order today"),
        FakeMessage("M8", p("Inbox"), "Accepted: Order review meeting", "Anna Berzina", "anna@acme.example",
                    ME, datetime(2026, 11, 8, 9, 0), "", message_class="IPM.Schedule.Meeting.Resp.Pos"),
    ]
    for f in folders:
        f.item_count = sum(1 for m in msgs if m.folder == f.path)
    return folders, msgs


class FakeBackend:
    def __init__(self, settings: Settings | None = None, data: tuple[list[FolderInfo], list[FakeMessage]] | None = None):
        self.folders, self.messages = data or sample_data()

    def status(self) -> dict:
        return {"connected": True, "backend": "fake", "outlook_version": "fake", "profile": "Demo",
                "my_addresses": [ME], "stores": [{"name": STORE}]}

    def list_folders(self) -> list[FolderInfo]:
        return list(self.folders)

    def iter_messages(self, folder, since, until, keywords, search_body) -> Iterable[MessageSummary]:
        items = sorted((m for m in self.messages if m.folder == folder.path), key=lambda m: m.date, reverse=True)
        for m in items:
            if not m.message_class.startswith("IPM.Note"):
                continue
            if since and m.date < since:
                return
            if until and m.date > until:
                continue
            if keywords and not matches_keywords(keywords, m.subject, m.body if search_body else ""):
                continue
            yield self._summary(m)

    def _summary(self, m: FakeMessage) -> MessageSummary:
        folder = next(f for f in self.folders if f.path == m.folder)
        outgoing = folder.is_sent or m.sender_email == ME
        return MessageSummary(entry_id=m.entry_id, store_id=STORE_ID, subject=m.subject, sender_name=m.sender_name,
                              sender_email=m.sender_email, to=m.to, cc=m.cc, date=m.date, folder=m.folder,
                              direction="outgoing" if outgoing else "incoming", has_attachments=bool(m.attachments),
                              message_key=f"<{m.entry_id}@fake>")

    def _find(self, entry_id: str) -> FakeMessage:
        for m in self.messages:
            if m.entry_id == entry_id:
                return m
        raise OutlookError("Message not found. It may have been moved or deleted since it was listed; list or scan again.")

    def get_message(self, store_id: str, entry_id: str) -> MessageDetail:
        m = self._find(entry_id)
        atts = [AttachmentInfo(index=i, name=n, size=len(b)) for i, (n, b) in enumerate(m.attachments.items(), 1)]
        return MessageDetail(summary=self._summary(m), body=m.body, attachments=atts)

    def save_attachment(self, store_id: str, entry_id: str, index: int, dest_dir: Path) -> Path:
        m = self._find(entry_id)
        items = list(m.attachments.items())
        if not 1 <= index <= len(items):
            raise OutlookError(f"Attachment index {index} out of range (message has {len(items)}).")
        name, data = items[index - 1]
        dest_dir.mkdir(parents=True, exist_ok=True)
        target = unique_path(dest_dir / safe_filename(name))
        target.write_bytes(data)
        return target
