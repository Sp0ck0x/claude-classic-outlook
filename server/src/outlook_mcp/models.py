"""Plain data objects passed between the Outlook backends and the MCP tools."""

from __future__ import annotations

from dataclasses import asdict, dataclass, field
from datetime import datetime
from typing import Any, Literal

Direction = Literal["incoming", "outgoing"]


@dataclass
class FolderInfo:
    store: str
    path: str  # e.g. "\\\\john@contoso.com\\Inbox\\Customers"
    name: str
    item_count: int
    is_sent: bool = False
    excluded: bool = False  # Deleted Items, Junk, Drafts, Outbox, ...
    store_id: str = ""
    entry_id: str = ""

    def public(self) -> dict[str, Any]:
        return {
            "store": self.store,
            "path": self.path,
            "name": self.name,
            "item_count": self.item_count,
            "is_sent": self.is_sent,
            "excluded_by_default": self.excluded,
        }


@dataclass
class MessageSummary:
    entry_id: str
    store_id: str
    subject: str
    sender_name: str
    sender_email: str
    to: str
    cc: str
    date: datetime | None  # received time (incoming) or sent time (outgoing), local time
    folder: str
    direction: Direction
    has_attachments: bool
    message_key: str  # stable key: Internet Message-ID if available, else EntryID
    id: str = ""  # short id handed to Claude; filled in by the registry

    def public(self) -> dict[str, Any]:
        return {
            "id": self.id,
            "date": self.date.isoformat(timespec="minutes") if self.date else None,
            "direction": self.direction,
            "from": f"{self.sender_name} <{self.sender_email}>" if self.sender_email else self.sender_name,
            "to": self.to,
            "cc": self.cc or None,
            "subject": self.subject,
            "folder": self.folder,
            "has_attachments": self.has_attachments,
        }


@dataclass
class AttachmentInfo:
    index: int  # 1-based, as in Outlook
    name: str
    size: int
    inline: bool = False

    def public(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class MessageDetail:
    summary: MessageSummary
    body: str
    attachments: list[AttachmentInfo] = field(default_factory=list)
