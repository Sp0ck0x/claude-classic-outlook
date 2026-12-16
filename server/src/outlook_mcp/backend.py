"""Backend interface. `com_backend` talks to real Outlook; `fake_backend` is for tests/demos."""

from __future__ import annotations

import sys
from datetime import datetime
from pathlib import Path
from typing import Iterable, Protocol

from .config import Settings
from .models import FolderInfo, MessageDetail, MessageSummary


class OutlookError(RuntimeError):
    """An error worth showing to the user as-is."""


class Backend(Protocol):
    def status(self) -> dict: ...

    def list_folders(self) -> list[FolderInfo]: ...

    def iter_messages(
        self,
        folder: FolderInfo,
        since: datetime | None,
        until: datetime | None,
        keywords: list[str],
        search_body: bool,
    ) -> Iterable[MessageSummary]:
        """Mail items in `folder`, newest first, optionally filtered."""
        ...

    def get_message(self, store_id: str, entry_id: str) -> MessageDetail: ...

    def save_attachment(self, store_id: str, entry_id: str, index: int, dest_dir: Path) -> Path: ...


def matches_keywords(keywords: list[str], *texts: str) -> bool:
    if not keywords:
        return True
    hay = " ".join(t or "" for t in texts).casefold()
    return any(k.casefold() in hay for k in keywords)


def create_backend(settings: Settings) -> Backend:
    kind = settings.backend
    if kind == "auto":
        kind = "com" if sys.platform == "win32" else "fake"
    if kind == "fake":
        from .fake_backend import FakeBackend

        return FakeBackend(settings)
    if kind == "com":
        from .com_backend import ComBackend

        return ComBackend(settings)
    raise OutlookError(f"Unknown backend '{settings.backend}' (use auto, com or fake)")


def safe_filename(name: str) -> str:
    bad = '<>:"/\\|?*'
    cleaned = "".join("_" if c in bad or ord(c) < 32 else c for c in name).strip(" .")
    return cleaned or "attachment"


def unique_path(path: Path) -> Path:
    if not path.exists():
        return path
    for n in range(2, 10_000):
        cand = path.with_name(f"{path.stem} ({n}){path.suffix}")
        if not cand.exists():
            return cand
    raise OutlookError(f"Too many files named {path.name}")
