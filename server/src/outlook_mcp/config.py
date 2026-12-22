"""Settings: defaults, overridable by a JSON config file and environment variables.

Config file location (first that exists):
  1. the path in the OUTLOOK_MCP_CONFIG environment variable
  2. %APPDATA%\\claude-outlook\\config.json   (Windows)
     ~/.config/claude-outlook/config.json     (elsewhere)

Example config.json:
  {
    "tracker_path": "C:\\\\Users\\\\me\\\\Documents\\\\Orders.xlsx",
    "languages": ["en", "lv"],
    "exclude_folders": ["Newsletters"]
  }
"""

from __future__ import annotations

import json
import os
import sys
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from .languages import DEFAULT_LANGUAGES, keywords_for, parse_languages

# Words that suggest an email is about an order, from the selected language packs (see languages.py).
DEFAULT_KEYWORDS = keywords_for(DEFAULT_LANGUAGES)

# Folder names skipped by default (in addition to the locale-independent default
# folders Deleted Items, Junk, Drafts and Outbox, which are detected by type).
DEFAULT_EXCLUDE_FOLDERS = [
    "Sync Issues",
    "Conflicts",
    "Local Failures",
    "Server Failures",
    "Conversation History",
    "RSS Feeds",
    "RSS Subscriptions",
    "Quick Step Settings",
    "Conversation Action Settings",
]


def is_excluded_name(name: str, excluded: list[str]) -> bool:
    """Case-insensitive name match that ignores suffixes such as " (This computer only)"."""
    n = name.casefold().strip()
    return any(n == e.casefold() or n.startswith(e.casefold() + " (") for e in excluded)


def _default_config_path() -> Path:
    appdata = os.environ.get("APPDATA")
    if appdata:
        return Path(appdata) / "claude-outlook" / "config.json"
    return Path.home() / ".config" / "claude-outlook" / "config.json"


def _default_tracker_path() -> Path:
    docs = Path.home() / "Documents"
    base = docs if docs.is_dir() else Path.home()
    return base / "Claude Orders Tracker.xlsx"


@dataclass
class Settings:
    tracker_path: Path = field(default_factory=_default_tracker_path)
    keywords: list[str] = field(default_factory=lambda: list(DEFAULT_KEYWORDS))
    languages: list[str] = field(default_factory=lambda: list(DEFAULT_LANGUAGES))
    unknown_languages: list[str] = field(default_factory=list)
    exclude_folders: list[str] = field(default_factory=lambda: list(DEFAULT_EXCLUDE_FOLDERS))
    max_body_chars: int = 6000
    backend: str = "auto"  # "auto" | "com" | "fake"
    config_path: Path | None = None
    start_date: date | None = None  # never import mail older than this
    track_sales: bool = False  # only supplier (purchase) orders by default


def config_file_path() -> Path:
    return Path(os.environ["OUTLOOK_MCP_CONFIG"]) if os.environ.get("OUTLOOK_MCP_CONFIG") else _default_config_path()


def load_settings() -> Settings:
    """Defaults < OUTLOOK_MCP_TRACKER (e.g. the Claude Desktop extension setting) < config.json.

    config.json wins for the tracker path because that is where the "Choose Excel file"
    button saves the user's choice.
    """
    s = Settings()
    s.start_date = parse_start_date(os.environ.get("OUTLOOK_MCP_START_DATE"))
    _set_languages(s, os.environ.get("OUTLOOK_MCP_LANGUAGES"))
    if os.environ.get("OUTLOOK_MCP_TRACKER"):
        s.tracker_path = Path(os.path.expandvars(os.path.expanduser(os.environ["OUTLOOK_MCP_TRACKER"])))
    path = config_file_path()
    if path.is_file():
        data = json.loads(path.read_text(encoding="utf-8-sig"))
        s.config_path = path
        if data.get("tracker_path"):
            s.tracker_path = Path(os.path.expandvars(os.path.expanduser(data["tracker_path"])))
        if data.get("languages"):
            _set_languages(s, data["languages"])
        if isinstance(data.get("keywords"), list):  # an explicit list replaces the language packs' keywords
            s.keywords = [str(k) for k in data["keywords"] if str(k).strip()]
        if isinstance(data.get("exclude_folders"), list):
            s.exclude_folders = list(DEFAULT_EXCLUDE_FOLDERS) + [str(f) for f in data["exclude_folders"]]
        if data.get("max_body_chars"):
            s.max_body_chars = int(data["max_body_chars"])
        if data.get("start_date"):
            s.start_date = parse_start_date(data["start_date"]) or s.start_date
        if "track_sales" in data:
            s.track_sales = bool(data["track_sales"])
    s.backend = os.environ.get("OUTLOOK_MCP_BACKEND", s.backend).lower()
    return s


def _set_languages(s: Settings, value) -> None:
    if not value or not str(value).strip():
        return
    known, unknown = parse_languages(value)
    s.unknown_languages = unknown
    if known:
        s.languages = known
        s.keywords = keywords_for(known)


def parse_start_date(value) -> date | None:
    """'2026-01-01' (also '01.01.2026') -> date; empty or invalid -> None."""
    if not value or not str(value).strip():
        return None
    v = str(value).strip()
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y"):
        try:
            from datetime import datetime

            return datetime.strptime(v, fmt).date()
        except ValueError:
            continue
    return None


def save_setting(key: str, value) -> Path:
    """Persist one setting in config.json, keeping the other keys."""
    path = config_file_path()
    data = {}
    if path.is_file():
        data = json.loads(path.read_text(encoding="utf-8-sig"))
    data[key] = value
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    return path


def _sync_mount_points() -> list[Path]:
    """Every folder the OneDrive client syncs (own OneDrive, synced SharePoint libraries, other people's shared
    folders), from HKCU\\Software\\SyncEngines\\Providers\\OneDrive\\*\\MountPoint. Empty off Windows."""
    if sys.platform != "win32":
        return []
    try:
        import winreg
    except ImportError:
        return []
    out: list[Path] = []
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\SyncEngines\Providers\OneDrive") as k:
            i = 0
            while True:
                try:
                    sub = winreg.EnumKey(k, i)
                except OSError:
                    break
                i += 1
                try:
                    with winreg.OpenKey(k, sub) as sk:
                        mp = winreg.QueryValueEx(sk, "MountPoint")[0]
                    if mp:
                        out.append(Path(mp))
                except OSError:
                    continue
    except OSError:
        pass
    return out


def onedrive_roots() -> dict[str, Path]:
    """Folders synced by OneDrive on this PC: {"OneDrive - Company": path, "Contoso": path, ...}."""
    roots: dict[str, Path] = {}

    def add(p: Path):
        if p.is_dir() and p not in roots.values():
            roots[p.name] = p

    for var in ("OneDriveCommercial", "OneDriveConsumer", "OneDrive"):
        val = os.environ.get(var)
        if val:
            p = Path(val)
            add(p)
            # Shared libraries and other people's shared folders sync to %USERPROFILE%\<Company>\..., next to
            # "OneDrive - <Company>".
            if var == "OneDriveCommercial" and p.name.startswith("OneDrive - "):
                add(p.parent / p.name[len("OneDrive - "):])
    for p in _sync_mount_points():
        add(p)
    return roots


def _is_under(path: Path, root: Path) -> bool:
    for a in {path, _safe_resolve(path)}:
        for b in {root, _safe_resolve(root)}:
            try:
                a.relative_to(b)
                return True
            except ValueError:
                pass
            if os.path.normcase(str(a)).startswith(os.path.normcase(str(b)).rstrip("\\/") + os.sep):
                return True
    return False


def _safe_resolve(p: Path) -> Path:
    try:
        return p.resolve()
    except OSError:
        return p


def describe_location(path: Path) -> str:
    """'OneDrive - Contoso (synced with OneDrive)' or 'this PC only'."""
    # Longest root first, so a shared library inside the company folder is named rather than its parent.
    for name, root in sorted(onedrive_roots().items(), key=lambda kv: -len(str(kv[1]))):
        if _is_under(path, root):
            return f"{name} (synced with OneDrive)"
    return "this PC only (not in a OneDrive folder)"


def backup_dir() -> Path:
    base = os.environ.get("LOCALAPPDATA")
    root = Path(base) if base else Path.home() / ".local" / "share"
    return root / "claude-outlook" / "backups"


def state_dir() -> Path:
    """Local plugin state that must not go into the shared workbook (e.g. which emails were already read)."""
    base = os.environ.get("LOCALAPPDATA")
    root = Path(base) if base else Path.home() / ".local" / "share"
    return root / "claude-outlook" / "state"
