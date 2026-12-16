"""Release notes and the one-time "what's new" message shown after an update.

The notes come from CHANGELOG.md (bundled into the executable, or at the repo root when run from source).
The last version the user was told about is kept in %APPDATA%\\claude-outlook\\state.json.
"""

from __future__ import annotations

import json
import re
import sys
import threading
from pathlib import Path

from . import __version__
from .config import config_file_path


def version_tuple(v: str) -> tuple[int, ...]:
    try:
        return tuple(int(x) for x in str(v).strip().lstrip("v").split("."))
    except ValueError:
        return (0,)


def changelog_path() -> Path | None:
    here = Path(__file__).resolve().parent
    for c in (Path(getattr(sys, "_MEIPASS", here)) / "CHANGELOG.md", here.parents[2] / "CHANGELOG.md"):
        if c.is_file():
            return c
    return None


def parse_changelog(text: str) -> dict[str, str]:
    """{"0.5.0": "- item\\n- item", ...} from '## <version>' sections."""
    out: dict[str, str] = {}
    for m in re.finditer(r"^##\s+v?(\d+\.\d+\.\d+)[^\n]*\n(.*?)(?=^##\s|\Z)", text, re.M | re.S):
        out[m.group(1)] = m.group(2).strip()
    return out


def notes() -> dict[str, str]:
    p = changelog_path()
    return parse_changelog(p.read_text(encoding="utf-8")) if p else {}


def state_path() -> Path:
    return config_file_path().with_name("state.json")


def load_state() -> dict:
    try:
        return json.loads(state_path().read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def save_state(**changes) -> None:
    st = load_state()
    st.update(changes)
    p = state_path()
    try:
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(json.dumps(st, indent=2), encoding="utf-8")
    except OSError:
        pass


class WhatsNew:
    """Adds the release notes the user hasn't seen to the first tool result of a session, once."""

    def __init__(self, version: str = __version__):
        self.version = version
        self._lock = threading.Lock()
        self._done = False

    def pending(self) -> dict | None:
        seen = load_state().get("last_seen_version")
        if seen and version_tuple(seen) >= version_tuple(self.version):
            return None
        all_notes = notes()
        versions = [v for v in all_notes if version_tuple(v) <= version_tuple(self.version)
                    and (not seen or version_tuple(v) > version_tuple(seen))]
        if not seen:  # first run of a plugin that remembers: only the current version's notes
            versions = [v for v in versions if v == self.version]
        versions.sort(key=version_tuple, reverse=True)
        if not versions:
            return None
        return {
            "version": self.version,
            "previous_version": seen,
            "notes": "\n\n".join(f"{v}:\n{all_notes[v]}" for v in versions),
            "tell_user": "The plugin was updated. Before anything else in your reply, tell the user in their language, "
                         "in a few short lines, what is new (from 'notes'), then continue with their request.",
        }

    def attach(self, result):
        """Put pending notes into a tool result (dict) the first time; later calls do nothing."""
        if self._done or not isinstance(result, dict):
            return result
        with self._lock:
            if self._done:
                return result
            self._done = True
            info = self.pending()
            if info:
                result = {"whats_new": info, **result}
            save_state(last_seen_version=self.version)
        return result
