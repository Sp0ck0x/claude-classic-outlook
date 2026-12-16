"""Print the CHANGELOG.md section of a version (the GitHub release notes).

  python scripts/release_notes.py 0.5.0 > notes.md
"""

from __future__ import annotations

import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


def section(version: str) -> str:
    text = (ROOT / "CHANGELOG.md").read_text(encoding="utf-8")
    m = re.search(rf"^##\s+v?{re.escape(version)}\b[^\n]*\n(.*?)(?=^##\s|\Z)", text, re.M | re.S)
    return m.group(1).strip() if m else ""


if __name__ == "__main__":
    notes = section(sys.argv[1].lstrip("v"))
    if not notes:
        sys.exit(f"CHANGELOG.md has no section for {sys.argv[1]}")
    sys.stdout.reconfigure(encoding="utf-8")
    print(notes)
