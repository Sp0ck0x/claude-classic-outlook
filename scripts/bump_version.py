"""Set the version everywhere it appears.

  python scripts/bump_version.py 0.2.0

Then add a '## 0.2.0' section to CHANGELOG.md (what changed, for users: it becomes the release notes and the
"what's new" message in Claude) and commit. Nothing ships until a maintainer publishes a release with the
tag v0.2.0 on GitHub (Releases -> Draft a new release).
"""

from __future__ import annotations

import json
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
INIT = ROOT / "server" / "src" / "outlook_mcp" / "__init__.py"
PYPROJECT = ROOT / "server" / "pyproject.toml"
JSON_FILES = [ROOT / ".claude-plugin" / "plugin.json", ROOT / "packaging" / "manifest.json"]


def versions() -> dict[str, str]:
    found = {
        str(INIT.relative_to(ROOT)): re.search(r'__version__ = "([^"]+)"', INIT.read_text()).group(1),
        str(PYPROJECT.relative_to(ROOT)): re.search(r'^version = "([^"]+)"', PYPROJECT.read_text(), re.M).group(1),
    }
    for f in JSON_FILES:
        found[str(f.relative_to(ROOT))] = json.loads(f.read_text(encoding="utf-8"))["version"]
    return found


def set_version(v: str) -> None:
    if not re.fullmatch(r"\d+\.\d+\.\d+", v):
        sys.exit("Version must look like 1.2.3")
    INIT.write_text(re.sub(r'__version__ = "[^"]+"', f'__version__ = "{v}"', INIT.read_text()))
    PYPROJECT.write_text(re.sub(r'^version = "[^"]+"', f'version = "{v}"', PYPROJECT.read_text(), count=1, flags=re.M))
    for f in JSON_FILES:
        data = json.loads(f.read_text(encoding="utf-8"))
        data["version"] = v
        f.write_text(json.dumps(data, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")


if __name__ == "__main__":
    if len(sys.argv) == 2 and sys.argv[1] == "--check":
        vs = versions()
        print(json.dumps(vs, indent=2))
        if len(set(vs.values())) != 1:
            sys.exit("Versions differ")
        v = next(iter(vs.values()))
        if not re.search(rf"^##\s+v?{re.escape(v)}\b", (ROOT / "CHANGELOG.md").read_text(encoding="utf-8"), re.M):
            sys.exit(f"CHANGELOG.md has no '## {v}' section: write what changed for users.")
        sys.exit(0)
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    set_version(sys.argv[1])
    print(json.dumps(versions(), indent=2))
