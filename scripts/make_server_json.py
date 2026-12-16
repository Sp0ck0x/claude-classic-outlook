"""Write server.json for the official MCP Registry (registry.modelcontextprotocol.io).

  python scripts/make_server_json.py <version> <sha256 of the .mcpb> [output]

The release workflow runs this after attaching the files to a release, then publishes the entry with
`mcp-publisher`, so the registry always points at the newest released .mcpb.
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

REPO = "Sp0ck0x/claude-classic-outlook"
NAME = "io.github.Sp0ck0x/claude-classic-outlook"
SCHEMA = "https://static.modelcontextprotocol.io/schemas/2025-12-11/server.schema.json"


def server_json(version: str, sha256: str) -> dict:
    return {
        "$schema": SCHEMA,
        "name": NAME,
        "title": "Classic Outlook",
        "description": "Read Classic Outlook on Windows and track supplier orders in Excel. Local and read-only.",
        "repository": {"url": f"https://github.com/{REPO}", "source": "github"},
        "websiteUrl": f"https://github.com/{REPO}#readme",
        "version": version,
        "packages": [
            {
                "registryType": "mcpb",
                "identifier": f"https://github.com/{REPO}/releases/download/v{version}/classic-outlook-{version}.mcpb",
                "version": version,
                "fileSha256": sha256,
                "transport": {"type": "stdio"},
            }
        ],
    }


if __name__ == "__main__":
    if len(sys.argv) not in (3, 4):
        sys.exit(__doc__)
    version, sha = sys.argv[1].lstrip("v"), sys.argv[2].removeprefix("sha256:").lower()
    out = Path(sys.argv[3] if len(sys.argv) == 4 else "server.json")
    out.write_text(json.dumps(server_json(version, sha), indent=2) + "\n", encoding="utf-8")
    print(f"Wrote {out}")
