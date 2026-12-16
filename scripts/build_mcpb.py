"""Build the Claude Desktop extension (.mcpb) for Windows.

  uv run --directory server --with pyinstaller python ../scripts/build_mcpb.py   # needs Node.js (npx)

Run it from a clean environment (as above) so only the server's own dependencies
end up in the bundle.

Steps: PyInstaller builds a self-contained `outlook-mcp` folder (no Python needed on
the target PC), it is placed in a bundle folder next to manifest.json, and the
official `mcpb` CLI validates and packs it into dist/classic-outlook-<version>.mcpb.
Run on Windows for a usable bundle (the exe must be a Windows build); on other
systems it still builds, which is useful for checking the packaging.
"""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
BUILD = ROOT / "build"
DIST = ROOT / "dist"
MCPB_CLI = "@anthropic-ai/mcpb@2"


def run(cmd: list[str], **kw):
    print("+", " ".join(cmd), flush=True)
    subprocess.run(cmd, check=True, **kw)


def third_party_licenses() -> str:
    """License texts of every package bundled into the executable (they ask for their notices to be included)."""
    from importlib import metadata

    parts = ["Third-party software bundled in this extension.\n",
             "The executable is built with PyInstaller (GPL-2.0 with the PyInstaller bootloader exception, which "
             "allows distributing the built program under any license).\n"]
    for dist in sorted(metadata.distributions(), key=lambda d: (d.metadata["Name"] or "").lower()):
        name = dist.metadata["Name"]
        if not name or name.lower() in ("outlook-mcp", "pyinstaller", "pyinstaller-hooks-contrib", "pip",
                                         "setuptools", "wheel", "altgraph", "pefile", "packaging",
                                         "pywin32-ctypes"):
            continue
        lic = dist.metadata.get("License-Expression") or dist.metadata.get("License") or ""
        lic = lic if len(lic) < 80 else ""
        classifiers = [c.split(" :: ")[-1] for c in dist.metadata.get_all("Classifier") or [] if c.startswith("License")]
        parts.append(f"\n{'=' * 78}\n{name} {dist.version}  ({lic or ', '.join(classifiers) or 'see below'})\n{'=' * 78}\n")
        texts = [f for f in dist.files or [] if re.search(r"(LICEN[CS]E|COPYING|NOTICE|AUTHORS)", f.name, re.I)]
        for f in texts:
            try:
                parts.append(f"--- {f.name} ---\n{Path(f.locate()).read_text(encoding='utf-8', errors='replace').strip()}\n")
            except (OSError, FileNotFoundError):
                continue
    return "\n".join(parts)


def main() -> None:
    sys.path.insert(0, str(ROOT / "server" / "src"))
    from outlook_mcp import __version__

    manifest = json.loads((ROOT / "packaging" / "manifest.json").read_text(encoding="utf-8"))
    if manifest["version"] != __version__:
        sys.exit(f"packaging/manifest.json version {manifest['version']} != package version {__version__}. "
                 "Run scripts/bump_version.py.")

    shutil.rmtree(BUILD, ignore_errors=True)
    sep = ";" if os.name == "nt" else ":"
    pyi = [
        sys.executable, "-m", "PyInstaller", "--noconfirm", "--clean", "--onedir", "--console",
        "--name", "outlook-mcp",
        "--distpath", str(BUILD / "pyi-dist"), "--workpath", str(BUILD / "pyi-work"), "--specpath", str(BUILD),
        "--paths", str(ROOT / "server" / "src"),
        "--collect-submodules", "outlook_mcp",
        "--copy-metadata", "mcp",
        # Optional extras of openpyxl/pypdf/pydantic that we don't use: keep the bundle small.
        *[x for m in ("numpy", "PIL", "lxml", "pandas", "scipy", "matplotlib", "tkinter", "IPython",
                      "yaml", "pytest")
          for x in ("--exclude-module", m)],
        "--add-data", f"{ROOT / 'skills' / 'track-orders' / 'SKILL.md'}{sep}skills/track-orders",
        "--add-data", f"{ROOT / 'CHANGELOG.md'}{sep}.",
    ]
    if os.name == "nt":
        pyi += ["--hidden-import", "win32timezone", "--hidden-import", "pythoncom", "--hidden-import", "pywintypes",
                "--hidden-import", "win32com.client", "--hidden-import", "outlook_mcp.com_backend"]
    run(pyi + [str(ROOT / "packaging" / "entry.py")])

    bundle = BUILD / "bundle"
    (bundle / "server").mkdir(parents=True)
    shutil.copytree(BUILD / "pyi-dist" / "outlook-mcp", bundle / "server" / "outlook-mcp")
    shutil.copy(ROOT / "packaging" / "manifest.json", bundle / "manifest.json")
    shutil.copy(ROOT / "LICENSE", bundle / "LICENSE")
    (bundle / "THIRD_PARTY_LICENSES.txt").write_text(third_party_licenses(), encoding="utf-8")
    if (ROOT / "packaging" / "icon.png").exists():
        shutil.copy(ROOT / "packaging" / "icon.png", bundle / "icon.png")

    DIST.mkdir(exist_ok=True)
    out = DIST / f"classic-outlook-{__version__}.mcpb"
    npx = shutil.which("npx") or sys.exit("npx (Node.js) is required to pack the .mcpb")
    run([npx, "-y", MCPB_CLI, "validate", str(bundle / "manifest.json")])
    run([npx, "-y", MCPB_CLI, "pack", str(bundle), str(out)])
    print(f"\nBuilt {out} ({out.stat().st_size / 1e6:.1f} MB)")

    # The same executable as a zip, for the extension's self-update (see outlook_mcp/updater.py).
    z = DIST / f"outlook-mcp-windows-{__version__}.zip"
    with zipfile.ZipFile(z, "w", zipfile.ZIP_DEFLATED) as zf:
        src = bundle / "server"
        for p in sorted(src.rglob("*")):
            if p.is_file():
                zf.write(p, p.relative_to(src).as_posix())
    print(f"Built {z} ({z.stat().st_size / 1e6:.1f} MB)")


if __name__ == "__main__":
    main()
