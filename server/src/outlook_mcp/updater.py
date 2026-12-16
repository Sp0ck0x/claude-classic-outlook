"""Self-update for the Windows executable installed as a Claude Desktop extension.

How it works:
- On start, the executable Claude Desktop launches (the one inside the extension) looks in
  %LOCALAPPDATA%\\claude-outlook\\app\\<version>\\ for a newer, fully downloaded build. If there is one, it runs it
  as a child process with the same stdin/stdout (the MCP connection) and passes its exit code back.
- Whichever build serves, it checks GitHub's latest release in the background (at most once an hour). When the
  release is newer, the Windows build (a zip) is downloaded, checked against GitHub's SHA-256 digest, unpacked
  into a new folder and marked complete. It is used from the next start (the next new chat).
- Only published releases count (no drafts, no pre-releases, no plain pushes): the maintainer decides what ships.
- A build that keeps failing at start is skipped, so a bad release can't lock anyone out: the extension's own
  build always remains as a fallback.
- A release that is withdrawn (deleted, or turned into a pre-release) is never started again after the next check:
  machines go back to the newest release still published, or to the extension's own build.

Nothing is ever sent to GitHub except the plain download requests. Turn it off with OUTLOOK_MCP_AUTO_UPDATE=false
(the "Automatic updates" setting of the extension).
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import threading
import time
import urllib.request
import zipfile
from pathlib import Path

from . import __version__
from .changelog import load_state, save_state, version_tuple

REPO = "Sp0ck0x/claude-classic-outlook"
ASSET = "outlook-mcp-windows-{version}.zip"
EXE = Path("outlook-mcp") / "outlook-mcp.exe"
CHILD_ENV = "OUTLOOK_MCP_UPDATED_CHILD"
CHECK_EVERY_S = 3600
MAX_ATTEMPTS = 3
OK_AFTER_S = 20
USER_AGENT = "classic-outlook-updater"


def log(msg: str) -> None:
    print(f"[outlook-mcp updater] {msg}", file=sys.stderr, flush=True)  # never stdout: that is the MCP channel


def enabled() -> bool:
    if os.environ.get("OUTLOOK_MCP_AUTO_UPDATE", "true").strip().lower() in ("0", "false", "no", "off"):
        return False
    return sys.platform == "win32" and bool(getattr(sys, "frozen", False))


def app_root() -> Path:
    base = os.environ.get("LOCALAPPDATA")
    return (Path(base) if base else Path.home() / ".local" / "share") / "claude-outlook" / "app"


def _usable(d: Path) -> bool:
    if not ((d / ".complete").is_file() and (d / EXE).is_file()):
        return False
    if (d / ".revoked").is_file():  # the release was withdrawn
        return False
    if (d / ".ok").is_file():
        return True
    try:
        attempts = int((d / ".attempts").read_text().strip() or 0)
    except (OSError, ValueError):
        attempts = 0
    return attempts < MAX_ATTEMPTS


def best_installed(current: str = __version__) -> Path | None:
    """The newest complete, not-failing build newer than `current`."""
    root = app_root()
    if not root.is_dir():
        return None
    builds = [d for d in root.iterdir() if d.is_dir() and version_tuple(d.name) > version_tuple(current)
              and version_tuple(d.name) != (0,) and _usable(d)]
    return max(builds, key=lambda d: version_tuple(d.name)) if builds else None


def maybe_run_newer() -> None:
    """If a newer build is installed, run it in place of this one and exit with its exit code."""
    if not enabled() or os.environ.get(CHILD_ENV):
        return
    build = best_installed()
    if not build:
        return
    attempts_file = build / ".attempts"
    try:
        n = int(attempts_file.read_text().strip() or 0) if attempts_file.exists() else 0
        attempts_file.write_text(str(n + 1))
    except (OSError, ValueError):
        pass
    # A PyInstaller app starting another one must reset PyInstaller's own variables, or the child gets confused.
    env = {k: v for k, v in os.environ.items() if not k.startswith(("_PYI_", "_MEIPASS"))}
    env.update({CHILD_ENV: "1", "PYINSTALLER_RESET_ENVIRONMENT": "1"})
    started = time.monotonic()
    try:
        # Pass the MCP pipes on explicitly so the child reads and writes the same connection.
        rc = subprocess.call([str(build / EXE), *sys.argv[1:]], env=env,
                             stdin=sys.stdin, stdout=sys.stdout, stderr=sys.stderr)
    except OSError as e:
        log(f"could not start {build.name}: {e}; using the bundled version {__version__}")
        return
    if rc != 0 and time.monotonic() - started < OK_AFTER_S and not (build / ".ok").exists():
        log(f"version {build.name} failed to start (exit {rc}); using the bundled version {__version__}")
        return  # fall through: the bundled build serves this session
    sys.exit(rc)


def _mark_ok_later() -> None:
    exe_dir = Path(sys.executable).resolve().parent.parent  # ...\app\<version>\outlook-mcp\outlook-mcp.exe
    if exe_dir.parent != app_root().resolve():
        return

    def mark():
        time.sleep(OK_AFTER_S)
        try:
            (exe_dir / ".ok").write_text("ok")
        except OSError:
            pass

    threading.Thread(target=mark, daemon=True).start()


def _ssl_context():
    try:
        import truststore  # uses the Windows certificate store (works behind company proxies)

        return truststore.SSLContext()
    except Exception:  # noqa: BLE001
        import ssl

        return ssl.create_default_context()


def _get(url: str, timeout: float = 20):
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT, "Accept": "application/vnd.github+json"})
    return urllib.request.urlopen(req, timeout=timeout, context=_ssl_context())


def latest_release() -> dict | None:
    """The newest published, non-pre-release release; None if there is none (all withdrawn)."""
    import urllib.error

    try:
        with _get(f"https://api.github.com/repos/{REPO}/releases/latest") as r:
            rel = json.loads(r.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        if e.code == 404:
            return None
        raise
    if rel.get("draft") or rel.get("prerelease") or not re.fullmatch(r"v\d+\.\d+\.\d+", str(rel.get("tag_name"))):
        return None
    return rel


def revoke_newer_than(version: str | None) -> list[str]:
    """Withdrawn releases: downloaded builds newer than the latest release are never started again."""
    root = app_root()
    out = []
    if not root.is_dir():
        return out
    for d in root.iterdir():
        if d.is_dir() and version_tuple(d.name) != (0,) and (
                version is None or version_tuple(d.name) > version_tuple(version)):
            try:
                (d / ".revoked").write_text(f"latest release is {version}")
                out.append(d.name)
            except OSError:
                pass
    return out


def download_and_install(release: dict, current: str = __version__) -> Path | None:
    """Install the release's Windows build into app_root()/<version>; returns its folder, or None."""
    version = str(release.get("tag_name", "")).lstrip("v")
    if version_tuple(version) <= version_tuple(current) or version_tuple(version) == (0,):
        return None
    root = app_root()
    target = root / version
    if (target / ".complete").is_file():
        return target
    name = ASSET.format(version=version)
    asset = next((a for a in release.get("assets", []) if a.get("name") == name), None)
    if not asset:
        log(f"release {version} has no {name}")
        return None
    url = asset["browser_download_url"]
    if not url.startswith(f"https://github.com/{REPO}/releases/download/"):
        log(f"unexpected download address for {name}; skipped")
        return None
    root.mkdir(parents=True, exist_ok=True)
    tmp_zip = root / f"{version}.download"
    tmp_dir = root / f"{version}.partial"
    shutil.rmtree(tmp_dir, ignore_errors=True)
    h = hashlib.sha256()
    with _get(url, timeout=120) as r, open(tmp_zip, "wb") as f:
        while chunk := r.read(1 << 20):
            h.update(chunk)
            f.write(chunk)
    digest = str(asset.get("digest") or "")
    if digest.startswith("sha256:") and digest[7:].lower() != h.hexdigest():
        tmp_zip.unlink(missing_ok=True)
        log(f"{name}: checksum mismatch; skipped")
        return None
    with zipfile.ZipFile(tmp_zip) as z:
        for m in z.namelist():
            p = Path(m)
            if p.is_absolute() or ".." in p.parts:
                raise ValueError(f"unsafe path in {name}: {m}")
        z.extractall(tmp_dir)
    tmp_zip.unlink(missing_ok=True)
    if not (tmp_dir / EXE).is_file():
        shutil.rmtree(tmp_dir, ignore_errors=True)
        log(f"{name} does not contain {EXE}")
        return None
    shutil.rmtree(target, ignore_errors=True)
    tmp_dir.rename(target)
    (target / ".complete").write_text(time.strftime("%Y-%m-%d %H:%M:%S"))
    log(f"version {version} downloaded; it will be used from the next new chat")
    return target


def prune(keep: set[str]) -> None:
    """Remove old builds (those in use can't be deleted on Windows and are left for next time)."""
    root = app_root()
    if not root.is_dir():
        return
    for d in root.iterdir():
        if d.name not in keep:
            if d.is_dir():
                shutil.rmtree(d, ignore_errors=True)
            else:
                d.unlink(missing_ok=True)


def check_now(current: str = __version__) -> Path | None:
    save_state(last_update_check=time.time())
    release = latest_release()
    latest = str(release["tag_name"]).lstrip("v") if release else None
    revoked = revoke_newer_than(latest)
    if revoked:
        log(f"withdrawn on GitHub, will not be used again: {', '.join(revoked)}")
    installed = download_and_install(release, current) if release else None
    newest = best_installed(current)
    keep = {current} | ({newest.name} if newest else set())
    prune(keep)
    return installed


def start_background() -> None:
    """Call once the server is starting: mark this build healthy later and look for an update."""
    if not enabled():
        return
    _mark_ok_later()

    def worker():
        try:
            time.sleep(5)
            last = float(load_state().get("last_update_check") or 0)
            if time.time() - last < CHECK_EVERY_S:
                return
            check_now()
        except Exception as e:  # noqa: BLE001 - an update problem must never affect the plugin
            log(f"update check failed: {e}")

    threading.Thread(target=worker, daemon=True, name="updater").start()
