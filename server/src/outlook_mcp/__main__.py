"""Entry point.

  outlook-mcp            run the MCP server over stdio (what Claude starts)
  outlook-mcp --check    connect to Outlook, print status and folders, then exit
  outlook-mcp --update-now   download a newer version from GitHub now
"""

from __future__ import annotations

import json
import sys


def check() -> int:
    from .backend import create_backend
    from .config import load_settings
    from .service import MailService

    if sys.platform == "win32":
        import pythoncom

        pythoncom.CoInitialize()
    settings = load_settings()
    svc = MailService(create_backend(settings), settings)
    print(json.dumps(svc.status(), indent=2, ensure_ascii=False))
    folders = svc.list_folders(include_excluded=True)["folders"]
    print(f"\n{len(folders)} mail folders:")
    for f in folders:
        flag = " (sent)" if f["is_sent"] else (" (skipped by default)" if f["excluded_by_default"] else "")
        print(f"  {f['item_count']:>7}  {f['path']}{flag}")
    recent = svc.list_messages(None, None, None, None, False, 5)["messages"]
    print("\n5 newest emails:")
    for m in recent:
        print(f"  {m['date']}  {m['direction']:<8}  {m['subject'][:70]}")
    return 0


def main() -> None:
    if "--version" in sys.argv:
        from . import __version__

        print(__version__)
        return
    if "--check" in sys.argv:
        sys.exit(check())
    if "--update-now" in sys.argv:
        sys.exit(update_now())
    from . import updater

    updater.maybe_run_newer()  # returns only if this build is the one to serve
    updater.start_background()
    from .server import main_stdio

    main_stdio()


def update_now() -> int:
    """Check GitHub for a newer version and download it now (for troubleshooting)."""
    from . import __version__, updater

    print(f"Installed: {__version__}. Checking https://github.com/{updater.REPO}/releases ...")
    got = updater.check_now()
    newest = updater.best_installed()
    if got or newest:
        print(f"Version {(got or newest).name} is ready; it is used from the next new chat in Claude.")
    else:
        print("No newer version.")
    return 0


if __name__ == "__main__":
    main()
