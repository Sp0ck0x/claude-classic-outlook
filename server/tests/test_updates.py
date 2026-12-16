import hashlib
import io
import zipfile

import pytest

from outlook_mcp import changelog, updater

CHANGELOG = """# Changes

## 0.6.0

- New thing

## 0.5.0

- Auto update

## 0.4.0

- Start date
"""


@pytest.fixture
def notes_file(tmp_path, monkeypatch):
    p = tmp_path / "CHANGELOG.md"
    p.write_text(CHANGELOG, encoding="utf-8")
    monkeypatch.setattr(changelog, "changelog_path", lambda: p)
    return p


def test_parse_changelog():
    assert changelog.parse_changelog(CHANGELOG) == {"0.6.0": "- New thing", "0.5.0": "- Auto update",
                                                    "0.4.0": "- Start date"}


def test_repo_changelog_has_current_version():
    from outlook_mcp import __version__

    assert __version__ in changelog.notes(), "add a section for this version to CHANGELOG.md"


def test_whats_new_shown_once_then_after_each_update(notes_file):
    first = changelog.WhatsNew("0.5.0").attach({"ok": 1})
    assert first["whats_new"]["notes"] == "0.5.0:\n- Auto update" and first["ok"] == 1
    assert changelog.WhatsNew("0.5.0").attach({"ok": 1}) == {"ok": 1}  # already seen
    w = changelog.WhatsNew("0.6.0")
    r = w.attach({"a": 1})
    assert r["whats_new"]["previous_version"] == "0.5.0" and r["whats_new"]["notes"] == "0.6.0:\n- New thing"
    assert w.attach({"a": 2}) == {"a": 2}  # only the first result of a session
    assert changelog.load_state()["last_seen_version"] == "0.6.0"


def test_whats_new_skips_non_dict_results(notes_file):
    w = changelog.WhatsNew("0.5.0")
    assert w.attach(["x"]) == ["x"]
    assert "whats_new" in w.attach({})


def _zip(files: dict[str, bytes]) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        for name, data in files.items():
            z.writestr(name, data)
    return buf.getvalue()


class _Resp(io.BytesIO):
    def __enter__(self):
        return self

    def __exit__(self, *a):
        self.close()


def _release(version, data, digest=True, url=None):
    name = f"outlook-mcp-windows-{version}.zip"
    asset = {"name": name, "browser_download_url": url or
             f"https://github.com/{updater.REPO}/releases/download/v{version}/{name}"}
    if digest:
        asset["digest"] = "sha256:" + hashlib.sha256(data).hexdigest()
    return {"tag_name": f"v{version}", "assets": [asset]}


@pytest.fixture
def served(monkeypatch):
    blobs = {}
    monkeypatch.setattr(updater, "_get", lambda url, timeout=20: _Resp(blobs[url]))
    return blobs


def test_download_install_and_pick_newest(served):
    data = _zip({"outlook-mcp/outlook-mcp.exe": b"exe", "outlook-mcp/_internal/x.dll": b"dll"})
    rel = _release("0.6.0", data)
    served[rel["assets"][0]["browser_download_url"]] = data
    target = updater.download_and_install(rel, current="0.5.0")
    assert target.name == "0.6.0" and (target / ".complete").is_file()
    assert updater.best_installed("0.5.0") == target
    assert updater.best_installed("0.6.0") is None  # not newer than a manually installed 0.6.0
    assert updater.download_and_install(rel, current="0.6.0") is None


def test_failing_build_is_skipped_after_attempts(served):
    data = _zip({"outlook-mcp/outlook-mcp.exe": b"exe"})
    rel = _release("0.6.0", data)
    served[rel["assets"][0]["browser_download_url"]] = data
    target = updater.download_and_install(rel, current="0.5.0")
    (target / ".attempts").write_text(str(updater.MAX_ATTEMPTS))
    assert updater.best_installed("0.5.0") is None
    (target / ".ok").write_text("ok")  # once it has worked, it stays usable
    assert updater.best_installed("0.5.0") == target


def test_bad_checksum_wrong_host_and_unsafe_zip_are_rejected(served):
    data = _zip({"outlook-mcp/outlook-mcp.exe": b"exe"})
    rel = _release("0.6.0", data)
    rel["assets"][0]["digest"] = "sha256:" + "0" * 64
    served[rel["assets"][0]["browser_download_url"]] = data
    assert updater.download_and_install(rel, current="0.5.0") is None

    assert updater.download_and_install(_release("0.6.0", data, url="https://evil.example/x.zip"), "0.5.0") is None

    bad = _zip({"../evil.exe": b"x", "outlook-mcp/outlook-mcp.exe": b"exe"})
    rel = _release("0.6.1", bad)
    served[rel["assets"][0]["browser_download_url"]] = bad
    with pytest.raises(ValueError):
        updater.download_and_install(rel, current="0.5.0")
    assert updater.best_installed("0.5.0") is None


def test_prune_keeps_current_and_newest(tmp_path):
    root = updater.app_root()
    for v in ("0.5.0", "0.5.1", "0.6.0"):
        (root / v).mkdir(parents=True)
    updater.prune({"0.5.1", "0.6.0"})
    assert sorted(p.name for p in root.iterdir()) == ["0.5.1", "0.6.0"]


def test_disabled_off_windows_or_by_setting(monkeypatch):
    assert updater.enabled() is False  # tests don't run as a frozen Windows exe
    monkeypatch.setenv("OUTLOOK_MCP_AUTO_UPDATE", "false")
    assert updater.enabled() is False


@pytest.mark.skipif(__import__("sys").platform == "win32", reason="uses a shell-script stand-in for the exe")
def test_relaunch_passes_the_pipes_and_exit_code(tmp_path, monkeypatch):
    import subprocess
    import sys
    import textwrap

    def make_build(version, body):
        d = updater.app_root() / version
        exe = d / updater.EXE
        exe.parent.mkdir(parents=True)
        exe.write_text(f"#!{sys.executable}\n" + textwrap.dedent(body))
        exe.chmod(0o755)
        (d / ".complete").write_text("x")
        return d

    make_build("9.0.0", """
        import os, sys
        line = sys.stdin.readline()
        sys.stdout.write("child got " + line.upper())
        sys.exit(0 if os.environ.get("OUTLOOK_MCP_UPDATED_CHILD") == "1" else 9)
    """)
    script = textwrap.dedent(f"""
        import sys
        sys.path.insert(0, {str(Path_src())!r})
        from outlook_mcp import updater
        updater.enabled = lambda: True
        updater.maybe_run_newer()
        print("bundled serves")
    """)
    import os

    env = {"LOCALAPPDATA": os.environ["LOCALAPPDATA"], "PATH": "/usr/bin:/bin"}
    r = subprocess.run([sys.executable, "-c", script], input="hello\n", capture_output=True, text=True, env=env)
    assert r.stdout == "child got HELLO\n" and r.returncode == 0, r.stderr

    # A newer build that crashes right away: the bundled one takes over, and after 3 tries it's skipped for good
    make_build("9.1.0", "import sys; sys.exit(3)\n")
    r = subprocess.run([sys.executable, "-c", script], input="", capture_output=True, text=True, env=env)
    assert r.stdout == "bundled serves\n" and "failed to start" in r.stderr
    for _ in range(3):
        subprocess.run([sys.executable, "-c", script], input="", capture_output=True, text=True, env=env)
    assert updater.best_installed("0.5.0").name == "9.0.0"


def Path_src():
    from pathlib import Path

    return Path(updater.__file__).resolve().parents[1]


def test_withdrawn_release_goes_back(served, monkeypatch):
    for v in ("0.6.0", "0.7.0"):
        data = _zip({"outlook-mcp/outlook-mcp.exe": v.encode()})
        rel = _release(v, data)
        served[rel["assets"][0]["browser_download_url"]] = data
        updater.download_and_install(rel, current="0.5.0")
    assert updater.best_installed("0.5.0").name == "0.7.0"

    # 0.7.0 is deleted on GitHub: the latest release is 0.6.0 again
    monkeypatch.setattr(updater, "latest_release", lambda: {"tag_name": "v0.6.0", "assets": []})
    updater.check_now("0.5.0")
    assert updater.best_installed("0.5.0").name == "0.6.0"

    # every release withdrawn: back to the extension's own build
    monkeypatch.setattr(updater, "latest_release", lambda: None)
    updater.check_now("0.5.0")
    assert updater.best_installed("0.5.0") is None


def test_only_published_stable_releases_count(monkeypatch):
    import json as _json

    for rel, ok in (({"tag_name": "v0.6.0"}, True), ({"tag_name": "v0.6.0", "prerelease": True}, False),
                    ({"tag_name": "v0.6.0", "draft": True}, False), ({"tag_name": "v0.6.0-beta"}, False),
                    ({"tag_name": "main"}, False)):
        monkeypatch.setattr(updater, "_get", lambda url, timeout=20, r=rel: _Resp(_json.dumps(r).encode()))
        assert (updater.latest_release() is not None) is ok, rel
