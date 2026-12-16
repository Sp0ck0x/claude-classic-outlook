import runpy
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]


def test_versions_consistent():
    mod = runpy.run_path(str(ROOT / "scripts" / "bump_version.py"))
    assert len(set(mod["versions"]().values())) == 1, mod["versions"]()
