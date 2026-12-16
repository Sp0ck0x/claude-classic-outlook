import pytest

from outlook_mcp.config import Settings
from outlook_mcp.fake_backend import FakeBackend
from outlook_mcp.service import MailService


@pytest.fixture(autouse=True)
def isolated_env(tmp_path, monkeypatch):
    """Keep config.json and backups inside the test's temp folder."""
    monkeypatch.setenv("OUTLOOK_MCP_CONFIG", str(tmp_path / "cfg" / "config.json"))
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "localappdata"))
    for var in ("OneDrive", "OneDriveCommercial", "OneDriveConsumer"):
        monkeypatch.delenv(var, raising=False)


@pytest.fixture
def tracker_path(tmp_path):
    return tmp_path / "Orders.xlsx"


@pytest.fixture
def svc(tracker_path):
    s = Settings(tracker_path=tracker_path, backend="fake")
    return MailService(FakeBackend(s), s)
