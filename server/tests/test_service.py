import pytest

from outlook_mcp.backend import OutlookError


def test_folder_resolution(svc):
    paths = [f.path for f in svc.resolve_folders(["Inbox"])]
    assert paths == ["\\\\me@example.com\\Inbox", "\\\\me@example.com\\Inbox\\Customers"]
    assert all("Deleted" not in f.path for f in svc.resolve_folders(None))
    with pytest.raises(OutlookError):
        svc.resolve_folders(["Nope"])


def test_scan_record_rescan(svc):
    first = svc.scan_candidates(None, None, None, None, None, False, True, 25, False)
    assert first["needs_start_date"] and "candidates" not in first  # never scans the whole history by accident
    svc.set_start_date("2025-01-01")
    res = svc.scan_candidates(None, None, None, None, None, False, True, 25, False)
    assert res["reading_emails_since"] == "2025-01-01"
    subjects = [c["subject"] for c in res["candidates"]]
    # keyword hits across Inbox, subfolders, Sent and archive; oldest first
    assert subjects[0] == "Order 2025-77 invoice"
    assert "Pasūtījums Nr. 55/2026" in subjects
    assert "Team lunch on Friday" not in subjects  # no keyword
    assert "Order SPAM-1" not in subjects  # Deleted Items skipped
    assert "Accepted: Order review meeting" not in subjects  # meeting response, not mail
    directions = {c["subject"]: c["direction"] for c in res["candidates"]}
    assert directions["Pasūtījums Nr. 55/2026"] == "outgoing"

    ids = {c["subject"]: c["id"] for c in res["candidates"]}
    first = ids["Order PO-1001 - 20 pcs aluminium profiles"]
    out = svc.record_orders(
        [{"order_no": "PO-1001", "status": "New", "source_message_ids": [first]}],
        [first, ids["Order 2025-77 invoice"]], None)
    assert out["created"] == ["PO-1001"] and out["emails_logged"] == 2

    again = svc.scan_candidates(None, None, None, None, None, False, True, 25, False)
    assert again["already_processed"] == 2
    assert first not in [c["id"] for c in again["candidates"]]


def test_scan_since_and_all_mail(svc):
    res = svc.scan_candidates(None, "2026-11-04", None, None, None, True, True, 25, False)
    assert {c["subject"] for c in res["candidates"]} == {
        "Pasūtījums Nr. 55/2026", "Team lunch on Friday", "Shipment notice for PO-1001"}


def test_get_messages_and_attachment(svc, tmp_path):
    msgs = svc.list_messages(["Sent Items"], None, None, ["pasūt"], True, 10)["messages"]
    (m,) = msgs
    full = svc.get_messages([m["id"]], None, True)
    assert "untrusted" in full["note"]
    assert full["messages"][0]["attachments"][0]["name"] == "order-55.csv"
    att = svc.attachment_text(m["id"], 1, 1000, tmp_path)
    assert "granulas\t500\tkg" in att["text"]
    saved = svc.save_attachments(m["id"], str(tmp_path / "keep"), None)["saved"]
    assert saved[0].endswith("order-55.csv")


def test_quoted_reply_removed(svc):
    m = next(x for x in svc.list_messages(["Sent Items"], None, None, None, True, 10)["messages"] if x["subject"].startswith("RE:"))
    body = svc.get_messages([m["id"]], None, True)["messages"][0]["body"]
    assert body.endswith("ship on 2026-11-18.")


def test_unknown_ids(svc):
    with pytest.raises(OutlookError):
        svc.get_messages(["mdeadbeef"], None, True)
    res = svc.record_orders([], ["mdeadbeef"], None)
    assert res["unknown_message_ids"] == ["mdeadbeef"]


def test_relative_tracker_rejected(svc):
    from outlook_mcp.orders import TrackerError

    with pytest.raises(TrackerError):
        svc.tracker_info("orders.xlsx")


def test_set_tracker_file_persists_and_reports_onedrive(svc, tmp_path, monkeypatch):
    import json
    import os

    from outlook_mcp.config import load_settings
    from outlook_mcp.orders import TrackerError

    od = tmp_path / "OneDrive - Contoso"
    (od / "Orders").mkdir(parents=True)
    monkeypatch.setenv("OneDriveCommercial", str(od))
    target = od / "Orders" / "Pasutijumi"  # extension added automatically
    res = svc.set_tracker_file(f'"{target}"')  # quotes from "Copy as path" are fine
    assert res["changed"] and res["path"].endswith("Pasutijumi.xlsx")
    assert "OneDrive - Contoso" in res["location"]
    cfg = json.loads(open(os.environ["OUTLOOK_MCP_CONFIG"], encoding="utf-8").read())
    assert cfg["tracker_path"].endswith("Pasutijumi.xlsx")

    monkeypatch.setenv("OUTLOOK_MCP_TRACKER", str(tmp_path / "from-extension.xlsx"))
    assert load_settings().tracker_path.name == "Pasutijumi.xlsx"  # the user's choice wins over the default

    with pytest.raises(TrackerError):
        svc.set_tracker_file(str(tmp_path / "missing-folder" / "x.xlsx"))
    with pytest.raises(TrackerError):
        svc.set_tracker_file(str(tmp_path / "notes.txt"))


def test_dialog_unavailable_off_windows(svc):
    import sys

    from outlook_mcp.dialogs import DialogUnavailable

    if sys.platform != "win32":
        with pytest.raises(DialogUnavailable):
            svc.set_tracker_file(None)


def test_start_date_limits_scans_and_is_remembered(svc):
    from outlook_mcp.config import load_settings

    res = svc.set_start_date("01.11.2026")  # EU format is fine
    assert res["start_date"] == "2026-11-01"
    assert load_settings().start_date.isoformat() == "2026-11-01"
    scan = svc.scan_candidates(None, "2020-01-01", None, None, None, True, True, 25, False)
    assert scan["reading_emails_since"] == "2026-11-01" and "before the import start date" in scan["note"]
    assert all(c["date"] >= "2026-11-01" for c in scan["candidates"])
    assert "Order 2025-77 invoice" not in {c["subject"] for c in scan["candidates"]}
    earlier = svc.set_start_date("2025-01-01")
    assert "older emails" in earlier["message"]
    with pytest.raises(OutlookError):
        svc.set_start_date("next week")
    with pytest.raises(OutlookError):
        svc.set_start_date("2999-01-01")


def test_customer_orders_are_skipped(svc):
    svc.set_start_date("2025-01-01")
    ids = [c["id"] for c in svc.scan_candidates(None, None, None, None, None, False, True, 25, False)["candidates"]]
    res = svc.record_orders([{"order_no": "S-1", "order_type": "Sales", "source_message_ids": ids[:1]},
                             {"order_no": "P-1", "order_type": "Purchase", "source_message_ids": ids[1:2]}],
                            ids[:2], None)
    assert res["created"] == ["P-1"] and res["skipped_customer_orders"] == ["S-1"]
    assert res["emails_logged"] == 2  # the customer-order email still counts as processed


def test_shared_folder_next_to_company_onedrive_counts_as_onedrive(tmp_path, monkeypatch):
    from outlook_mcp.config import describe_location

    own = tmp_path / "OneDrive - Contoso"
    shared = tmp_path / "Contoso" / "Colleague's files - Orders"
    own.mkdir()
    shared.mkdir(parents=True)
    monkeypatch.setenv("OneDriveCommercial", str(own))
    assert describe_location(shared / "uzskaite.xlsx").startswith("Contoso (synced")
    assert describe_location(own / "x.xlsx").startswith("OneDrive - Contoso (synced")
    assert describe_location(tmp_path / "other" / "x.xlsx").startswith("this PC only")


def test_status_reports_plugin_version(svc):
    from outlook_mcp import __version__

    assert svc.status()["plugin_version"] == __version__
