from datetime import datetime

import pytest
from openpyxl import load_workbook

from outlook_mcp.orders import EmailRef, OrderTracker


def email(key, day, direction="incoming", subject="Order"):
    return EmailRef(key, datetime(2026, 11, day, 10, 0), direction, "Anna <a@x>", "me", subject, "\\\\me\\Inbox")


def rows(path, sheet="Orders"):
    ws = load_workbook(path)[sheet]
    hdr = [c.value for c in ws[1]]
    return [dict(zip(hdr, [c.value for c in r])) for r in ws.iter_rows(min_row=2)]


def test_create_then_update_keeps_history(tracker_path):
    t = OrderTracker(tracker_path)
    e1, e2 = email("k1", 3), email("k2", 18, subject="Shipped")
    r = t.record([{"order_no": "PO-1001", "status": "New", "counterparty": "ACME", "amount": 1240.0,
                   "currency": "EUR", "order_date": "2026-11-03", "source_message_keys": ["k1"]}],
                 {"k1": e1}, {"k1": ["PO-1001"]})
    assert r["created"] == ["PO-1001"]
    r = t.record([{"order_no": "po-1001 ", "status": "Shipped", "notes": "Tracking CX1", "source_message_keys": ["k2"]}],
                 {"k2": e2}, {"k2": ["PO-1001"]})
    assert r["updated"] == ["PO-1001"] and not r["created"]

    (row,) = rows(tracker_path)
    assert row["Status"] == "Shipped"
    assert row["Supplier"] == "ACME"  # not erased by an update that lacks it
    assert row["Status History"] == "2026-11-03 New\n2026-11-18 Shipped"
    assert row["Email Count"] == 2
    assert row["Order Date"].date().isoformat() == "2026-11-03"
    assert t.processed_keys() == {"k1", "k2"}


def test_older_email_does_not_overwrite_newer_status(tracker_path):
    t = OrderTracker(tracker_path)
    t.record([{"order_no": "A1", "status": "Delivered", "source_message_keys": ["new"]}], {"new": email("new", 20)}, {"new": ["A1"]})
    t.record([{"order_no": "A1", "status": "Confirmed", "delivery_date": "2026-11-19", "source_message_keys": ["old"]}],
             {"old": email("old", 5)}, {"old": ["A1"]})
    (row,) = rows(tracker_path)
    assert row["Status"] == "Delivered"
    assert row["Delivery Date"] is not None  # blank fields still filled from older mail
    assert row["Status History"].splitlines() == ["2026-11-05 Confirmed", "2026-11-20 Delivered"]


def test_non_order_emails_logged_and_user_columns_preserved(tracker_path):
    t = OrderTracker(tracker_path)
    t.record([{"order_no": "B2", "source_message_keys": ["a"]}], {"a": email("a", 1)}, {"a": ["B2"]})
    wb = load_workbook(tracker_path)
    ws = wb["Orders"]
    ws.cell(1, ws.max_column + 1, "My Comment")
    ws.cell(2, ws.max_column, "call them")
    wb.save(tracker_path)

    t.record([{"order_no": "B2", "status": "Paid", "extra": {"Invoice No": "INV-9"}, "source_message_keys": ["b"]}],
             {"b": email("b", 2), "c": email("c", 2)}, {"b": ["B2"], "c": []})
    (row,) = rows(tracker_path)
    assert row["My Comment"] == "call them" and row["Invoice No"] == "INV-9"
    assert "Processed Emails" not in load_workbook(tracker_path).sheetnames  # kept on this PC, not in the workbook
    processed = t._read_processed()
    assert [p["result"] for p in processed] == ["order", "order", "not an order"]
    assert t.processed_keys() == {"a", "b", "c"}
    info = t.info()
    assert info["orders"] == 1 and info["processed_emails"] == 3 and info["orders_by_status"] == {"Paid": 1}


def test_info_without_file(tracker_path):
    assert OrderTracker(tracker_path).info()["exists"] is False


def test_bad_workbook_is_reported(tracker_path):
    from outlook_mcp.orders import TrackerError

    tracker_path.write_text("not excel")
    with pytest.raises(TrackerError):
        OrderTracker(tracker_path).record([], {}, {})


def test_backup_and_retry_on_lock(tracker_path, tmp_path, monkeypatch):
    import os

    import outlook_mcp.orders as om

    t = OrderTracker(tracker_path, backup_dir=tmp_path / "bk", keep_backups=2)
    t.retry_delay = 0
    t.record([{"order_no": "C3", "source_message_keys": ["a"]}], {"a": email("a", 1)}, {"a": ["C3"]})
    assert not list((tmp_path / "bk").glob("*")) if (tmp_path / "bk").exists() else True  # nothing to back up yet

    real_replace, calls = os.replace, {"n": 0}

    def flaky_replace(src, dst):  # OneDrive holding the file for a moment
        calls["n"] += 1
        if calls["n"] < 3:
            raise PermissionError("locked")
        return real_replace(src, dst)

    monkeypatch.setattr(om.os, "replace", flaky_replace)
    for day in (2, 3, 4):
        t.record([{"order_no": "C3", "status": f"S{day}", "source_message_keys": [f"k{day}"]}],
                 {f"k{day}": email(f"k{day}", day)}, {f"k{day}": ["C3"]})
    assert calls["n"] >= 3
    backups = sorted((tmp_path / "bk").glob("Orders *.xlsx"))
    assert 1 <= len(backups) <= 2  # pruned to keep_backups
    assert not list(tracker_path.parent.glob("~$tracker-*"))  # temp files cleaned up


def test_list_orders_filters(tracker_path):
    t = OrderTracker(tracker_path)
    t.record([
        {"order_no": "D1", "status": "Confirmed", "delivery_date": "2020-01-01", "counterparty": "ACME", "source_message_keys": ["a"]},
        {"order_no": "D2", "status": "Delivered", "delivery_date": "2020-01-01", "source_message_keys": ["a"]},
        {"order_no": "D3", "status": "New", "delivery_date": "2999-01-01", "project_no": "A26-01", "source_message_keys": ["a"]},
    ], {"a": email("a", 1)}, {"a": ["D1", "D2", "D3"]})
    assert [o["Order No"] for o in t.list_orders(overdue_only=True)["orders"]] == ["D1"]
    assert {o["Order No"] for o in t.list_orders(open_only=True)["orders"]} == {"D1", "D3"}
    assert [o["Order No"] for o in t.list_orders(search="a26-01")["orders"]] == ["D3"]
    assert t.list_orders(statuses=["delivered"])["total"] == 1
    assert t.list_orders()["orders"][0]["Delivery Date"] == "2020-01-01"


def test_deliveries_mark_orders_and_dedupe(tracker_path):
    t = OrderTracker(tracker_path)
    t.record([{"order_no": "G-1", "status": "Confirmed", "delivery_date": "2026-11-25", "source_message_keys": ["a"]}],
             {"a": email("a", 1)}, {"a": ["G-1"]})
    note = {"delivery_date": "2026-11-26", "delivery_note_no": "PZ 100", "supplier": "Glass SIA", "order_no": "G-1",
            "project_no": "A26-01",
            "lines": [{"item": "Sealed unit 4-16-4", "quantity": 12, "unit": "pcs"},
                      {"item": "Sealed unit 6-12-6", "quantity": 2, "unit": "pcs", "condition": "Damaged"}]}
    r = t.record_deliveries([note])
    assert r["lines_added"] == 2 and r["orders_marked_arrived"] == ["G-1"]
    again = t.record_deliveries([note])  # same photo recorded twice
    assert again["lines_added"] == 0 and again["duplicate_lines_skipped"] == 2

    (order,) = rows(tracker_path)
    assert order["Status"] == "Delivered" and order["Arrived Date"].date().isoformat() == "2026-11-26"
    assert order["Project No"] == "A26-01" and "Damaged" in order["Notes"]
    assert order["Status History"].splitlines()[-1] == "2026-11-26 Delivered"
    lines = rows(tracker_path, "Arrived Orders")
    assert [ln["Condition"] for ln in lines] == ["OK", "Damaged"]

    r = t.record_deliveries([{"delivery_note_no": "PZ 101", "supplier": "Hardware SIA", "order_no": "H-9",
                              "complete": False, "lines": [{"item": "Hinges", "quantity": 50}]}])
    assert r["orders_created_from_delivery"] == ["H-9"]
    h9 = next(o for o in rows(tracker_path) if o["Order No"] == "H-9")
    assert h9["Status"] == "Partially delivered" and h9["Supplier"] == "Hardware SIA"


def test_contacts_added_once_and_never_overwritten(tracker_path):
    from openpyxl import load_workbook

    t = OrderTracker(tracker_path)
    e1, e2 = email("a", 3), email("b", 9)
    t.record([], {"a": e1}, {"a": []}, contacts=[
        {"company": "Glass SIA", "name": "Jānis Ozols", "email": "Janis@Glass.example", "phone": "+371 6700 0000",
         "supplies": "glass", "source_message_keys": ["a"]}])
    wb = load_workbook(tracker_path)
    ws = wb["Supplier Contacts"]
    hdr = [c.value for c in ws[1]]
    ws.cell(2, hdr.index("Phone") + 1, "+371 6711 1111")  # user corrected the phone by hand
    wb.save(tracker_path)

    r = t.record([], {"b": e2}, {"b": []}, contacts=[
        {"email": "janis@glass.example", "phone": "+371 6799 9999", "mobile": "+371 2000 0000",
         "supplies": "Glass, sealed units", "source_message_keys": ["b"]}])
    assert r["contacts_updated"] == ["Jānis Ozols"] and not r["contacts_added"]
    (c,) = rows(tracker_path, "Supplier Contacts")
    assert c["Phone"] == "+371 6711 1111"  # user's correction kept
    assert c["Mobile"] == "+371 2000 0000"  # empty field filled
    assert c["Supplies"] == "glass, sealed units"
    assert c["Email"] == "janis@glass.example"
    assert c["First Seen"].day == 3 and c["Last Email"].day == 9
    assert load_workbook(tracker_path).sheetnames == ["Overview", "Incoming goods", "Orders", "Arrived Orders",
                                                      "Supplier Contacts"]


def test_old_processed_sheet_moves_to_this_pc(tracker_path):
    from openpyxl import Workbook, load_workbook

    wb = Workbook()
    wb.active.title = "Orders"
    wb["Orders"].append(["Order No", "Status"])
    ps = wb.create_sheet("Processed Emails")
    ps.append(["Message Key", "Email Date", "Result"])
    ps.append(["old-1", datetime(2026, 11, 2, 9, 0), "not an order"])
    wb.create_sheet("My notes")
    wb.save(tracker_path)
    t = OrderTracker(tracker_path)
    assert t.processed_keys() == {"old-1"}  # read from the sheet before it is moved
    t.record_contacts([{"company": "X", "name": "Y"}], {})
    assert load_workbook(tracker_path).sheetnames == ["Overview", "Incoming goods", "Orders", "Arrived Orders",
                                                      "Supplier Contacts", "My notes"]
    assert t.processed_keys() == {"old-1"} and t.info()["processed_emails"] == 1
    assert t.processed_file.parent == t.state_dir and t.processed_file.exists()


def test_old_customer_supplier_column_is_renamed(tracker_path):
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.title = "Orders"
    ws.append(["Order No", "Type", "Customer / Supplier", "Status"])
    ws.append(["K1", "Purchase", "Glass SIA", "New"])
    wb.save(tracker_path)
    OrderTracker(tracker_path).record([{"order_no": "K1", "status": "Confirmed", "source_message_keys": ["a"]}],
                                      {"a": email("a", 2)}, {"a": ["K1"]})
    (row,) = rows(tracker_path)
    assert row["Supplier"] == "Glass SIA" and "Customer / Supplier" not in row
    assert row["Type"] == "Purchase"  # the user's old column is left alone


def test_delivery_without_known_order_creates_row_to_fill_in(tmp_path):
    from openpyxl import load_workbook

    from outlook_mcp.orders import FILL_IN_MARKER, OrderTracker

    t = OrderTracker(tmp_path / "t.xlsx")
    res = t.record_deliveries([
        {"delivery_note_no": "DN-77", "supplier": "Screws Ltd", "delivery_date": "2026-12-10",
         "lines": [{"item": "Screws 4x40", "quantity": 500, "unit": "pcs"}]},
        {"delivery_note_no": "N5", "supplier": "Glass Ltd", "order_no": "X-9",
         "lines": [{"item": "Glass", "quantity": 2}]},
    ])
    assert sorted(res["orders_created_from_delivery"]) == ["DN DN-77", "X-9"] and res["note"]
    orders = {o["Order No"]: o for o in t.list_orders()["orders"]}
    o = orders["DN DN-77"]
    assert FILL_IN_MARKER in o["Notes"] and o["Supplier"] == "Screws Ltd" and o["Status"] == "Delivered"
    assert o["Items / Description"] == "Screws 4x40 500 pcs" and o["Arrived Date"] == "2026-12-10"
    assert {d["Order No"] for d in t._rows("Arrived Orders")} == {"DN DN-77", "X-9"}
    ws = load_workbook(t.path)["Orders"]
    assert sum(FILL_IN_MARKER in str(r.formula) for cf in ws.conditional_formatting for r in cf.rules) == 1

    # a second delivery for an order already on file does not ask for filling in again, and the rule isn't duplicated
    res = t.record_deliveries([{"delivery_note_no": "N6", "order_no": "X-9", "lines": [{"item": "Frame", "quantity": 1}]}])
    assert res["orders_created_from_delivery"] == [] and res["note"] is None
    ws = load_workbook(t.path)["Orders"]
    assert sum(FILL_IN_MARKER in str(r.formula) for cf in ws.conditional_formatting for r in cf.rules) == 1


def test_rows_marked_by_earlier_versions_stay_highlighted(tmp_path):
    from openpyxl import load_workbook

    from outlook_mcp.orders import OLD_FILL_IN_MARKERS, OrderTracker

    t = OrderTracker(tmp_path / "t.xlsx")
    t.record_deliveries([{"delivery_note_no": "N1", "lines": [{"item": "x", "quantity": 1}]}])
    formulas = [str(r.formula) for cf in load_workbook(t.path)["Orders"].conditional_formatting for r in cf.rules]
    assert any(all(m in f for m in OLD_FILL_IN_MARKERS) for f in formulas)
