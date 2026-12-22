from datetime import datetime

from openpyxl import Workbook, load_workbook

from outlook_mcp.orders import OrderTracker
from outlook_mcp.overview import TEXT, build_overview

BANDS = tuple(v for k, v in TEXT["en"].items() if k.startswith("s_"))

NOW = datetime(2026, 12, 22, 10, 0)


def _cells(ws):
    return [[c.value for c in r] for r in ws.iter_rows()]


def _section_rows(ws, title_start):
    """Order numbers (column B) listed under the band whose text starts with title_start."""
    out, inside = [], False
    for row in _cells(ws)[7:]:
        first = str(row[0] or "")
        if row[1] is None and first.startswith(BANDS):
            inside = first.startswith(title_start)
            continue
        if inside and row[1]:
            out.append(row[1])
    return out


def _tracker(tmp_path):
    p = tmp_path / "t.xlsx"
    t = OrderTracker(p)
    t.record([
        {"order_no": "LATE-1", "status": "Confirmed", "delivery_date": "2026-12-10"},
        {"order_no": "WAIT-1", "status": "New", "delivery_date": "2027-01-05"},
        {"order_no": "PART-1", "status": "New"},
        {"order_no": "DONE-OLD", "status": "Delivered", "arrived_date": "2026-10-01"},
        {"order_no": "GONE", "status": "Cancelled"},
    ], {}, {})
    t.record_deliveries([
        {"delivery_note_no": "N1", "order_no": "PART-1", "delivery_date": "2026-12-16", "complete": False,
         "lines": [{"item": "Silicone", "quantity": 45, "condition": "Partial", "notes": "ordered 46"}]},
        {"delivery_note_no": "N2", "supplier": "Tools SIA", "delivery_date": "2026-12-21",
         "lines": [{"item": "Drill", "quantity": 2}, {"item": "Tape", "quantity": 12}]},
    ])
    return p, t


def test_overview_groups_orders(tmp_path):
    p, _ = _tracker(tmp_path)
    wb = load_workbook(p)
    build_overview(wb, NOW)
    ws = wb["Overview"]
    assert wb.sheetnames[:2] == ["Overview", "Incoming goods"]
    assert _section_rows(ws, "PROMISED DATE PASSED") == ["LATE-1"]
    assert _section_rows(ws, "WAITING") == ["WAIT-1"]
    assert _section_rows(ws, "PARTLY") == ["PART-1"]
    assert _section_rows(ws, "DELIVERY NOTE WITHOUT") == ["DN N2"]
    flat = [v for row in _cells(ws) for v in row]
    assert "DONE-OLD" not in flat and "GONE" not in flat
    part = next(row for row in _cells(ws) if row[1] == "PART-1")
    assert part[9] == "N1" and "Partial" in part[10]


def test_incoming_goods_by_week(tmp_path):
    p, _ = _tracker(tmp_path)
    wb = load_workbook(p)
    build_overview(wb, NOW)
    rows = _cells(wb["Incoming goods"])
    weeks = [r[0] for r in rows if isinstance(r[0], str) and r[0].startswith("Week")]
    assert weeks[0].startswith("Week 52, 2026") and weeks[1].startswith("Week 51, 2026")
    note_rows = [r for r in rows if r[2] in ("N1", "N2") and "line" in str(r[7])]
    assert [r[10] for r in note_rows] == ["No order - fill in", "Problems"]
    # every line carries its delivery's supplier and order, so a filter keeps them together
    drill = next(r for r in rows if r[7] == "Drill")
    assert drill[1] == "Tools SIA" and drill[2] == "N2"


def test_overview_sheets_have_filters(tmp_path):
    p, _ = _tracker(tmp_path)
    wb = load_workbook(p)
    build_overview(wb, NOW)
    assert wb["Overview"].auto_filter.ref.startswith("A7:M")
    assert wb["Incoming goods"].auto_filter.ref.startswith("A7:L")


def test_latvian_workbook_gets_latvian_sheets(tmp_path):
    p, t = _tracker(tmp_path)
    wb = load_workbook(p)
    wb.create_sheet("Instrukcija")
    wb.save(p)
    t.record([], {}, {})  # any save rebuilds the overview
    wb = load_workbook(p)
    assert wb.sheetnames[:2] == ["Pārskats", "Ienākošās preces"]
    assert "Overview" not in wb.sheetnames and "Incoming goods" not in wb.sheetnames


def test_empty_workbook_overview(tmp_path):
    wb = Workbook()
    wb.active.title = "Orders"
    wb["Orders"].append(["Order No"])
    wb.create_sheet("Arrived Orders").append(["Arrival Date"])
    build_overview(wb, NOW)
    assert wb.sheetnames[:2] == ["Overview", "Incoming goods"]
