import importlib.util
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

from outlook_mcp.orders import EmailRef, OrderTracker

ROOT = Path(__file__).resolve().parents[2]


def _make_template():
    spec = importlib.util.spec_from_file_location("make_template", ROOT / "scripts" / "make_template.py")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def test_template_is_filled_from_row_2_and_keeps_extras(tmp_path):
    p = _make_template().build(tmp_path / "t.xlsx")
    assert load_workbook(p).sheetnames == ["Overview", "Incoming goods", "Orders", "Arrived Orders",
                                           "Supplier Contacts", "Instructions"]
    t = OrderTracker(p)
    e = EmailRef("k1", datetime(2026, 12, 1), "Sent", "me", "s@x.lv", "A26-01 Stikli", "Sent")
    t.record([{"order_no": "A26-01 Stikli", "counterparty": "Stikli SIA", "source_message_ids": ["k1"]}],
             {"k1": e}, {"k1": ["A26-01 Stikli"]}, [{"company": "Stikli SIA", "email": "s@x.lv"}])
    t.record_deliveries([{"delivery_note_no": "PZ1", "order_no": "A26-01 Stikli",
                          "lines": [{"item": "Stikls", "quantity": 5, "condition": "OK"}]}])
    wb = load_workbook(p)
    for sheet in ("Orders", "Arrived Orders", "Supplier Contacts"):
        assert wb[sheet]["A2"].value and wb[sheet]["A3"].value is None, sheet
    assert wb["Orders"].data_validations.dataValidation and len(wb["Orders"].conditional_formatting)
    info = t.info()
    assert info["arrived_order_lines"] == 1 and info["supplier_contacts"] == 1


def test_latvian_instructions_sheet(tmp_path):
    p = _make_template().build(tmp_path / "lv.xlsx", "lv")
    wb = load_workbook(p)
    assert wb.sheetnames[-1] == "Instrukcija"
    assert [c.value for c in wb["Orders"][1]][:2] == ["Order No", "Project No"]  # headers stay English
