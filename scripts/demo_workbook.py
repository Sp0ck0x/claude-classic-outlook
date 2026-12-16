"""Build a demo tracker with fictional data, using the plugin's own code (for screenshots and trying it out).

  python scripts/demo_workbook.py . demo.xlsx
"""
import importlib.util
import sys
from datetime import date, datetime, timedelta
from pathlib import Path

repo = Path(sys.argv[1]); out = Path(sys.argv[2])
sys.path.insert(0, str(repo / "server" / "src"))
spec = importlib.util.spec_from_file_location("mt", repo / "scripts" / "make_template.py")
mt = importlib.util.module_from_spec(spec); spec.loader.exec_module(mt)
from outlook_mcp.orders import EmailRef, OrderTracker  # noqa: E402

out.unlink(missing_ok=True)
mt.build(out, "en")
t = OrderTracker(out)
today = date.today()
d = lambda n: (today + timedelta(days=n)).isoformat()  # noqa: E731
emails, results, orders = {}, {}, []
spec_rows = [
    ("PO-4471", "P26-014", "Nordglass Ltd", "Anna Berg", -30, "Insulated glass units 4-16-4, 24 pcs", 24, 6840, "Confirmed", 5),
    ("PO-4472", "P26-014", "Baltic Hardware", "Mark Lee", -28, "Window handles, white, 120 pcs", 120, 1380, "Delivered", -10),
    ("PO-4480", "P26-017", "ProfilTech GmbH", "Jonas Weber", -20, "PVC profiles 70 mm, 360 m", 360, 4950, "Shipped", 2),
    ("PO-4485", "P26-017", "Sealco", "Laura Kim", -15, "EPDM gaskets, 800 m", 800, 920, "Confirmed", -3),
    ("P26-021 Glass", "P26-021", "Nordglass Ltd", "Anna Berg", -9, "Laminated glass 44.2, 12 pcs", 12, 3120, "New", 14),
    ("PO-4490", "P26-021", "Baltic Hardware", "Mark Lee", -5, "Tilt-and-turn fittings, 40 sets", 40, 2200, "In production", 9),
    ("PO-4493", "P26-022", "FixPoint Fasteners", "Ola Nilsen", -2, "Frame anchors 10x132, 1000 pcs", 1000, 410, "Invoiced", -1),
]
for i, (no, prj, sup, contact, od, desc, qty, amt, st, dd) in enumerate(spec_rows):
    k = f"k{i}"
    emails[k] = EmailRef(k, datetime.combine(today + timedelta(days=od), datetime.min.time()).replace(hour=9),
                         "outgoing", "me@example.com", f"{contact.split()[0].lower()}@example.com", f"Order {no}", "Sent Items")
    results[k] = [no]
    orders.append({"order_no": no, "project_no": prj, "counterparty": sup, "contact": contact, "order_date": d(od),
                   "description": desc, "quantity": qty, "amount": amt, "currency": "EUR", "delivery_date": d(dd),
                   "status": st, "source_message_ids": [k], "last_update": d(min(od + 2, 0))})
contacts = [{"company": "Nordglass Ltd", "name": "Anna Berg", "position": "Sales manager", "email": "anna@nordglass.example",
             "phone": "+46 8 555 0101", "supplies": "Glass"},
            {"company": "Baltic Hardware", "name": "Mark Lee", "position": "Key account", "email": "mark@baltichw.example",
             "phone": "+371 6 555 0102", "supplies": "Hardware"},
            {"company": "ProfilTech GmbH", "name": "Jonas Weber", "email": "j.weber@profiltech.example",
             "phone": "+49 30 555 0103", "supplies": "PVC profiles"},
            {"company": "Sealco", "name": "Laura Kim", "email": "laura@sealco.example", "supplies": "Gaskets"},
            {"company": "FixPoint Fasteners", "name": "Ola Nilsen", "email": "ola@fixpoint.example", "supplies": "Fasteners"}]
t.record(orders, emails, results, contacts)
t.record_deliveries([
    {"delivery_date": d(-10), "delivery_note_no": "DN-88213", "supplier": "Baltic Hardware", "order_no": "PO-4472",
     "lines": [{"item_code": "WH-120W", "item": "Window handle, white", "quantity": 118, "unit": "pcs", "condition": "OK"},
               {"item_code": "WH-120W", "item": "Window handle, white", "quantity": 2, "unit": "pcs", "condition": "Damaged",
                "notes": "Scratched"}]},
    {"delivery_date": d(-1), "delivery_note_no": "77-0412", "supplier": "FixPoint Fasteners",
     "lines": [{"item_code": "FA-10132", "item": "Frame anchor 10x132", "quantity": 1000, "unit": "pcs", "condition": "OK"}]},
])
print(out)
