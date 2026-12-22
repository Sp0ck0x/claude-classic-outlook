"""Read-only overview sheets, rebuilt from the data sheets every time the workbook is saved.

  "Overview" / "Pārskats"               orders that need attention: promised date passed without an arrival, waiting, partly delivered,
                                        delivery notes without an order, and what arrived recently
  "Incoming goods" / "Ienākošās preces" delivery notes by week, with their lines

They hold plain values (no formulas), so they look the same in Excel, Excel for the web and on a phone.
The language follows the workbook: a Latvian template (sheet "Instrukcija") gets Latvian overview sheets.
Anything typed into these sheets is overwritten on the next save; data is edited on Orders / Arrived Orders.
"""

from __future__ import annotations

from datetime import date, datetime, timedelta
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .orders import (DELIVERIES_SHEET, DELIVERY_FIELDS, FILL_IN_MARKER, INCOMPLETE_CONDITIONS,
                     OLD_FILL_IN_MARKERS, ORDER_FIELDS, ORDERS_SHEET, normalize_order_no)

RECENT_DAYS = 14        # "arrived recently" on the overview
INCOMING_DAYS = 90      # how far back the incoming-goods sheet goes
SOON_DAYS = 7           # "due within a week"

TEXT = {
    "en": {
        "overview": "Overview", "incoming": "Incoming goods",
        "ov_title": "Orders overview", "in_title": "Incoming goods",
        "updated": "Updated {when} by Claude from the sheets Orders and Arrived Orders. Don't edit here: this sheet "
                   "is rebuilt on every update.",
        "k_open": "Open orders", "k_overdue": "Date passed, not received", "k_soon": f"Due in {SOON_DAYS} days",
        "k_recent": f"Arrived ({RECENT_DAYS} days)", "k_partial": "Partly / problems", "k_fill": "To fill in",
        "s_overdue": "PROMISED DATE PASSED - NO ARRIVAL RECORDED (check whether it came)", "s_partial": "PARTLY DELIVERED OR PROBLEMS", "s_fill":
            "DELIVERY NOTE WITHOUT AN ORDER - fill in on the Orders sheet", "s_waiting": "WAITING FOR DELIVERY",
        "s_recent": f"ARRIVED IN THE LAST {RECENT_DAYS} DAYS",
        "h_ov": ["Delivery", "Order", "Project", "Supplier", "What", "Quantity", "Ordered", "Promised",
                 "Arrived", "Delivery note", "Delivery remarks", "Ordered by", "Order status"],
        "d_overdue": "Not recorded", "d_waiting": "Waiting", "d_nodate": "Waiting (no date)",
        "d_partial": "Partly", "d_problem": "Problem", "d_arrived": "Arrived", "d_fill": "To fill in",
        "none": "Nothing here.",
        "k_notes_week": "Delivery notes this week", "k_notes_30": "Delivery notes (30 days)",
        "k_lines_30": "Lines (30 days)", "k_problems": "With problems (30 days)", "k_noorder": "Without an order",
        "h_in": ["Date", "Supplier", "Delivery note", "Order", "Project", "Ordered by", "Item code", "Item", "Qty", "Unit",
                 "Condition", "Remarks"],
        "week": "Week {w}, {y}  ·  {a} – {b}  ·  {n} delivery note(s)",
        "lines": "{n} line(s)", "ok": "OK", "problems": "Problems", "noorder": "No order - fill in",
        "older": "Older deliveries: see the Arrived Orders sheet.",
        "status": {},
    },
    "lv": {
        "overview": "Pārskats", "incoming": "Ienākošās preces",
        "ov_title": "Pasūtījumu pārskats", "in_title": "Ienākošās preces",
        "updated": "Atjaunots {when} (Claude, no lapām Orders un Arrived Orders). Šeit nelabojiet - lapa tiek "
                   "pārrakstīta katrā atjaunošanā.",
        "k_open": "Atvērti pasūtījumi", "k_overdue": "Datums pagājis, nav saņemts", "k_soon": f"Piegāde {SOON_DAYS} dienās",
        "k_recent": f"Saņemti ({RECENT_DAYS} d.)", "k_partial": "Daļēji / problēmas", "k_fill": "Jāaizpilda",
        "s_overdue": "SOLĪTAIS DATUMS PAGĀJIS - NAV SAŅEMŠANAS ATZĪMES (pārbaudiet, vai atvests)", "s_partial": "DAĻĒJI PIEGĀDĀTI VAI AR PROBLĒMĀM",
        "s_fill": "PAVADZĪME BEZ PASŪTĪJUMA - aizpildiet lapā Orders", "s_waiting": "GAIDA PIEGĀDI",
        "s_recent": f"SAŅEMTI PĒDĒJĀS {RECENT_DAYS} DIENĀS",
        "h_ov": ["Piegāde", "Pasūtījums", "Projekts", "Piegādātājs", "Kas", "Daudzums", "Pasūtīts", "Solītā piegāde",
                 "Saņemts", "Pavadzīme", "Piezīmes par piegādi", "Pasūtītājs", "Pasūtījuma statuss"],
        "d_overdue": "Nav atzīmes", "d_waiting": "Gaida", "d_nodate": "Gaida (nav datuma)",
        "d_partial": "Daļēji", "d_problem": "Problēma", "d_arrived": "Saņemts", "d_fill": "Jāaizpilda",
        "none": "Nav.",
        "k_notes_week": "Pavadzīmes šonedēļ", "k_notes_30": "Pavadzīmes (30 d.)", "k_lines_30": "Pozīcijas (30 d.)",
        "k_problems": "Ar problēmām (30 d.)", "k_noorder": "Bez pasūtījuma",
        "h_in": ["Datums", "Piegādātājs", "Pavadzīme", "Pasūtījums", "Projekts", "Pasūtītājs", "Artikuls", "Prece", "Daudz.",
                 "Mērv.", "Stāvoklis", "Piezīmes"],
        "week": "{y}. g. {w}. nedēļa  ·  {a} – {b}  ·  {n} pavadzīme(s)",
        "lines": "{n} poz.", "ok": "OK", "problems": "Problēmas", "noorder": "Nav pasūtījuma - aizpildīt",
        "older": "Vecākas piegādes - lapā Arrived Orders.",
        "status": {"New": "Jauns", "Confirmed": "Apstiprināts", "In production": "Ražošanā", "Shipped": "Nosūtīts",
                   "Partially delivered": "Daļēji piegādāts", "Delivered": "Piegādāts", "Invoiced": "Rēķins saņemts",
                   "Paid": "Apmaksāts", "Cancelled": "Atcelts", "On hold": "Apturēts"},
        "condition": {"OK": "OK", "Damaged": "Bojāts", "Missing": "Trūkst", "Partial": "Daļēji",
                      "Wrong item": "Nepareiza prece"},
    },
}
LV_MARKERS = {"Instrukcija", "Pārskats", "Ienākošās preces"}
ORDERED_BY_HEADERS = ("Ordered By", "Pasūtītājs")

# colours
NAVY, GREY_TXT = "1F4E78", "595959"
FILL = {k: PatternFill("solid", fgColor=v) for k, v in {
    "red": "F8CBAD", "orange": "FCE4D6", "yellow": "FFF2CC", "green": "E2EFDA", "blue": "DDEBF7",
    "grey": "F2F2F2", "navy": NAVY, "white": "FFFFFF"}.items()}
BAND = {"overdue": "806000", "partial": "C65911", "fill": "BF8F00", "waiting": NAVY, "recent": "548235"}
TILE = {"open": ("blue", NAVY), "overdue": ("yellow", "806000"), "problem": ("red", "C00000"), "soon": ("orange", "C65911"),
        "recent": ("green", "375623"), "partial": ("orange", "C65911"), "fill": ("yellow", "7F6000")}
THIN = Side(style="thin", color="D9D9D9")
LINE = Border(bottom=THIN)


def _lang(wb: Workbook) -> str:
    return "lv" if LV_MARKERS & set(wb.sheetnames) else "en"


def _day(v: Any) -> date | None:
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, str):
        for fmt in ("%Y-%m-%d", "%d.%m.%Y"):
            try:
                return datetime.strptime(v.strip()[:10], fmt).date()
            except ValueError:
                pass
    return None


def _records(ws, fields) -> list[dict]:
    rows = ws.iter_rows(values_only=True)
    hdr = [str(h).strip() if h is not None else "" for h in (next(rows, None) or ())]
    by_header = {h: k for k, h in fields}
    out = []
    for r in rows:
        rec = {}
        for h, v in zip(hdr, r):
            if v in (None, ""):
                continue
            rec[by_header.get(h, h)] = v
        if rec:
            out.append(rec)
    return out


def _fresh_sheet(wb: Workbook, title: str, others: tuple[str, ...], index: int):
    """Replace a sheet (by any of its language names) with an empty one at `index`, keeping its tab colour."""
    for t in (title, *others):
        if t in wb.sheetnames:
            wb.remove(wb[t])
    ws = wb.create_sheet(title, index)
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 100
    return ws


def _title(ws, ncols: int, title: str, sub: str):
    ws.row_dimensions[1].height = 30
    c = ws.cell(1, 1, title)
    c.font = Font(bold=True, size=18, color=NAVY)
    c.alignment = Alignment(vertical="center")
    c = ws.cell(2, 1, sub)
    c.font = Font(italic=True, size=9, color=GREY_TXT)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncols)


def _tiles(ws, row: int, tiles: list[tuple[str, Any, str]]):
    """KPI tiles: (label, value, style key) in pairs of columns."""
    ws.row_dimensions[row].height = 34
    ws.row_dimensions[row + 1].height = 18
    col = 1
    for label, value, key in tiles:
        fill, colour = TILE[key]
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + 1)
        ws.merge_cells(start_row=row + 1, start_column=col, end_row=row + 1, end_column=col + 1)
        v = ws.cell(row, col, value)
        v.font = Font(bold=True, size=20, color=colour)
        lab = ws.cell(row + 1, col, label)
        lab.font = Font(size=9, color=GREY_TXT)
        for r in (row, row + 1):
            for cc in (col, col + 1):
                ws.cell(r, cc).fill = FILL[fill]
                ws.cell(r, cc).alignment = Alignment(horizontal="center", vertical="center")
        col += 2


def _header(ws, row: int, headers: list[str]):
    ws.row_dimensions[row].height = 22
    for i, h in enumerate(headers, 1):
        c = ws.cell(row, i, h)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = FILL["navy"]
        c.alignment = Alignment(vertical="center", wrap_text=True)


def _band(ws, row: int, ncols: int, text: str, colour: str):
    ws.row_dimensions[row].height = 20
    for i in range(1, ncols + 1):
        ws.cell(row, i).fill = PatternFill("solid", fgColor=colour)
    c = ws.cell(row, 1, text)
    c.font = Font(bold=True, color="FFFFFF")
    c.alignment = Alignment(vertical="center")


def _widths(ws, widths: list[float]):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def _print_setup(ws, header_row: int):
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = f"{header_row}:{header_row}"
    ws.freeze_panes = ws.cell(header_row + 1, 1)


def _split_notes(notes: list) -> tuple[str | None, list[str | None]]:
    """Split delivery-note remarks repeated on every line (written once per note) from each line's own remark.

    Lines are stored as "<line remark>; <delivery remark>", so the shared tail goes on the delivery row."""
    parts = [[p.strip() for p in str(x).split("; ")] if x else [] for x in notes]
    if not parts or any(not p for p in parts):
        return None, [str(x) if x else None for x in notes]
    k = 0
    while all(len(p) > k for p in parts) and len({tuple(p[len(p) - k - 1:]) for p in parts}) == 1:
        k += 1
    if k == 0:
        return None, [str(x) if x else None for x in notes]
    common = "; ".join(parts[0][len(parts[0]) - k:])
    return common, ["; ".join(p[:len(p) - k]) or None for p in parts]


def _is_fill_in(order: dict) -> bool:
    notes = str(order.get("notes") or "")
    return any(m.casefold() in notes.casefold() for m in (FILL_IN_MARKER, *OLD_FILL_IN_MARKERS))


def build_overview(wb: Workbook, now: datetime | None = None) -> None:
    if ORDERS_SHEET not in wb.sheetnames or DELIVERIES_SHEET not in wb.sheetnames:
        return
    now = now or datetime.now().replace(microsecond=0)
    lang = _lang(wb)
    t = TEXT[lang]
    orders = _records(wb[ORDERS_SHEET], ORDER_FIELDS)
    lines = _records(wb[DELIVERIES_SHEET], DELIVERY_FIELDS)
    _build_orders(wb, t, orders, lines, now)
    _build_incoming(wb, t, orders, lines, now)
    wb.active = 0


# ---- overview -------------------------------------------------------------
def _build_orders(wb: Workbook, t: dict, orders: list[dict], lines: list[dict], now: datetime):
    today = now.date()
    by_order: dict[str, list[dict]] = {}
    for ln in lines:
        by_order.setdefault(normalize_order_no(ln.get("order_no")), []).append(ln)

    groups: dict[str, list[tuple]] = {k: [] for k in ("overdue", "partial", "fill", "waiting", "recent")}
    soon = 0
    for o in orders:
        if not o.get("order_no"):
            continue
        st = str(o.get("status") or "").strip()
        if st.casefold() in ("cancelled", "canceled"):
            continue
        dl = by_order.get(normalize_order_no(o["order_no"]), [])
        arrived = _day(o.get("arrived_date")) or max((d for d in (_day(x.get("arrival_date")) for x in dl) if d),
                                                     default=None)
        due = _day(o.get("delivery_date"))
        problems = [x for x in dl if str(x.get("condition") or "OK").strip().casefold() != "ok"]
        delivered = st.casefold() in ("delivered", "paid") or (arrived is not None and st.casefold() != "partially delivered"
                                                              and not problems)
        if _is_fill_in(o):
            key, label = "fill", t["d_fill"]
        elif st.casefold() == "partially delivered" or problems:
            short = st.casefold() == "partially delivered" or any(
                str(x.get("condition")).strip().casefold() in INCOMPLETE_CONDITIONS for x in problems)
            key, label = "partial", t["d_partial"] if short else t["d_problem"]
        elif delivered:
            if not arrived or (today - arrived).days > RECENT_DAYS:
                continue
            key, label = "recent", t["d_arrived"]
        elif due and due < today:
            key, label = "overdue", t["d_overdue"]
        else:
            key, label = "waiting", t["d_waiting"] if due else t["d_nodate"]
            if due and (due - today).days <= SOON_DAYS:
                soon += 1
        notes_nos = []
        for x in dl:
            n = x.get("delivery_note_no")
            if n and str(n) not in notes_nos:
                notes_nos.append(str(n))
        remarks = []
        for x in problems:
            cond = t.get("condition", {}).get(str(x.get("condition")), x.get("condition"))
            extra = f" ({x['notes']})" if x.get("notes") and len(str(x["notes"])) <= 60 else ""
            remarks.append(f"{x.get('item') or x.get('item_code') or '?'}: {cond}{extra}")
        ordered_by = next((o[h] for h in ORDERED_BY_HEADERS if o.get(h)), None)
        groups[key].append((label, o, arrived, due, ", ".join(notes_nos), "; ".join(remarks), ordered_by))

    far = date(9999, 1, 1)
    groups["overdue"].sort(key=lambda g: g[3] or far)
    groups["waiting"].sort(key=lambda g: (g[3] or far, str(g[1].get("order_no"))))
    for k in ("partial", "fill", "recent"):
        groups[k].sort(key=lambda g: g[2] or date.min, reverse=True)

    headers = t["h_ov"]
    n = len(headers)
    ws = _fresh_sheet(wb, t["overview"], tuple(x["overview"] for x in TEXT.values()), 0)
    ws.sheet_properties.tabColor = NAVY
    _title(ws, n, t["ov_title"], t["updated"].format(when=now.strftime("%d.%m.%Y %H:%M")))
    open_count = len(groups["overdue"]) + len(groups["waiting"]) + len(groups["partial"])
    _tiles(ws, 4, [(t["k_open"], open_count, "open"), (t["k_overdue"], len(groups["overdue"]), "overdue"),
                   (t["k_soon"], soon, "soon"), (t["k_partial"], len(groups["partial"]), "partial"),
                   (t["k_fill"], len(groups["fill"]), "fill"), (t["k_recent"], len(groups["recent"]), "recent")])
    hr = 7
    _header(ws, hr, headers)
    r = hr + 1
    status_fill = {"overdue": "yellow", "partial": "orange", "fill": "yellow", "waiting": "white", "recent": "green"}
    for key, title in (("overdue", t["s_overdue"]), ("partial", t["s_partial"]), ("fill", t["s_fill"]),
                       ("waiting", t["s_waiting"]), ("recent", t["s_recent"])):
        items = groups[key]
        _band(ws, r, n, f"{title}  ({len(items)})", BAND[key])
        r += 1
        if not items:
            c = ws.cell(r, 1, t["none"])
            c.font = Font(italic=True, color=GREY_TXT)
            r += 1
            continue
        for label, o, arrived, due, notes_nos, remarks, ordered_by in items:
            st = str(o.get("status") or "")
            vals = [label, o.get("order_no"), o.get("project_no"), o.get("counterparty"), o.get("description"),
                    o.get("quantity"), _day(o.get("order_date")), due, arrived, notes_nos or None, remarks or None,
                    ordered_by, t["status"].get(st, st) or None]
            for i, v in enumerate(vals, 1):
                c = ws.cell(r, i, v)
                c.border = LINE
                c.alignment = Alignment(vertical="top", wrap_text=i in (2, 4, 5, 6, 11))
                if isinstance(v, date):
                    c.number_format = "dd.mm.yyyy"
            lc = ws.cell(r, 1)
            lc.fill = FILL[status_fill[key]]
            lc.font = Font(bold=True, color=BAND[key] if key != "waiting" else NAVY)
            ws.cell(r, 2).font = Font(bold=True)
            if remarks:
                ws.cell(r, 11).font = Font(color="C00000")
            r += 1
        r += 1
    _widths(ws, [19, 28, 11, 24, 46, 14, 11, 13, 11, 16, 34, 16, 18])
    _print_setup(ws, hr)
    # Filter / sort buttons on the header row: by project, supplier, person who ordered, status...
    ws.auto_filter.ref = f"A{hr}:{get_column_letter(n)}{max(r, hr + 1)}"


# ---- incoming goods -------------------------------------------------------
def _build_incoming(wb: Workbook, t: dict, orders: list[dict], lines: list[dict], now: datetime):
    today = now.date()
    order_by_no = {normalize_order_no(o.get("order_no")): o for o in orders if o.get("order_no")}
    notes: dict[tuple, dict] = {}
    for ln in lines:
        d = _day(ln.get("arrival_date"))
        if not d:
            continue
        key = (d, str(ln.get("delivery_note_no") or ""), str(ln.get("supplier") or ""))
        notes.setdefault(key, {"date": d, "note": ln.get("delivery_note_no"), "supplier": ln.get("supplier"),
                               "orders": [], "projects": [], "by": [], "lines": []})
        n = notes[key]
        n["lines"].append(ln)
        for f, k in (("order_no", "orders"), ("project_no", "projects")):
            v = ln.get(f)
            if v and str(v) not in n[k]:
                n[k].append(str(v))
        o = order_by_no.get(normalize_order_no(ln.get("order_no")), {})
        by = next((o[h] for h in ORDERED_BY_HEADERS if o.get(h)), None)
        if by and str(by) not in n["by"]:
            n["by"].append(str(by))

    def no_order(n):
        return any(_is_fill_in(order_by_no.get(normalize_order_no(o), {})) for o in n["orders"]) or not n["orders"]

    def has_problem(n):
        return any(str(x.get("condition") or "OK").strip().casefold() != "ok" for x in n["lines"])

    week_start = today - timedelta(days=today.weekday())
    last30 = [n for n in notes.values() if (today - n["date"]).days <= 30]
    tiles = [(t["k_notes_week"], sum(1 for n in notes.values() if n["date"] >= week_start), "open"),
             (t["k_notes_30"], len(last30), "recent"),
             (t["k_lines_30"], sum(len(n["lines"]) for n in last30), "open"),
             (t["k_problems"], sum(1 for n in last30 if has_problem(n)), "problem"),
             (t["k_noorder"], sum(1 for n in notes.values() if no_order(n)), "fill")]

    headers = t["h_in"]
    ncol = len(headers)
    ws = _fresh_sheet(wb, t["incoming"], tuple(x["incoming"] for x in TEXT.values()), 1)
    ws.sheet_properties.tabColor = "548235"
    _title(ws, ncol, t["in_title"], t["updated"].format(when=now.strftime("%d.%m.%Y %H:%M")))
    _tiles(ws, 4, tiles)
    hr = 7
    _header(ws, hr, headers)
    r = hr + 1
    recent = sorted((n for n in notes.values() if (today - n["date"]).days <= INCOMING_DAYS),
                    key=lambda n: (n["date"], str(n["note"])), reverse=True)
    if not recent:
        c = ws.cell(r, 1, t["none"])
        c.font = Font(italic=True, color=GREY_TXT)
    weeks: dict[tuple, list[dict]] = {}
    for n in recent:
        iso = n["date"].isocalendar()
        weeks.setdefault((iso[0], iso[1]), []).append(n)
    for (y, w), items in sorted(weeks.items(), reverse=True):
        a = date.fromisocalendar(y, w, 1)
        _band(ws, r, ncol, t["week"].format(y=y, w=w, a=a.strftime("%d.%m"),
                                            b=(a + timedelta(days=6)).strftime("%d.%m"), n=len(items)), NAVY)
        r += 1
        for n in items:
            bad, missing = has_problem(n), no_order(n)
            state = t["noorder"] if missing else (t["problems"] if bad else t["ok"])
            common, own = _split_notes([ln.get("notes") for ln in n["lines"]])
            head = [n["date"], n["supplier"], n["note"], ", ".join(n["orders"]) or None,
                    ", ".join(n["projects"]) or None, ", ".join(n["by"]) or None]
            vals = head + [None, t["lines"].format(n=len(n["lines"])), None, None, state, common]
            fill = FILL["yellow"] if missing else (FILL["orange"] if bad else FILL["grey"])
            for i, v in enumerate(vals, 1):
                c = ws.cell(r, i, v)
                c.fill = fill
                c.font = Font(bold=i != 12, size=10 if i == 12 else 11, color=GREY_TXT if i == 12 else "000000")
                c.alignment = Alignment(vertical="top", wrap_text=i in (2, 4, 6, 11, 12))
                if isinstance(v, date):
                    c.number_format = "dd.mm.yyyy"
            ws.cell(r, 11).font = Font(bold=True, color="C00000" if (bad or missing) else "375623")
            r += 1
            for ln, note in zip(n["lines"], own):
                cond = str(ln.get("condition") or "OK")
                # The delivery's own columns are repeated in light grey, so filtering by supplier, project or
                # person keeps the lines together with their delivery row.
                vals = [n["date"], n["supplier"], n["note"], ln.get("order_no"), ln.get("project_no"),
                        ", ".join(n["by"]) or None, ln.get("item_code"), ln.get("item"), ln.get("quantity"),
                        ln.get("unit"), t.get("condition", {}).get(cond, cond), note]
                for i, v in enumerate(vals, 1):
                    c = ws.cell(r, i, v)
                    c.border = LINE
                    c.alignment = Alignment(vertical="top", wrap_text=i in (8, 12), indent=1 if i == 8 else 0)
                    if i <= 6:
                        c.font = Font(size=9, color="BFBFBF")
                        if isinstance(v, date):
                            c.number_format = "dd.mm.yyyy"
                    else:
                        c.font = Font(size=10, color=GREY_TXT if i in (7, 12) else "000000")
                cc = ws.cell(r, 11)
                if cond.casefold() != "ok":
                    cc.fill = FILL["red"]
                    cc.font = Font(size=10, bold=True, color="C00000")
                else:
                    cc.font = Font(size=10, color="375623")
                r += 1
        r += 1
    if len(recent) < len(notes):
        c = ws.cell(r, 1, t["older"])
        c.font = Font(italic=True, color=GREY_TXT)
    _widths(ws, [11, 26, 16, 24, 11, 16, 16, 46, 8, 7, 22, 44])
    _print_setup(ws, hr)
    ws.auto_filter.ref = f"A{hr}:{get_column_letter(ncol)}{max(r, hr + 1)}"
