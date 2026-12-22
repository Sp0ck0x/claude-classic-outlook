"""Excel order tracker.

The workbook is the single source of truth, so tracking survives restarts and
can be edited by hand:

  Sheet "Orders"            one row per order, matched on "Order No"
  Sheet "Arrived Orders"    one row per delivery-note line
  Overview sheets           rebuilt on every save (see overview.py)

The list of emails Claude has already looked at is kept on this PC only
(%LOCALAPPDATA%\\claude-outlook\\state), not in the shared workbook. Workbooks from
earlier versions still have a "Processed Emails" sheet: it is moved to the local
file on the next save.

Columns are matched by header text, so the user may reorder columns, add their
own columns, sort or filter: unknown columns are left untouched.
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import tempfile
import time
from glob import escape as glob_escape
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

ORDERS_SHEET = "Orders"
DELIVERIES_SHEET = "Arrived Orders"
CONTACTS_SHEET = "Supplier Contacts"
PROCESSED_SHEET = "Processed Emails"

# field name -> header text
ORDER_FIELDS: list[tuple[str, str]] = [
    ("order_no", "Order No"),
    ("project_no", "Project No"),
    ("counterparty", "Supplier"),
    ("contact", "Contact"),
    ("order_date", "Order Date"),
    ("description", "Items / Description"),
    ("quantity", "Quantity"),
    ("amount", "Amount"),
    ("currency", "Currency"),
    ("delivery_date", "Delivery Date"),
    ("arrived_date", "Arrived Date"),
    ("status", "Status"),
    ("last_update", "Last Update"),
    ("status_history", "Status History"),
    ("notes", "Notes"),
    ("source_emails", "Source Emails"),
    ("email_count", "Email Count"),
    ("first_seen", "First Seen"),
    ("updated_at", "Updated By Claude"),
]
HEADER = dict(ORDER_FIELDS)
DATE_FIELDS = {"order_date", "delivery_date", "arrived_date", "last_update", "first_seen", "last_email"}
WRAP_FIELDS = {"description", "status_history", "notes", "source_emails", "address", "supplies"}
WIDTHS = {"order_no": 18, "project_no": 12, "counterparty": 26, "contact": 26, "description": 40, "status_history": 34,
          "notes": 34, "source_emails": 50, "item": 40, "supplier": 26, "company": 26, "name": 22, "email": 28,
          "address": 34, "supplies": 30, "delivery_note_no": 16, "position": 18, "website": 22}
# Updated from newer emails only; filled-in-if-empty from older ones.
OVERWRITE_FIELDS = ["project_no", "counterparty", "contact", "description", "quantity", "amount", "currency",
                    "delivery_date", "arrived_date", "status"]

PROCESSED_FIELDS: list[tuple[str, str]] = [
    ("message_key", "Message Key"),
    ("date", "Email Date"),
    ("direction", "Direction"),
    ("sender", "From"),
    ("to", "To"),
    ("subject", "Subject"),
    ("folder", "Folder"),
    ("result", "Result"),
    ("order_nos", "Order Nos"),
    ("processed_at", "Processed At"),
]

DELIVERY_FIELDS: list[tuple[str, str]] = [
    ("arrival_date", "Arrival Date"),
    ("delivery_note_no", "Delivery Note No"),
    ("supplier", "Supplier"),
    ("order_no", "Order No"),
    ("project_no", "Project No"),
    ("item_code", "Item Code"),
    ("item", "Item / Description"),
    ("quantity", "Quantity"),
    ("unit", "Unit"),
    ("condition", "Condition"),
    ("notes", "Notes"),
    ("source", "Source"),
    ("recorded_at", "Recorded At"),
]
CONTACT_FIELDS: list[tuple[str, str]] = [
    ("company", "Company"),
    ("name", "Contact Name"),
    ("position", "Position"),
    ("email", "Email"),
    ("phone", "Phone"),
    ("mobile", "Mobile"),
    ("address", "Address"),
    ("website", "Website"),
    ("company_reg_no", "Reg. / VAT No"),
    ("supplies", "Supplies"),
    ("first_seen", "First Seen"),
    ("last_email", "Last Email"),
    ("updated_at", "Updated By Claude"),
]
CONTACT_FILL_FIELDS = ["company", "name", "position", "phone", "mobile", "address", "website", "company_reg_no"]
INCOMPLETE_CONDITIONS = {"missing", "partial", "short"}

# Marker in Notes for order rows made from a delivery note with no known order; such rows are highlighted yellow
# until someone fills them in and deletes the marker. OLD_FILL_IN_MARKERS keep rows from earlier versions highlighted.
FILL_IN_MARKER = "TO FILL IN"
OLD_FILL_IN_MARKERS = ("Jāaizpilda",)
FILL_IN_NOTE = (f"{FILL_IN_MARKER}: no order found - enter who ordered it and what for (Project No: a project, or "
                "e.g. Workshop), then delete this note.")

# Old header -> new header. Existing workbooks get the column renamed instead of a duplicate column.
HEADER_ALIASES = {"Supplier": ["Customer / Supplier"]}

# Data sheets the plugin keeps in the workbook. "Processed Emails" is no longer one of them: it lives on this PC.
SHEETS = [(ORDERS_SHEET, ORDER_FIELDS), (DELIVERIES_SHEET, DELIVERY_FIELDS), (CONTACTS_SHEET, CONTACT_FIELDS)]

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")


class TrackerError(RuntimeError):
    pass


@dataclass
class EmailRef:
    """What the tracker records about a source email."""

    message_key: str
    date: datetime | None
    direction: str
    sender: str
    to: str
    subject: str
    folder: str


def last_row(ws) -> int:
    """Last row holding a value (ws.max_row also counts rows that only carry formatting)."""
    last = 1
    for i, row in enumerate(ws.iter_rows(values_only=True), 1):
        if any(v not in (None, "") for v in row):
            last = i
    return last


def normalize_order_no(value: str) -> str:
    return re.sub(r"\s+", "", str(value or "")).upper().lstrip("#")


def parse_date(value: Any) -> date | datetime | str | None:
    """Accept ISO dates/datetimes (and common EU formats); keep unparseable text as-is."""
    if value is None or value == "":
        return None
    if isinstance(value, (date, datetime)):
        return value
    s = str(value).strip()
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y", "%Y.%m.%d", "%d.%m.%y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    try:
        return datetime.fromisoformat(s.replace("Z", "+00:00")).replace(tzinfo=None)
    except ValueError:
        return s


def _as_dt(value: Any) -> datetime | None:
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime(value.year, value.month, value.day)
    return None


def _fmt_day(value: Any) -> str:
    d = _as_dt(value)
    return d.strftime("%Y-%m-%d") if d else str(value or "")


LOCKED_MSG = ("'{name}' is open in Excel on this PC (or locked by OneDrive). Close it in Excel and try again. "
              "Colleagues can keep it open in the browser.")


def _retry(fn, attempts: int = 5, delay: float = 1.0):
    """Run fn, retrying briefly on PermissionError (OneDrive locks files for a moment while syncing)."""
    for i in range(attempts):
        try:
            return fn()
        except PermissionError:
            if i == attempts - 1:
                raise
            time.sleep(delay)


class OrderTracker:
    def __init__(self, path: Path, backup_dir: Path | None = None, keep_backups: int = 30,
                 state_dir: Path | None = None):
        self.path = Path(path)
        self.backup_dir = backup_dir
        self.keep_backups = keep_backups
        self.retry_delay = 1.0
        if state_dir is None:
            from .config import state_dir as _state_dir
            state_dir = _state_dir()
        self.state_dir = Path(state_dir)

    # ---- processed emails (kept on this PC, not in the shared workbook) ------
    @property
    def processed_file(self) -> Path:
        try:
            ident = str(self.path.resolve())
        except OSError:
            ident = str(self.path)
        digest = hashlib.sha1(ident.casefold().encode("utf-8")).hexdigest()[:12]
        return self.state_dir / f"processed-{self.path.stem}-{digest}.jsonl"

    def _read_processed(self) -> list[dict]:
        f = self.processed_file
        if not f.exists():
            return []
        out = []
        with open(f, encoding="utf-8") as fh:
            for line in fh:
                line = line.strip()
                if line:
                    try:
                        out.append(json.loads(line))
                    except ValueError:
                        pass
        return out

    def _append_processed(self, entries: list[dict]):
        if not entries:
            return
        self.state_dir.mkdir(parents=True, exist_ok=True)
        with open(self.processed_file, "a", encoding="utf-8") as fh:
            for e in entries:
                fh.write(json.dumps(e, ensure_ascii=False, default=str) + "\n")

    @staticmethod
    def _sheet_processed(ws) -> list[dict]:
        rows = ws.iter_rows(values_only=True)
        hdr = [str(h).strip() if h else "" for h in (next(rows, None) or ())]
        by_header = {h: k for k, h in PROCESSED_FIELDS}
        out = []
        for r in rows:
            rec = {by_header[h]: v for h, v in zip(hdr, r) if h in by_header and v not in (None, "")}
            if rec.get("message_key"):
                rec["message_key"] = str(rec["message_key"])
                out.append(rec)
        return out

    def _migrate_processed_sheet(self, wb: Workbook):
        """Move a "Processed Emails" sheet from an older workbook to the local file, then drop the sheet."""
        if PROCESSED_SHEET not in wb.sheetnames:
            return
        known = {str(e.get("message_key")) for e in self._read_processed()}
        self._append_processed([e for e in self._sheet_processed(wb[PROCESSED_SHEET])
                                if e["message_key"] not in known])
        wb.remove(wb[PROCESSED_SHEET])

    # ---- workbook io ------------------------------------------------------
    def _check_writable(self):
        if self.path.exists():
            def probe():
                with open(self.path, "r+b"):
                    pass
            try:
                _retry(probe, delay=self.retry_delay)
            except PermissionError as e:
                raise TrackerError(LOCKED_MSG.format(name=self.path.name)) from e

    def _backup(self) -> Path | None:
        """Copy the current workbook to the local backup folder (not into OneDrive)."""
        if self.backup_dir is None or not self.path.exists():
            return None
        self.backup_dir.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y-%m-%d %H%M%S")
        target = self.backup_dir / f"{self.path.stem} {stamp}{self.path.suffix}"
        shutil.copy2(self.path, target)
        olds = sorted(self.backup_dir.glob(f"{glob_escape(self.path.stem)} ????-??-?? ??????{self.path.suffix}"))
        for old in olds[: max(0, len(olds) - self.keep_backups)]:
            try:
                old.unlink()
            except OSError:
                pass
        return target

    def _load(self) -> Workbook:
        if self.path.exists():
            try:
                wb = load_workbook(self.path)
            except Exception as e:  # noqa: BLE001
                raise TrackerError(f"Could not open '{self.path}': {e}") from e
        else:
            wb = Workbook()
            wb.remove(wb.active)
        for title, fields in SHEETS:
            if title not in wb.sheetnames:
                # Right after the data sheets that already exist, so the user's own sheets stay at the end.
                present = [wb.sheetnames.index(t) for t, _ in SHEETS if t in wb.sheetnames]
                ws = wb.create_sheet(title, max(present) + 1 if present else len(wb.sheetnames))
                for i, (_, header) in enumerate(fields, 1):
                    ws.cell(1, i, header)
            self._ensure_headers(wb[title], fields)
        return wb

    @staticmethod
    def _ensure_headers(ws: Worksheet, fields) -> dict[str, int]:
        """Return field -> column index, appending missing header columns."""
        existing = {str(c.value).strip(): c.column for c in ws[1] if c.value is not None}
        cols = {}
        for key, header in fields:
            if header not in existing:
                for old in HEADER_ALIASES.get(header, []):
                    if old in existing:
                        col = existing.pop(old)
                        ws.cell(1, col, header)
                        existing[header] = col
                        break
            if header not in existing:
                col = (max(existing.values()) if existing else 0) + 1
                ws.cell(1, col, header)
                existing[header] = col
            cols[key] = existing[header]
        return cols

    def _save(self, wb: Workbook):
        self._migrate_processed_sheet(wb)
        self._style(wb)
        from .overview import build_overview
        build_overview(wb)
        self.path.parent.mkdir(parents=True, exist_ok=True)
        # "~$" prefix and ".tmp" suffix: OneDrive and Excel ignore such files, so the temp file isn't synced.
        fd, tmp = tempfile.mkstemp(prefix="~$tracker-", suffix=".tmp", dir=self.path.parent)
        os.close(fd)
        try:
            wb.save(tmp)
            self._backup()
            _retry(lambda: os.replace(tmp, self.path), delay=self.retry_delay)
        except PermissionError as e:
            raise TrackerError(LOCKED_MSG.format(name=self.path.name)) from e
        finally:
            if os.path.exists(tmp):
                os.remove(tmp)

    def _style(self, wb: Workbook):
        self._ensure_fill_in_highlight(wb)
        for title, fields in SHEETS:
            ws = wb[title]
            cols = self._ensure_headers(ws, fields)
            for c in ws[1]:
                if c.value is not None:
                    c.font, c.fill = HEADER_FONT, HEADER_FILL
                    c.alignment = Alignment(vertical="center", wrap_text=True)
            ws.freeze_panes = "B2"
            ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{max(ws.max_row, 1)}"
            for key, col in cols.items():
                letter = get_column_letter(col)
                if ws.column_dimensions[letter].width in (None, 13.0) or not ws.column_dimensions[letter].customWidth:
                    ws.column_dimensions[letter].width = WIDTHS.get(key, 40 if key == "subject" else 14)
                if key in WRAP_FIELDS or key in DATE_FIELDS or key in ("date", "processed_at", "updated_at",
                                                                       "arrival_date", "recorded_at"):
                    for r in range(2, ws.max_row + 1):
                        cell = ws.cell(r, col)
                        if key in WRAP_FIELDS:
                            cell.alignment = Alignment(wrap_text=True, vertical="top")
                        elif isinstance(cell.value, datetime) and (cell.value.hour or cell.value.minute):
                            cell.number_format = "yyyy-mm-dd hh:mm"
                        elif isinstance(cell.value, (date, datetime)):
                            cell.number_format = "yyyy-mm-dd"

    def _ensure_fill_in_highlight(self, wb: Workbook):
        """Yellow rows on Orders while Notes contains the fill-in marker (added once per workbook)."""
        ws = wb[ORDERS_SHEET]
        cols = self._ensure_headers(ws, ORDER_FIELDS)
        notes = get_column_letter(cols["notes"])
        formula = "OR(" + ",".join(f'ISNUMBER(SEARCH("{m}",${notes}2))'
                                   for m in (FILL_IN_MARKER, *OLD_FILL_IN_MARKERS)) + ")"
        for cf in ws.conditional_formatting:
            if any(formula in (r.formula or []) for r in cf.rules):
                return
        ws.conditional_formatting.add(f"A2:{get_column_letter(max(ws.max_column, len(ORDER_FIELDS)))}5000",
                                      FormulaRule(formula=[formula], fill=PatternFill("solid", fgColor="FFF2CC")))

    # ---- reading ----------------------------------------------------------
    def processed_keys(self) -> set[str]:
        keys = {str(e.get("message_key")) for e in self._read_processed() if e.get("message_key")}
        if self.path.exists():  # older workbooks: sheet not yet moved to the local file
            wb = load_workbook(self.path, read_only=True)
            try:
                if PROCESSED_SHEET in wb.sheetnames:
                    keys |= {e["message_key"] for e in self._sheet_processed(wb[PROCESSED_SHEET])}
            finally:
                wb.close()
        return keys

    def info(self) -> dict:
        if not self.path.exists():
            return {"path": str(self.path), "exists": False, "orders": 0, "processed_emails": 0}
        wb = load_workbook(self.path, read_only=True, data_only=True)
        try:
            orders = []
            if ORDERS_SHEET in wb.sheetnames:
                rows = list(wb[ORDERS_SHEET].iter_rows(values_only=True))
                hdr = [str(h).strip() if h else "" for h in (rows[0] if rows else [])]
                for r in rows[1:]:
                    rec = dict(zip(hdr, r))
                    if rec.get(HEADER["order_no"]):
                        orders.append(rec)
            entries = {str(e["message_key"]): e for e in self._read_processed() if e.get("message_key")}
            if PROCESSED_SHEET in wb.sheetnames:
                for e in self._sheet_processed(wb[PROCESSED_SHEET]):
                    entries.setdefault(e["message_key"], e)
            processed, last_email = len(entries), None
            for e in entries.values():
                d = _as_dt(parse_date(e.get("date")))
                if d and (last_email is None or d > last_email):
                    last_email = d
            by_status: dict[str, int] = {}
            for o in orders:
                st = str(o.get(HEADER["status"]) or "(none)")
                by_status[st] = by_status.get(st, 0) + 1
            return {
                "path": str(self.path),
                "exists": True,
                "orders": len(orders),
                "orders_by_status": by_status,
                "processed_emails": processed,
                "processed_emails_file": str(self.processed_file),
                "newest_processed_email": last_email.isoformat(timespec="minutes") if last_email else None,
                "arrived_order_lines": max(0, last_row(wb[DELIVERIES_SHEET]) - 1) if DELIVERIES_SHEET in wb.sheetnames else 0,
                "supplier_contacts": max(0, last_row(wb[CONTACTS_SHEET]) - 1) if CONTACTS_SHEET in wb.sheetnames else 0,
                "sheets": wb.sheetnames,
            }
        finally:
            wb.close()

    def list_orders(self, statuses: list[str] | None = None, open_only: bool = False, overdue_only: bool = False,
                    search: str | None = None, limit: int = 200) -> dict:
        if not self.path.exists():
            return {"orders": [], "total": 0, "note": "The tracker workbook doesn't exist yet. Run an update first."}
        wb = load_workbook(self.path, read_only=True, data_only=True)
        try:
            if ORDERS_SHEET not in wb.sheetnames:
                return {"orders": [], "total": 0}
            rows = list(wb[ORDERS_SHEET].iter_rows(values_only=True))
        finally:
            wb.close()
        hdr = [str(h).strip() if h is not None else "" for h in (rows[0] if rows else [])]
        closed = {"delivered", "invoiced", "paid", "cancelled", "canceled"}
        wanted = {x.casefold() for x in statuses or []}
        today = date.today()
        out = []
        for r in rows[1:]:
            rec = {h: v for h, v in zip(hdr, r) if h and v not in (None, "")}
            if not rec.get(HEADER["order_no"]):
                continue
            st = str(rec.get(HEADER["status"], "")).strip()
            is_open = st.casefold() not in closed
            dd = _as_dt(rec.get(HEADER["delivery_date"]))
            overdue = bool(is_open and dd and dd.date() < today)
            if wanted and st.casefold() not in wanted:
                continue
            if open_only and not is_open:
                continue
            if overdue_only and not overdue:
                continue
            if search and search.casefold() not in " ".join(str(v) for v in rec.values()).casefold():
                continue
            for k, v in list(rec.items()):
                if isinstance(v, datetime):
                    rec[k] = v.strftime("%Y-%m-%d %H:%M") if (v.hour or v.minute) else v.strftime("%Y-%m-%d")
                elif isinstance(v, date):
                    rec[k] = v.isoformat()
            rec.pop(HEADER["source_emails"], None)  # long; ask for it explicitly if needed
            rec["overdue"] = overdue
            out.append(rec)
        return {"orders": out[:limit], "total": len(out), "truncated": len(out) > limit}

    # ---- writing ----------------------------------------------------------
    def record(self, orders: list[dict], emails: dict[str, EmailRef], results: dict[str, list[str]],
               contacts: list[dict] | None = None) -> dict:
        """Upsert `orders` and `contacts`, and log every email in `results` as processed.

        orders:   dicts with ORDER_FIELDS keys (+ "source_message_keys", "extra")
        emails:   message_key -> EmailRef
        results:  message_key -> list of order numbers found in it ([] = not an order email)
        contacts: dicts with CONTACT_FIELDS keys (+ "source_message_keys")
        """
        self._check_writable()
        wb = self._load()
        now = datetime.now().replace(microsecond=0)
        created, updated = self._upsert_orders(wb, orders, emails, now)
        c_added, c_updated = self._upsert_contacts(wb, contacts or [], emails, now)

        self._save(wb)  # also moves an old "Processed Emails" sheet to the local file

        # Logged after the workbook is saved: if saving fails, the emails are simply read again next time.
        known = self.processed_keys()
        new = []
        for key, order_nos in results.items():
            if key in known or key not in emails:
                continue
            e = emails[key]
            new.append({"message_key": key, "date": e.date, "direction": e.direction, "sender": e.sender,
                        "to": e.to, "subject": e.subject, "folder": e.folder,
                        "result": "order" if order_nos else "not an order",
                        "order_nos": ", ".join(order_nos) or None, "processed_at": now})
            known.add(key)
        self._append_processed(new)
        logged = len(new)
        res = {"created": created, "updated": updated, "emails_logged": logged, "tracker": str(self.path)}
        if contacts:
            res.update(contacts_added=c_added, contacts_updated=c_updated)
        return res

    def _upsert_orders(self, wb: Workbook, orders: list[dict], emails: dict[str, EmailRef], now: datetime):
        ws = wb[ORDERS_SHEET]
        cols = self._ensure_headers(ws, ORDER_FIELDS)
        index: dict[str, int] = {}
        for r in range(2, ws.max_row + 1):
            key = normalize_order_no(ws.cell(r, cols["order_no"]).value)
            if key:
                index[key] = r

        created, updated = [], []
        for order in orders:
            key = normalize_order_no(order.get("order_no", ""))
            if not key:
                continue
            srcs = [emails[k] for k in order.get("source_message_keys", []) if k in emails]
            newest_src = max((e.date for e in srcs if e.date), default=None)
            evidence_date = _as_dt(parse_date(order.get("last_update"))) or newest_src or now

            row = index.get(key)
            is_new = row is None
            if is_new:
                row = last_row(ws) + 1
                index[key] = row
                ws.cell(row, cols["order_no"], str(order["order_no"]).strip())
                ws.cell(row, cols["first_seen"], min((e.date for e in srcs if e.date), default=now))
            cell = lambda f: ws.cell(row, cols[f])  # noqa: E731

            prev_update = _as_dt(cell("last_update").value)
            newer = prev_update is None or evidence_date >= prev_update
            for f in OVERWRITE_FIELDS:
                val = order.get(f)
                if val in (None, ""):
                    continue
                if f in DATE_FIELDS:
                    val = parse_date(val)
                if newer or cell(f).value in (None, ""):
                    cell(f).value = val
            od = parse_date(order.get("order_date"))
            if od and (cell("order_date").value in (None, "") or (_as_dt(od) and _as_dt(cell("order_date").value)
                                                                  and _as_dt(od) < _as_dt(cell("order_date").value))):
                cell("order_date").value = od
            if newer:
                cell("last_update").value = evidence_date

            status = (order.get("status") or "").strip()
            if status:
                hist = [h for h in str(cell("status_history").value or "").split("\n") if h.strip()]
                entry = f"{_fmt_day(evidence_date)} {status}"
                if entry not in hist:
                    hist.append(entry)
                    hist.sort()
                    cell("status_history").value = "\n".join(hist)

            note = (order.get("notes") or "").strip()
            if note:
                existing = [n.strip() for n in str(cell("notes").value or "").split(" | ") if n.strip()]
                if note not in existing:
                    cell("notes").value = " | ".join(existing + [note])

            lines = [ln for ln in str(cell("source_emails").value or "").split("\n") if ln.strip()]
            for e in srcs:
                ln = f"{_fmt_day(e.date)} {'OUT' if e.direction == 'outgoing' else 'IN'} | {e.subject}"
                if ln not in lines:
                    lines.append(ln)
            lines.sort()
            cell("source_emails").value = "\n".join(lines) or None
            cell("email_count").value = len(lines)
            cell("updated_at").value = now

            for k, v in (order.get("extra") or {}).items():
                if v in (None, "") or not str(k).strip():
                    continue
                c = self._ensure_headers(ws, [(f"x:{k}", str(k).strip())])[f"x:{k}"]
                if newer or ws.cell(row, c).value in (None, ""):
                    ws.cell(row, c, v)

            (created if is_new else updated).append(str(cell("order_no").value))
        return created, sorted(set(updated) - set(created))

    # ---- supplier contacts ------------------------------------------------
    @staticmethod
    def _contact_key(email: Any, company: Any, name: Any) -> str:
        e = str(email or "").strip().lower()
        if e:
            return e
        c, n = str(company or "").strip().casefold(), str(name or "").strip().casefold()
        return f"{c}|{n}" if (c or n) else ""

    def _upsert_contacts(self, wb: Workbook, contacts: list[dict], emails: dict[str, EmailRef], now: datetime):
        ws = wb[CONTACTS_SHEET]
        cols = self._ensure_headers(ws, CONTACT_FIELDS)
        index: dict[str, int] = {}
        for r in range(2, ws.max_row + 1):
            k = self._contact_key(ws.cell(r, cols["email"]).value, ws.cell(r, cols["company"]).value,
                                  ws.cell(r, cols["name"]).value)
            if k:
                index[k] = r
        added, updated = [], []
        for c in contacts:
            key = self._contact_key(c.get("email"), c.get("company"), c.get("name"))
            if not key:
                continue
            dates = [emails[k].date for k in c.get("source_message_keys", []) if k in emails and emails[k].date]
            row = index.get(key)
            is_new = row is None
            if is_new:
                row = last_row(ws) + 1
                index[key] = row
                if c.get("email"):
                    ws.cell(row, cols["email"], str(c["email"]).strip().lower())
            cell = lambda f: ws.cell(row, cols[f])  # noqa: E731
            changed = is_new
            for f in CONTACT_FILL_FIELDS:  # never overwrite what's there (the user may have corrected it)
                v = c.get(f)
                if v not in (None, "") and cell(f).value in (None, ""):
                    cell(f).value = str(v).strip()
                    changed = True
            sup = str(c.get("supplies") or "").strip()
            if sup:
                have = [x.strip() for x in str(cell("supplies").value or "").split(",") if x.strip()]
                new = [x.strip() for x in sup.split(",") if x.strip() and x.strip().casefold() not in
                       {h.casefold() for h in have}]
                if new:
                    cell("supplies").value = ", ".join(have + new)
                    changed = True
            if dates:
                first, last = min(dates), max(dates)
                if _as_dt(cell("first_seen").value) is None or first < _as_dt(cell("first_seen").value):
                    cell("first_seen").value = first
                if _as_dt(cell("last_email").value) is None or last > _as_dt(cell("last_email").value):
                    cell("last_email").value = last
            elif is_new:
                cell("first_seen").value = now
            if changed:
                cell("updated_at").value = now
                label = str(cell("name").value or cell("email").value or cell("company").value)
                (added if is_new else updated).append(label)
        return added, updated

    def record_contacts(self, contacts: list[dict], emails: dict[str, EmailRef]) -> dict:
        self._check_writable()
        wb = self._load()
        added, updated = self._upsert_contacts(wb, contacts, emails, datetime.now().replace(microsecond=0))
        self._save(wb)
        return {"contacts_added": added, "contacts_updated": updated, "tracker": str(self.path)}

    # ---- arrived orders (delivery notes) -----------------------------------
    @staticmethod
    def _delivery_key(note_no, order_no, item_code, item, qty) -> str:
        return "|".join([normalize_order_no(note_no), normalize_order_no(order_no),
                         str(item_code or item or "").strip().casefold(), str(qty or "").strip()])

    def record_deliveries(self, deliveries: list[dict]) -> dict:
        """Write delivery-note lines to "Arrived Orders" and mark the orders Delivered / Partially delivered.

        Each delivery: delivery_date, delivery_note_no, supplier, order_no, project_no, complete (bool|None),
        notes, source, lines=[{item, item_code, quantity, unit, condition, order_no, project_no, notes}].
        """
        self._check_writable()
        wb = self._load()
        ws = wb[DELIVERIES_SHEET]
        cols = self._ensure_headers(ws, DELIVERY_FIELDS)
        seen = {self._delivery_key(*(ws.cell(r, cols[f]).value for f in
                                     ("delivery_note_no", "order_no", "item_code", "item", "quantity")))
                for r in range(2, last_row(ws) + 1)}
        now = datetime.now().replace(microsecond=0)
        ows = wb[ORDERS_SHEET]
        ocol = self._ensure_headers(ows, ORDER_FIELDS)["order_no"]
        known_orders = {normalize_order_no(ows.cell(r, ocol).value) for r in range(2, last_row(ows) + 1)} - {""}
        added = skipped = 0
        order_updates: dict[str, dict] = {}
        for d in deliveries:
            arrived = parse_date(d.get("delivery_date")) or now.date()
            lines = d.get("lines") or [{}]
            # No order number anywhere: file the delivery under a placeholder order to be filled in by hand.
            placeholder = "DN " + str(d.get("delivery_note_no") or
                                      f"{d.get('supplier') or 'unknown'} {_fmt_day(arrived)}").strip()
            for ln in lines:
                order_no = ln.get("order_no") or d.get("order_no") or placeholder
                project_no = ln.get("project_no") or d.get("project_no")
                qty = ln.get("quantity")
                key = self._delivery_key(d.get("delivery_note_no"), order_no, ln.get("item_code"), ln.get("item"), qty)
                if key in seen:
                    skipped += 1
                    continue
                seen.add(key)
                row = last_row(ws) + 1
                vals = {"arrival_date": arrived, "delivery_note_no": d.get("delivery_note_no"),
                        "supplier": d.get("supplier"), "order_no": order_no, "project_no": project_no,
                        "item_code": ln.get("item_code"), "item": ln.get("item"), "quantity": qty,
                        "unit": ln.get("unit"), "condition": ln.get("condition") or "OK",
                        "notes": "; ".join(x for x in (ln.get("notes"), d.get("notes")) if x) or None,
                        "source": d.get("source") or "Delivery note photo", "recorded_at": now}
                for f, v in vals.items():
                    if v not in (None, ""):
                        ws.cell(row, cols[f], v)
                added += 1
                if order_no:
                    u = order_updates.setdefault(normalize_order_no(order_no), {
                        "order_no": str(order_no).strip(), "arrived_date": arrived,
                        "last_update": arrived, "counterparty": d.get("supplier"), "project_no": project_no,
                        "complete": d.get("complete"), "problems": [], "notes_no": d.get("delivery_note_no"),
                        "items": []})
                    u["items"].append(" ".join(str(x) for x in (ln.get("item") or ln.get("item_code"), qty,
                                                                ln.get("unit")) if x not in (None, "")))
                    cond = str(ln.get("condition") or "OK").strip()
                    if cond.casefold() != "ok":
                        u["problems"].append(f"{ln.get('item') or ln.get('item_code') or 'item'}: {cond}")
        orders = []
        for u in order_updates.values():
            incomplete = u["complete"] is False or any(
                p.rsplit(": ", 1)[-1].casefold() in INCOMPLETE_CONDITIONS for p in u["problems"])
            note = f"Arrived {_fmt_day(u['arrived_date'])}" + (f", delivery note {u['notes_no']}" if u["notes_no"] else "")
            if u["problems"]:
                note += " - " + "; ".join(u["problems"])
            orders.append({"order_no": u["order_no"], "counterparty": u["counterparty"],
                           "project_no": u["project_no"], "arrived_date": u["arrived_date"],
                           "last_update": u["last_update"], "notes": note,
                           "status": "Partially delivered" if incomplete else "Delivered"})
            if normalize_order_no(u["order_no"]) not in known_orders:  # no order on file: make one to fill in
                orders[-1]["description"] = "; ".join(i for i in u["items"] if i) or None
                orders[-1]["notes"] = f"{FILL_IN_NOTE} | {note}"
        created, updated = self._upsert_orders(wb, orders, {}, now)
        self._save(wb)
        return {"lines_added": added, "duplicate_lines_skipped": skipped, "orders_marked_arrived": updated,
                "orders_created_from_delivery": created,
                "note": (f"No order was on file for {', '.join(created)}: an order row was created for each, "
                         "highlighted yellow, for someone to fill in (who ordered it, and the project or other purpose).")
                if created else None,
                "tracker": str(self.path)}

    # ---- generic sheet reading ---------------------------------------------
    def _rows(self, title: str) -> list[dict]:
        if not self.path.exists():
            return []
        wb = load_workbook(self.path, read_only=True, data_only=True)
        try:
            if title not in wb.sheetnames:
                return []
            rows = list(wb[title].iter_rows(values_only=True))
        finally:
            wb.close()
        hdr = [str(h).strip() if h is not None else "" for h in (rows[0] if rows else [])]
        out = []
        for r in rows[1:]:
            rec = {h: v for h, v in zip(hdr, r) if h and v not in (None, "")}
            if rec:
                for k, v in list(rec.items()):
                    if isinstance(v, datetime):
                        rec[k] = v.strftime("%Y-%m-%d %H:%M") if (v.hour or v.minute) else v.strftime("%Y-%m-%d")
                    elif isinstance(v, date):
                        rec[k] = v.isoformat()
                out.append(rec)
        return out

    def list_sheet(self, title: str, search: str | None = None, since: str | None = None,
                   date_header: str | None = None, limit: int = 200) -> dict:
        rows = self._rows(title)
        if search:
            rows = [r for r in rows if search.casefold() in " ".join(str(v) for v in r.values()).casefold()]
        if since and date_header:
            rows = [r for r in rows if str(r.get(date_header, ""))[:10] >= since[:10]]
        return {"rows": rows[:limit], "total": len(rows), "truncated": len(rows) > limit}
