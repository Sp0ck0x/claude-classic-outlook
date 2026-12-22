"""Create an empty, ready-to-use order tracker workbook (with an instructions sheet).

  python scripts/make_template.py "C:\\Users\\me\\OneDrive - Company\\Orders\\Orders.xlsx"
  python scripts/make_template.py --lang lv "...\\Orders.xlsx"     # instructions sheet in Latvian

Languages of the instructions sheet: en (default), lv.

The column headers must stay exactly as they are: the plugin finds columns by header text.
"""

from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "server" / "src"))

from openpyxl import load_workbook  # noqa: E402
from openpyxl.formatting.rule import FormulaRule  # noqa: E402
from openpyxl.styles import Alignment, Font, PatternFill  # noqa: E402
from openpyxl.utils import get_column_letter  # noqa: E402
from openpyxl.worksheet.datavalidation import DataValidation  # noqa: E402

from outlook_mcp.orders import (  # noqa: E402
    CONTACTS_SHEET, DELIVERIES_SHEET, ORDERS_SHEET, OrderTracker)

STATUSES = ["New", "Confirmed", "In production", "Shipped", "Partially delivered", "Delivered", "Invoiced", "Paid",
            "Cancelled", "On hold"]
CONDITIONS = ["OK", "Damaged", "Missing", "Partial", "Wrong item"]
ROWS = 2000  # dropdowns and highlighting apply to this many rows

INSTRUCTIONS_EN = [
    ("Order tracker (Claude + Classic Outlook)", None),
    ("", None),
    ("Claude fills in this workbook with the 'Classic Outlook' plugin. You can also edit and add to it by hand.", None),
    ("IMPORTANT: don't change the column headers (row 1) - the plugin finds the columns by their header text.", "warn"),
    ("While Claude is updating, close this file in Excel on the PC where Outlook runs.", "warn"),
    ("", None),
    ("SHEETS", "h"),
    ("Orders", "Orders placed with suppliers - one row per order (from emails)."),
    ("Arrived Orders", "Goods received - one row per delivery-note line (from a photo of the delivery note)."),
    ("Supplier Contacts", "Supplier contact people - from email signatures; new contacts are added automatically."),
    ("Overview", "Read-only summary, rebuilt on every update: overdue and waiting orders, partly delivered, delivery notes without an order, recent arrivals."),
    ("Incoming goods", "Read-only list of delivery notes by week, with their lines and problems."),
    ("Already read emails", "Kept on the Outlook PC only (not in this file). Ask Claude to read an email again if needed."),
    ("", None),
    ("ORDERS - columns", "h"),
    ("Order No", "Order number as written in the email. If there is none: project no. + what, e.g. 'A26-01 Glass'."),
    ("Project No", "Internal project number, e.g. A26-01."),
    ("Supplier / Contact", "Supplier and contact person."),
    ("Order Date", "Date of the order."),
    ("Items / Description, Quantity", "What was ordered and how much."),
    ("Amount, Currency", "Amount and currency."),
    ("Delivery Date", "Planned / confirmed delivery date. Overdue orders (date passed, not delivered) are red."),
    ("Yellow row", "A delivery arrived but no order was found. Enter who ordered it and what for (Project No: a project, "
                   "or e.g. Workshop), then delete 'TO FILL IN' from Notes."),
    ("Arrived Date", "Actual date of arrival (from the delivery note)."),
    ("Status", ", ".join(STATUSES) + "."),
    ("Status History", "Every status change with its date (filled in by Claude)."),
    ("Notes", "Notes: tracking numbers, problems, damage."),
    ("Source Emails, Email Count", "The emails the information came from (filled in by Claude)."),
    ("", None),
    ("ARRIVED ORDERS - columns", "h"),
    ("Arrival Date, Delivery Note No", "Date of arrival and delivery note number."),
    ("Supplier, Order No, Project No", "What the delivery belongs to."),
    ("Item Code, Item / Description", "Item code and name from the delivery note."),
    ("Quantity, Unit", "Quantity received and unit."),
    ("Condition", ", ".join(CONDITIONS) + ". Rows that are not OK are red."),
    ("", None),
    ("HOW TO USE (Claude Desktop: + -> Classic Outlook)", "h"),
    ("Update orders now", "Reads new emails and updates orders and contacts."),
    ("Record arrived delivery (photo)", "Attach a photo of the delivery note and send - the items go to Arrived Orders."),
    ("Open orders report", "Overdue and open orders, recent deliveries."),
    ("Set import start date", "The date from which emails are read."),
    ("Choose Excel file", "Use this file as the tracker."),
]


INSTRUCTIONS_LV = [
    ("Pasūtījumu uzskaite (Claude + Classic Outlook)", None),
    ("", None),
    ("Šo failu aizpilda Claude ar spraudni 'Classic Outlook'. Jūs varat arī labot un papildināt ar roku.", None),
    ("SVARĪGI: nemainiet kolonnu virsrakstus (1. rindu) - spraudnis atrod kolonnas pēc tiem.", "warn"),
    ("Kamēr Claude atjauno datus, aizveriet šo failu Excel datorā, kur darbojas Outlook.", "warn"),
    ("", None),
    ("LAPAS", "h"),
    ("Orders", "Piegādātājiem veiktie pasūtījumi - viena rinda katram pasūtījumam (no e-pastiem)."),
    ("Arrived Orders", "Saņemtās preces - viena rinda katrai pavadzīmes pozīcijai (no pavadzīmes foto)."),
    ("Supplier Contacts", "Piegādātāju kontaktpersonas - no e-pastu parakstiem; jauni kontakti tiek pievienoti automātiski."),
    ("Pārskats", "Kopsavilkums (tikai lasīšanai, atjaunojas katrā atjaunošanā): nokavētie un gaidāmie pasūtījumi, daļējas piegādes, pavadzīmes bez pasūtījuma, nesen saņemtais."),
    ("Ienākošās preces", "Pavadzīmes pa nedēļām ar pozīcijām un problēmām (tikai lasīšanai)."),
    ("Izlasītie e-pasti", "Glabājas tikai datorā ar Outlook (ne šajā failā). Ja e-pasts jānolasa vēlreiz, palūdziet Claude."),
    ("", None),
    ("ORDERS - kolonnas", "h"),
    ("Order No", "Pasūtījuma numurs, kā rakstīts e-pastā. Ja numura nav: projekta nr. + kas, piem. 'A26-01 Stikli'."),
    ("Project No", "Iekšējais projekta numurs, piem. A26-01."),
    ("Supplier / Contact", "Piegādātājs un kontaktpersona."),
    ("Order Date", "Pasūtījuma datums."),
    ("Items / Description, Quantity", "Kas pasūtīts un cik."),
    ("Amount, Currency", "Summa un valūta."),
    ("Delivery Date", "Plānotais / apstiprinātais piegādes datums. Nokavētie (datums pagājis, nav piegādāts) ir sarkani."),
    ("Dzeltena rinda", "Pienākusi pavadzīme, bet pasūtījums nav atrasts. Ierakstiet, kas pasūtīja un kam (Project No: "
                       "projekts vai, piem., Cehs), tad izdzēsiet 'TO FILL IN' no Notes."),
    ("Arrived Date", "Faktiskais saņemšanas datums (no pavadzīmes)."),
    ("Status", ", ".join(STATUSES) + "."),
    ("Status History", "Visas statusa izmaiņas ar datumiem (aizpilda Claude)."),
    ("Notes", "Piezīmes: izsekošanas nr., problēmas, bojājumi."),
    ("Source Emails, Email Count", "E-pasti, no kuriem informācija ņemta (aizpilda Claude)."),
    ("", None),
    ("ARRIVED ORDERS - kolonnas", "h"),
    ("Arrival Date, Delivery Note No", "Saņemšanas datums un pavadzīmes numurs."),
    ("Supplier, Order No, Project No", "Kam pieder piegāde."),
    ("Item Code, Item / Description", "Artikuls un nosaukums no pavadzīmes."),
    ("Quantity, Unit", "Saņemtais daudzums un mērvienība."),
    ("Condition", "OK, Damaged (bojāts), Missing (trūkst), Partial (daļēji), Wrong item (nepareiza prece). "
                  "Rindas, kas nav OK, ir sarkanas."),
    ("", None),
    ("KĀ LIETOT (Claude Desktop: + -> Classic Outlook)", "h"),
    ("Update orders now", "Nolasa jaunos e-pastus un atjauno pasūtījumus un kontaktus."),
    ("Record arrived delivery (photo)", "Pievienojiet pavadzīmes foto un nosūtiet - preces tiek ierakstītas lapā Arrived Orders."),
    ("Open orders report", "Nokavētie un atvērtie pasūtījumi, nesen saņemtās piegādes."),
    ("Set import start date", "No kura datuma lasīt e-pastus."),
    ("Choose Excel file", "Izvēlēties šo failu kā uzskaites failu."),
]

# Language of the instructions sheet. The column headers stay in English in every language: the plugin needs them.
INSTRUCTIONS = {"en": ("Instructions", INSTRUCTIONS_EN), "lv": ("Instrukcija", INSTRUCTIONS_LV)}


def build(path: Path, lang: str = "en") -> Path:
    if lang not in INSTRUCTIONS:
        sys.exit(f"Unknown language {lang!r}; available: {', '.join(INSTRUCTIONS)}")
    if path.exists():
        sys.exit(f"{path} already exists - choose another name, so nothing is overwritten.")
    t = OrderTracker(path)
    wb = t._load()  # creates the four sheets with the exact headers the plugin expects
    t._style(wb)

    def col(ws, header: str) -> str:
        for c in ws[1]:
            if c.value == header:
                return get_column_letter(c.column)
        raise KeyError(header)

    red = PatternFill("solid", fgColor="F8CBAD")
    green = PatternFill("solid", fgColor="E2EFDA")

    ws = wb[ORDERS_SHEET]
    st, dd = col(ws, "Status"), col(ws, "Delivery Date")
    dv = DataValidation(type="list", formula1='"' + ",".join(STATUSES) + '"', allow_blank=True,
                        showErrorMessage=False)  # warn-free: Claude may write another short status
    ws.add_data_validation(dv)
    dv.add(f"{st}2:{st}{ROWS}")
    closed = ",".join(f'${st}2="{s}"' for s in ("Delivered", "Invoiced", "Paid", "Cancelled"))
    ws.conditional_formatting.add(f"A2:{get_column_letter(ws.max_column)}{ROWS}", FormulaRule(
        formula=[f'AND(${dd}2<>"",${dd}2<TODAY(),NOT(OR({closed})))'], fill=red))
    ws.conditional_formatting.add(f"{st}2:{st}{ROWS}", FormulaRule(
        formula=[f'OR(${st}2="Delivered",${st}2="Invoiced",${st}2="Paid")'], fill=green))

    ws = wb[DELIVERIES_SHEET]
    cd = col(ws, "Condition")
    dv2 = DataValidation(type="list", formula1='"' + ",".join(CONDITIONS) + '"', allow_blank=True)
    ws.add_data_validation(dv2)
    dv2.add(f"{cd}2:{cd}{ROWS}")
    ws.conditional_formatting.add(f"A2:{get_column_letter(ws.max_column)}{ROWS}", FormulaRule(
        formula=[f'AND(${cd}2<>"",${cd}2<>"OK")'], fill=red))

    for title, dcols in ((ORDERS_SHEET, ("Order Date", "Delivery Date", "Arrived Date", "Last Update", "First Seen")),
                         (DELIVERIES_SHEET, ("Arrival Date",)), (CONTACTS_SHEET, ("First Seen", "Last Email"))):
        ws = wb[title]
        for h in dcols:
            letter = col(ws, h)
            for r in range(2, ROWS + 1):
                ws[f"{letter}{r}"].number_format = "yyyy-mm-dd"

    sheet_name, lines = INSTRUCTIONS[lang]
    ins = wb.create_sheet(sheet_name)
    ins.column_dimensions["A"].width = 36
    ins.column_dimensions["B"].width = 110
    for i, (a, b) in enumerate(lines, 1):
        ins.cell(i, 1, a)
        if b == "h":
            ins.cell(i, 1).font = Font(bold=True, color="1F4E78", size=12)
        elif b == "warn":
            ins.cell(i, 1).font = Font(bold=True, color="C00000")
        elif b:
            ins.cell(i, 2, b).alignment = Alignment(wrap_text=True, vertical="top")
            ins.cell(i, 1).font = Font(bold=True)
    ins["A1"].font = Font(bold=True, size=16, color="1F4E78")
    from outlook_mcp.overview import build_overview  # noqa: E402
    build_overview(wb)
    wb.active = 0
    wb.save(path)
    return path


if __name__ == "__main__":
    args = sys.argv[1:]
    lang = "en"
    if len(args) == 3 and args[0] == "--lang":
        lang, args = args[1], args[2:]
    if len(args) != 1:
        sys.exit(__doc__)
    out = build(Path(args[0]), lang)
    # sanity check: the plugin can write into it and keeps the extras
    print(f"Created {out}")
    print(load_workbook(out).sheetnames)
