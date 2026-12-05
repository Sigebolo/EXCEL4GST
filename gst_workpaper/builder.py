"""Build the GST workpaper workbook shell.

Everything the VBA needs is created here: sheets, tables, formulas, named
cells and validation. The VBA never hard-codes a row number or a sheet name
lookup; it resolves the tables by name (``tblTx``, ``tblCoding``, ``tblCOA``)
and the configuration cells by defined name (``Cfg_*``).

The workbook is intentionally a plain ``.xlsx`` until the macros are installed
by Excel, so it can be built on any OS (the server runs on Linux).
"""

from __future__ import annotations

import datetime as _dt
import re
from pathlib import Path
from typing import Iterable, Optional

from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

# --- Sheet names (the VBA resolves sheets through tables, never by index) ---
HOME = "Home"
SETUP = "Setup"
COA = "COA"
BANK = "Bank"
CODING = "Coding"
RETURN = "GST101"
WORKPAPER = "Workpaper"
CHECKS = "Checks"
MEMORY = "Memory"
HISTORY = "History"
LLMLOG = "LLMLog"
AUDIT = "Audit"
GUIDE = "Guide"

SHEETS = (HOME, SETUP, COA, BANK, CODING, RETURN, WORKPAPER, CHECKS, MEMORY, HISTORY, LLMLOG, AUDIT, GUIDE)

# --- Table names and columns (VBA looks columns up by these exact headers) ---
T_COA = "tblCOA"
T_TX = "tblTx"
T_CODING = "tblCoding"
T_MEMORY = "tblMemory"
T_HISTORY = "tblHistory"
T_HEADERMAP = "tblHeaderMap"

COA_COLS = ("Code", "Account", "Type", "GST Treatment", "Keywords", "Active", "Notes", "Judgement")
TX_COLS = ("ID", "Date", "Memo", "Amount", "Balance", "Source", "Fingerprint", "Imported")
CODING_COLS = (
    "Tx ID", "Date", "Memo", "Amount", "Code", "Account", "Type",
    "GST Treatment", "Taxable", "GST", "Net", "Method", "Confidence",
    "Reason", "Status", "Reviewed By", "Reviewed At",
)
MEMORY_COLS = (
    "Key", "Amount", "Code", "Uses", "Trust", "Source", "Last Seen", "Workpaper", "Sample",
)
HEADERMAP_COLS = ("Heading", "Rows", "Samples", "Code", "Status", "New Type", "New GST")
HISTORY_COLS = (
    "File", "Sheet", "Row", "Layout", "Payee", "Heading", "Code", "Status", "Reason",
    "File Hash",
)

HEADER_MAP_CODES = "HeaderMapCodeList"
# Formula alias for the GST101 boxes: "Box8" is also the cell address BOX8.
BOX_ALIAS = "GST101_Box"
HEADER_MAP_HELPER_COL = 26  # column Z, the plain-code helper kept for older workbooks
HEADER_MAP_LABEL_COL = 27  # column AA, the labelled helper the dropdown actually reads

GST_TREATMENTS = ("Standard", "Standard 50%", "Zero", "Exempt", "None")
ACCOUNT_TYPES = ("Income", "Expense", "Asset", "Liability", "Equity")
CODING_STATUSES = ("Uncoded", "Coded", "Review", "Excluded")

MONEY = '#,##0.00;[Red](#,##0.00)'
DATE_FMT = "dd mmm yyyy"

# --- Palette / styles ---
# One accent, neutral everything else (Tailwind slate + indigo scale).
INK = "0F172A"
SLATE = "475569"
MUTED = "64748B"
ACCENT = "334155"
PAPER = "FFFFFF"
LINE = "E2E8F0"
TAB_NEUTRAL = "CBD5E1"
# Shades offered for the step buttons (Setup > Button colour); VBA maps the
# same names in modGSTW_UI.ButtonColour, and also accepts any #RRGGBB.
BUTTON_COLOURS = ("Slate", "Graphite", "Navy", "Steel", "Teal", "Forest", "Plum", "Copper")
# Status tints: pale fill, strong text. Meaning only, never decoration.
BAD_FILL, BAD_TEXT = "FEF2F2", "B91C1C"
WARN_FILL, WARN_TEXT = "FFFBEB", "B45309"
GOOD_FILL, GOOD_TEXT = "F0FDF4", "15803D"

TITLE_FONT = Font(name="Segoe UI", size=22, bold=True, color=INK)
SUB_FONT = Font(name="Segoe UI", size=11, color=MUTED)
LABEL_FONT = Font(name="Segoe UI", size=10, bold=True, color=SLATE)
HEAD_FONT = Font(name="Segoe UI", size=10, bold=True, color=SLATE)
BODY_FONT = Font(name="Segoe UI", size=10, color=INK)
BOLD_FONT = Font(name="Segoe UI", size=10, bold=True, color=INK)
NOTE_FONT = Font(name="Segoe UI", size=9, italic=True, color=MUTED)

HEAD_FILL = PatternFill("solid", fgColor="F1F5F9")
LABEL_FILL = PatternFill("solid", fgColor="F8FAFC")
ACCENT_FILL = PatternFill("solid", fgColor="FEFCE8")
PAPER_FILL = PatternFill("solid", fgColor=PAPER)
TOTAL_FILL = PatternFill("solid", fgColor="F8FAFC")
THIN = Side(style="thin", color=LINE)
BOX = Border(bottom=THIN)


def _defined_name(wb: Workbook, name: str, ref: str) -> None:
    """Register a workbook-level name; supports openpyxl 3.0 and 3.1 APIs."""
    entry = DefinedName(name, attr_text=ref)
    try:  # openpyxl >= 3.1 (DefinedNameDict)
        wb.defined_names[name] = entry
    except TypeError:  # pragma: no cover - openpyxl 3.0 fallback
        wb.defined_names.append(entry)


def _header_row(ws, row: int, headers: Iterable[str], start_col: int = 1, width: Optional[dict] = None):
    for offset, header in enumerate(headers):
        cell = ws.cell(row=row, column=start_col + offset, value=header)
        cell.font = HEAD_FONT
        cell.fill = HEAD_FILL
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)
    ws.row_dimensions[row].height = 20
    if width:
        for header, col_width in width.items():
            if header in tuple(headers):
                idx = tuple(headers).index(header) + start_col
                ws.column_dimensions[get_column_letter(idx)].width = col_width


def _add_table(ws, name: str, ref: str, style: str = "TableStyleLight1") -> Table:
    table = Table(displayName=name, ref=ref)
    table.tableStyleInfo = TableStyleInfo(
        name=style,
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    ws.add_table(table)
    return table


def _money(ws, cell_range: str, fmt: str = MONEY) -> None:
    for row in ws[cell_range]:
        for cell in row:
            cell.number_format = fmt


def _as_date(value) -> Optional[_dt.date]:
    if value in (None, ""):
        return None
    if isinstance(value, _dt.datetime):
        return value.date()
    if isinstance(value, _dt.date):
        return value
    text = str(value).strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d/%m/%y", "%d %b %Y", "%d-%b-%Y"):
        try:
            return _dt.datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


# --- Default chart of accounts -------------------------------------------
# A compact NZ small-business chart, enough to code a first workpaper. The
# accountant edits this sheet; it is not tied to the server chart.
DEFAULT_COA = (
    ("200", "Sales", "Income", "Standard", "invoice;sale;sold;customer;revenue;shop"),
    ("210", "Sales - zero rated", "Income", "Zero", "export;zero rated;overseas"),
    ("220", "Rent received", "Income", "Standard", "rent received;rental income;tenant"),
    ("230", "Interest received", "Income", "Exempt", "interest received;interest credit"),
    ("240", "Other income", "Income", "Standard", "refund;rebate;cashback;insurance claim"),
    ("300", "Purchases", "Expense", "Standard", "supplier;stock;materials;wholesale;trade supply"),
    ("310", "Accounting fees", "Expense", "Standard", "accountant;accounting;bookkeeping;xero fee"),
    ("320", "Advertising & marketing", "Expense", "Standard", "google ads;facebook;meta;advert;marketing"),
    ("330", "Bank fees", "Expense", "Exempt", "account fee;bank fee;monthly a/c;transaction fee"),
    ("340", "Computer & software", "Expense", "Standard", "microsoft;software;subscription;adobe;saas"),
    ("350", "Consulting & subcontractors", "Expense", "Standard", "consultant;contractor;subcontract"),
    ("360", "Entertainment", "Expense", "Standard 50%", "restaurant;cafe;coffee;lunch;hospitality"),
    ("370", "Insurance", "Expense", "Standard", "insurance;premium;policy"),
    ("375", "Life insurance", "Expense", "Exempt", "life insurance;life cover;aia life"),
    ("380", "Interest & finance", "Expense", "Exempt", "interest;finance;loan;hire purchase"),
    ("390", "Motor vehicle", "Expense", "Standard", "fuel;petrol;diesel;z energy;mobil;gull;bp;caltex;parking;rego;wof"),
    ("400", "Office & stationery", "Expense", "Standard", "office;stationery;warehouse stationery;mitre 10;bunnings"),
    ("410", "Rates", "Expense", "Standard", "council;rates;regional rates"),
    ("420", "Rent & lease", "Expense", "Standard", "rent;lease;premises"),
    ("430", "Repairs & maintenance", "Expense", "Standard", "repair;maintenance;fix;service call"),
    ("440", "Subscriptions & memberships", "Expense", "Standard", "membership;subscription;association"),
    ("450", "Telephone & internet", "Expense", "Standard", "vodafone;spark;2degrees;one nz;internet;mobile"),
    ("460", "Travel & accommodation", "Expense", "Standard", "air nz;jetstar;hotel;motel;airport;taxi;uber"),
    ("470", "Wages & salaries", "Expense", "None", "wage;salary;payroll;paye"),
    ("480", "Shareholder drawings", "Expense", "None", "drawing;shareholder advance"),
    ("490", "General expenses", "Expense", "Standard", "general;misc;other expense"),
    ("1000", "Fixed assets", "Asset", "Standard", "equipment;vehicle purchase;furniture;asset"),
    ("1100", "Inventory", "Asset", "Standard", "inventory;stock on hand"),
    ("2000", "GST payable", "Liability", "None", "gst;ird"),
    ("2100", "Accounts payable", "Liability", "None", "payable;creditor"),
    ("3000", "Share capital", "Equity", "None", "share capital;capital introduced"),
    ("3100", "Retained earnings", "Equity", "None", "retained earnings;opening balance"),
)

# Accounts where a keyword hit still needs the accountant's call (business or
# private?). Keyed by code so the default tuples stay the same width.
COA_JUDGEMENT = {"360", "370", "375", "390", "480"}


def _setup_sheet(wb: Workbook) -> None:
    ws = wb.create_sheet(SETUP)
    ws.sheet_properties.tabColor = TAB_NEUTRAL
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 46
    ws.column_dimensions["D"].width = 62

    ws["B2"] = "Setup"
    ws["B2"].font = TITLE_FONT
    ws["B3"] = "The only setting you have to maintain is the LLM API key. Everything else is set once per client."
    ws["B3"].font = SUB_FONT

    def block(row: int, title: str) -> int:
        cell = ws.cell(row=row, column=2, value=title)
        cell.font = Font(name="Segoe UI", size=11, bold=True, color=ACCENT)
        ws.row_dimensions[row].height = 22
        return row + 1

    def field(row: int, label: str, value, name: str, fmt: Optional[str] = None,
              note: str = "") -> int:
        ws.cell(row=row, column=2, value=label).font = LABEL_FONT
        ws.cell(row=row, column=2).fill = LABEL_FILL
        cell = ws.cell(row=row, column=3, value=value)
        cell.font = BODY_FONT
        cell.fill = ACCENT_FILL
        cell.border = BOX
        if fmt:
            cell.number_format = fmt
        if note:
            ws.cell(row=row, column=4, value=note).font = NOTE_FONT
            ws.cell(row=row, column=4).alignment = Alignment(wrap_text=True, vertical="center")
        _defined_name(wb, name, f"'{SETUP}'!$C${row}")
        return row + 1

    row = block(5, "Client and period")
    row = field(row, "Client name", "", "Cfg_ClientName")
    row = field(row, "GST number", "", "Cfg_GSTNumber")
    row = field(row, "Period start", "", "Cfg_PeriodStart", DATE_FMT,
                "First day of the GST period being prepared.")
    row = field(row, "Period end", "", "Cfg_PeriodEnd", DATE_FMT,
                "Last day of the GST period being prepared.")
    row = field(row, "GST rate", 0.15, "Cfg_GSTRate", "0.00%",
                "NZ standard rate is 15%.")
    row = field(row, "Prepared by", "", "Cfg_PreparedBy")
    row = field(row, "Date order in bank files", "DMY", "Cfg_DateOrder", None,
                "DMY, MDY or Auto. DMY suits NZ bank exports.")
    row = field(row, "Bank / account label", "", "Cfg_BankName", None,
                "Printed on the workpaper, e.g. ANZ 01-0123-4567890-00.")
    row = field(row, "Opening bank balance", 0, "Cfg_OpeningBalance", MONEY,
                "Balance on the day before the first imported line. Lets the movement reconcile "
                "to the closing balance the bank printed.")

    row += 1
    row = block(row, "LLM")
    row = field(row, "API endpoint", "https://apihub.agnes-ai.com/v1/chat/completions",
                "Cfg_LLMEndpoint", None,
                "Any OpenAI-compatible chat completions endpoint.")
    row = field(row, "Model", "agnes-3.0-flash", "Cfg_LLMModel", None,
                "A small, fast, non-reasoning model is enough: it only picks account codes. "
                 "Reasoning models can take minutes per batch.")
    row = field(row, "API key", "", "Cfg_LLMKey", None,
                "The one thing to look after. Stored in this workbook only - keep the file in a "
                "controlled folder. Never email the workbook with the key filled in.")
    row = field(row, "Rows per request", 40, "Cfg_LLMBatch", "0",
                "Lower this if your provider rejects large requests.")
    row = field(row, "Minimum confidence", 0.75, "Cfg_MinConfidence", "0.00",
                "Below this the row is left for review instead of being coded.")
    row = field(row, "Max LLM rows per run", 400, "Cfg_MaxRows", "0",
                "A cost guard. Raise it when you are ready to code a full statement.")
    row = field(row, "Temperature", 0, "Cfg_Temperature", "0.0",
                "Keep at 0 so the same statement codes the same way every run.")

    row += 1
    row = block(row, "Learning")
    row = field(row, "Memory file", "GST_Memory.csv", "Cfg_MemoryPath", None,
                "Where learned codes live. A bare file name sits beside the workbook; a full path lets "
                "every job for this client share one memory.")
    row = field(row, "Header map file", "GST_HeaderMap.csv", "Cfg_HeaderMapPath", None,
                "Where old-workpaper headings are remembered. A bare file name sits beside the workbook; "
                "the same folder rule as the memory file keeps a client's map shared across jobs.")
    learn_auto_row = row
    row = field(row, "Learn automatically", "Y", "Cfg_LearnAuto", None,
                "Y adds reviewed, hand-typed and accepted LLM codes to the memory file on every build. "
                "Set N to keep this workbook from teaching the file.")

    row += 1
    row = block(row, "Appearance")
    colour_row = row
    row = field(row, "Button colour", "Slate", "Cfg_ButtonColour", None,
                "Colour of the step buttons on Home and History. Pick a shade, or type your own "
                "as #RRGGBB (for example #1F3A5F). The buttons redraw as soon as you change it.")
    colour_dv = DataValidation(type="list", formula1='"' + ",".join(BUTTON_COLOURS) + '"',
                               allow_blank=True, showErrorMessage=False)
    ws.add_data_validation(colour_dv)
    colour_dv.add(f"C{colour_row}")

    order_dv = DataValidation(type="list", formula1='"DMY,MDY,Auto"', allow_blank=False)
    ws.add_data_validation(order_dv)
    order_dv.add("C12")

    learn_dv = DataValidation(type="list", formula1='"Y,N"', allow_blank=False)
    ws.add_data_validation(learn_dv)
    learn_dv.add(f"C{learn_auto_row}")

    row += 1
    ws.cell(row=row, column=2, value="Notes").font = Font(name="Segoe UI", size=11, bold=True, color=ACCENT)
    notes = (
        "1. Fill the key once on the Setup sheet. The workbook keeps it there, and nowhere else.",
        "2. The key is sent only to the endpoint above, from this workbook, over HTTPS.",
        "3. Clear the key before sending the workbook to a client or storing it in a shared drive.",
        "4. Excel must be allowed to run macros: File > Info > Enable Content.",
    )
    for offset, note in enumerate(notes, start=1):
        cell = ws.cell(row=row + offset, column=2, value=note)
        cell.font = NOTE_FONT
        ws.merge_cells(start_row=row + offset, start_column=2, end_row=row + offset, end_column=4)

    for r in range(1, row + len(notes) + 2):
        ws.row_dimensions[r].height = ws.row_dimensions[r].height or 18
    ws.sheet_view.showGridLines = False


def _home_sheet(wb: Workbook) -> None:
    ws = wb.create_sheet(HOME, 0)
    ws.sheet_properties.tabColor = ACCENT
    ws.sheet_view.showGridLines = False
    widths = {"A": 3, "B": 22, "C": 18, "D": 18, "E": 18, "F": 18, "G": 18, "H": 18}
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    ws["B2"] = "GST WORKPAPER"
    ws["B2"].font = TITLE_FONT
    ws["B3"] = "=Cfg_ClientName"
    ws["B3"].font = Font(name="Segoe UI", size=13, color=SLATE)
    ws["B4"] = '=IF(Cfg_PeriodStart="","Set the period in Setup","Period "&TEXT(Cfg_PeriodStart,"dd mmm yyyy")&" to "&TEXT(Cfg_PeriodEnd,"dd mmm yyyy")&"  |  GST "&Cfg_GSTNumber)'
    ws["B4"].font = SUB_FONT

    cards = (
        ("KPI_Imported", "Imported", '=COUNTIF(tblTx[ID],"<>")'),
        ("KPI_Coded", "Coded", '=COUNTIFS(tblCoding[Status],"Coded",tblCoding[Tx ID],"<>")'),
        ("KPI_Review", "Needs review", '=COUNTIFS(tblCoding[Status],"Review",tblCoding[Tx ID],"<>")'),
        ("KPI_Uncoded", "Uncoded", '=COUNTIFS(tblCoding[Status],"Uncoded",tblCoding[Tx ID],"<>")'),
        ("KPI_Box15", "Box 15 - GST to pay", "=GST101_Box15"),
        ("KPI_ChecksFailed", "Checks failing", '=COUNTIF(tblChecks[Result],"FAIL")'),
        ("KPI_UncodedValue", "Uncoded value", '=SUMIFS(tblCoding[Amount],tblCoding[Code],"",tblCoding[Tx ID],"<>")'),
    )
    col = 2
    for name, label, formula in cards:
        head = ws.cell(row=6, column=col, value=label)
        head.font = Font(name="Segoe UI", size=9, bold=True, color=MUTED)
        head.fill = PatternFill("solid", fgColor="F8FAFC")
        head.border = BOX
        head.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        value = ws.cell(row=7, column=col, value=formula)
        value.font = Font(name="Segoe UI", size=18, bold=True, color=INK)
        value.fill = PAPER_FILL
        value.alignment = Alignment(horizontal="center", vertical="center")
        value.border = BOX
        if name in ("KPI_Box15", "KPI_UncodedValue"):
            value.number_format = MONEY
        _defined_name(wb, name, f"'{HOME}'!${get_column_letter(col)}$7")
        col += 1
    ws.row_dimensions[6].height = 30
    ws.row_dimensions[7].height = 34

    # A card that needs a person turns amber or red, so the eye goes there first.
    for name, fill, text in (("KPI_Review", WARN_FILL, WARN_TEXT), ("KPI_Uncoded", BAD_FILL, BAD_TEXT),
                             ("KPI_ChecksFailed", BAD_FILL, BAD_TEXT)):
        index = [c[0] for c in cards].index(name)
        ref = f"{get_column_letter(2 + index)}7"
        ws.conditional_formatting.add(ref, CellIsRule(
            operator="greaterThan", formula=["0"], fill=PatternFill("solid", fgColor=fill),
            font=Font(color=text, bold=True)))

    # One line that always says what to do next, worked out from the cards.
    ws["B8"] = "Next step"
    ws["B8"].font = Font(name="Segoe UI", size=10, bold=True, color=SLATE)
    ws["C8"] = ('=IF(OR(Cfg_PeriodStart="",Cfg_GSTNumber=""),'
                '"Fill in the shaded cells on the Setup sheet (GST number and period).",'
                'IF(KPI_Imported=0,"Press 1 Import bank file.",'
                'IF(KPI_Uncoded>0,KPI_Uncoded&" line(s) have no code: press 3 to code them with the AI, '
                'or type codes on the Coding sheet.",'
                'IF(KPI_Review>0,"Check the "&KPI_Review&" amber Review line(s) on the Coding sheet, '
                'then press 4 Build workpaper and checks.",'
                'IF(KPI_ChecksFailed>0,"Open the Checks sheet: "&KPI_ChecksFailed&" check(s) are red.",'
                '"All checks pass. Read GST101, then clear the API key before you send the file.")))))')
    ws["C8"].font = Font(name="Segoe UI", size=12, bold=True, color=ACCENT)
    ws.merge_cells("C8:H8")
    ws.row_dimensions[8].height = 24

    ws["B10"] = "Run"
    ws["B10"].font = Font(name="Segoe UI", size=11, bold=True, color=ACCENT)
    ws["B11"] = ("No buttons below? Click Enable Content on the yellow bar at the top of Excel, then close "
                 "and reopen this file. Each button is one step; Run steps 2-4 does steps 2 to 4 in order.")
    ws["B11"].font = NOTE_FONT
    ws.merge_cells("B11:H11")

    ws["B33"] = "Before the first job: fill the shaded cells on Setup"
    ws["B33"].font = Font(name="Segoe UI", size=12, bold=True, color=ACCENT)
    lines = (
        "Setup holds the client, GST number, period, opening bank balance and the AI key.",
        "After that the macros, the GST boxes and the workpaper look after themselves.",
        "",
        "1. Import bank file - reads the CSV, refuses duplicates, then codes with the rules and",
        "   rebuilds the workpaper in the same click. No second button to remember.",
        "2. Auto-code - this workbook's payee memory, then codes learned from earlier workpapers, then",
        "   chart keywords. A learned code is marked Method = Learned, so the evidence stays visible.",
        "3. LLM code - the model codes only rows the rules could not prove and the memory has not seen.",
        "4. Build workpaper - rewrites the summary, the needs-attention list and the checks.",
        "",
        "Shaded cells are inputs. Everything else is calculated or written by the macros.",
    )
    for offset, line in enumerate(lines, start=34):
        cell = ws.cell(row=offset, column=2, value=line)
        cell.font = BODY_FONT if line[:1].isdigit() else NOTE_FONT
    _brand(ws, logo_anchor="H2", credit_row=46)
    ws.sheet_view.zoomScale = 110


def _coa_sheet(wb: Workbook) -> int:
    ws = wb.create_sheet(COA)
    ws.sheet_properties.tabColor = TAB_NEUTRAL
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Chart of accounts"
    ws["A1"].font = TITLE_FONT

    header_row = 3
    _header_row(ws, header_row, COA_COLS, width={
        "Code": 10, "Account": 34, "Type": 12, "GST Treatment": 16,
        "Keywords": 58, "Active": 8, "Notes": 30, "Judgement": 11,
    })
    for offset, (code, account, kind, treatment, keywords) in enumerate(DEFAULT_COA):
        r = header_row + 1 + offset
        values = (code, account, kind, treatment, keywords, "Y", "",
                  "Y" if code in COA_JUDGEMENT else "")
        for c, value in enumerate(values, start=1):
            cell = ws.cell(row=r, column=c, value=value)
            cell.font = BODY_FONT
            cell.alignment = Alignment(vertical="center")
            if c == 1:
                cell.number_format = "@"
            if c == 5:
                cell.alignment = Alignment(vertical="center", wrap_text=False)
    last = header_row + len(DEFAULT_COA)
    _add_table(ws, T_COA, f"A{header_row}:H{last}", style="TableStyleMedium7")
    ws.freeze_panes = f"A{header_row + 1}"

    type_dv = DataValidation(type="list", formula1='"' + ",".join(ACCOUNT_TYPES) + '"', allow_blank=True)
    treatment_dv = DataValidation(type="list", formula1='"' + ",".join(GST_TREATMENTS) + '"', allow_blank=True)
    judgement_dv = DataValidation(type="list", formula1='"Y"', allow_blank=True)
    ws.add_data_validation(type_dv)
    ws.add_data_validation(treatment_dv)
    ws.add_data_validation(judgement_dv)
    type_dv.add(f"C{header_row + 1}:C{header_row + 500}")
    treatment_dv.add(f"D{header_row + 1}:D{header_row + 500}")
    judgement_dv.add(f"H{header_row + 1}:H{header_row + 500}")

    ws["A2"] = ("Type drives the GST101 boxes. GST Treatment drives GST: Standard is 15/115, "
                "Standard 50% claims half (entertainment), Zero keeps the sale in Box 5/6 with no GST, "
                "Exempt and None pay no GST and stay out of Box 5.")
    ws["A2"].font = NOTE_FONT
    ws.merge_cells("A2:H2")
    _defined_name(wb, "COA_FirstDataRow", f"'{COA}'!$A${header_row + 1}")
    return last


def _bank_sheet(wb: Workbook) -> str:
    ws = wb.create_sheet(BANK)
    ws.sheet_properties.tabColor = TAB_NEUTRAL
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Bank transactions"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = "Imported by the macros. Do not edit or sort here - the IDs are the join to Coding."
    ws["A2"].font = NOTE_FONT
    ws["A3"] = ""
    header_row = 4
    _header_row(ws, header_row, TX_COLS, width={
        "ID": 10, "Date": 12, "Memo": 70, "Amount": 15, "Balance": 15,
        "Source": 22, "Fingerprint": 16, "Imported": 18,
    })
    # One blank row so the table is valid before the first import.
    for c in range(1, len(TX_COLS) + 1):
        ws.cell(row=header_row + 1, column=c).fill = PAPER_FILL
    _add_table(ws, T_TX, f"A{header_row}:H{header_row + 1}", style="TableStyleLight1")
    ws.freeze_panes = f"A{header_row + 1}"
    _money(ws, f"D{header_row + 1}:E{header_row + 1}")
    for r in range(header_row + 1, header_row + 2):
        ws.cell(row=r, column=2).number_format = DATE_FMT
        ws.cell(row=r, column=8).number_format = "yyyy-mm-dd hh:mm"
    return f"A{header_row}:H{header_row + 1}"


def _file_formula(formula: str, table: str) -> str:
    """The `[@Col]` / `[@[Col Name]]` shorthand is Excel *display* syntax only.

    A cell formula stored in the file must spell the this-row reference out as
    `tbl[[#This Row],[Col]]`; Excel refuses to open a workbook that stores the
    shorthand (verified in Excel 16 on 2026-12-04: Workbooks.Open fails outright).
    VBA `.Formula` assignments go through Excel's own parser, so they may keep `@`.
    """
    formula = re.sub(r"\[@\[([^\]]+)\]\]", lambda m: "%s[[#This Row],[%s]]" % (table, m.group(1)),
                     formula)
    return re.sub(r"\[@([^\[\]]+)\]", lambda m: "%s[[#This Row],[%s]]" % (table, m.group(1)),
                  formula)


def _coding_sheet(wb: Workbook) -> None:
    ws = wb.create_sheet(CODING)
    ws.sheet_properties.tabColor = ACCENT
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Coding"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = ("Code is the only editable accounting field. Account, Type, Treatment, Taxable, GST and Net "
                "are formulas from the chart of accounts, so a mis-typed code can never silently change a box.")
    ws["A2"].font = NOTE_FONT
    ws.merge_cells("A2:M2")
    header_row = 4
    widths = {
        "Tx ID": 10, "Date": 12, "Memo": 60, "Amount": 14, "Code": 9, "Account": 30,
        "Type": 11, "GST Treatment": 15, "Taxable": 9, "GST": 12, "Net": 13,
        "Method": 10, "Confidence": 11, "Reason": 44, "Status": 11,
        "Reviewed By": 13, "Reviewed At": 17,
    }
    _header_row(ws, header_row, CODING_COLS, width=widths)
    r = header_row + 1
    # Blank template row: the calculated columns must exist before the macros
    # add rows, so every imported row inherits live formulas.
    formulas = {
        "Account": '=IFERROR(VLOOKUP([@Code],tblCOA[[Code]:[Account]],2,FALSE),"")',
        "Type": '=IFERROR(VLOOKUP([@Code],tblCOA[[Code]:[Type]],3,FALSE),"")',
        "GST Treatment": '=IFERROR(VLOOKUP([@Code],tblCOA[[Code]:[GST Treatment]],4,FALSE),"")',
        "Taxable": '=IF(OR([@[GST Treatment]]="Standard",[@[GST Treatment]]="Standard 50%"),"Yes","No")',
        "GST": ('=IF(OR([@Amount]="",[@Code]=""),0,'
                'IF([@Taxable]="Yes",'
                'IF([@[GST Treatment]]="Standard 50%",'
                'ROUND(([@Amount]-[@Amount]/(1+Cfg_GSTRate))*0.5,2),'
                'ROUND([@Amount]-[@Amount]/(1+Cfg_GSTRate),2)),0))'),
        "Net": "=[@Amount]-[@GST]",
    }
    for c, name in enumerate(CODING_COLS, start=1):
        cell = ws.cell(row=r, column=c)
        cell.fill = PAPER_FILL
        cell.font = BODY_FONT
        if name in formulas:
            cell.value = _file_formula(formulas[name], T_CODING)
        if name in ("Amount", "GST", "Net"):
            cell.number_format = MONEY
        elif name == "Date":
            cell.number_format = DATE_FMT
        elif name == "Confidence":
            cell.number_format = "0.00"
    _add_table(ws, T_CODING, f"A{header_row}:Q{header_row + 1}", style="TableStyleLight1")
    code_col = CODING_COLS.index("Code") + 1
    code_letter = get_column_letter(code_col)
    for row in range(r, 5001):
        ws.cell(row=row, column=code_col).number_format = "@"
    # A warning, not a stop: the accountant may still type a code the chart
    # does not have yet, but is told so at once instead of finding a blank
    # Account later.
    code_dv = DataValidation(
        type="list",
        formula1='INDIRECT("tblCOA[Code]")',
        allow_blank=True,
        showErrorMessage=True,
        errorStyle="warning",
        errorTitle="Code not in the chart",
        error="This code is not in the chart of accounts, so the row will not reach the return. "
              "Pick a code from the list, or add the account on the COA sheet first.",
    )
    ws.add_data_validation(code_dv)
    code_dv.add(f"{code_letter}{r}:{code_letter}5000")

    # Status colours: rows that need a person stand out without a filter.
    status_letter = get_column_letter(CODING_COLS.index("Status") + 1)
    status_range = f"{status_letter}{r}:{status_letter}5000"
    ws.conditional_formatting.add(status_range, CellIsRule(
        operator="equal", formula=['"Uncoded"'], fill=PatternFill("solid", fgColor=BAD_FILL),
        font=Font(color=BAD_TEXT, bold=True)))
    ws.conditional_formatting.add(status_range, CellIsRule(
        operator="equal", formula=['"Review"'], fill=PatternFill("solid", fgColor=WARN_FILL),
        font=Font(color=WARN_TEXT, bold=True)))
    ws.freeze_panes = f"E{header_row + 1}"
    ws.column_dimensions["D"].width = 14


def _return_sheet(wb: Workbook) -> None:
    ws = wb.create_sheet(RETURN)
    ws.sheet_properties.tabColor = INK
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 52
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 72

    ws["A1"] = "GST101"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = "=Cfg_ClientName"
    ws["A2"].font = Font(name="Segoe UI", size=12, color=SLATE)
    ws["A3"] = '="GST "&Cfg_GSTNumber&"  |  "&TEXT(Cfg_PeriodStart,"dd mmm yyyy")&" to "&TEXT(Cfg_PeriodEnd,"dd mmm yyyy")'
    ws["A3"].font = SUB_FONT

    header_row = 5
    _header_row(ws, header_row, ("Box", "Description", "Amount", "Where it comes from"))

    rows = (
        (5, "Total sales and income", "=SUMIFS(tblCoding[Amount],tblCoding[Type],\"Income\",tblCoding[Taxable],\"Yes\")+SUMIFS(tblCoding[Amount],tblCoding[Type],\"Income\",tblCoding[GST Treatment],\"Zero\")",
         "Income coded to standard-rated or zero-rated accounts."),
        (6, "Zero-rated supplies", "=SUMIFS(tblCoding[Amount],tblCoding[Type],\"Income\",tblCoding[GST Treatment],\"Zero\")",
         "Income whose account treatment is Zero."),
        (8, "GST on sales", "=SUMIFS(tblCoding[GST],tblCoding[Type],\"Income\")",
         "15/115 of standard-rated income, half of it for Standard 50% accounts."),
        (9, "Debit adjustments", 0, "Manual: credit notes, bad debts recovered, adjustments."),
        (10, "GST collected", "=GST101_Box8+GST101_Box9", "Box 8 plus Box 9."),
        (11, "Total purchases and expenses", "=-SUMIFS(tblCoding[Amount],tblCoding[Type],\"Expense\",tblCoding[Taxable],\"Yes\")-SUMIFS(tblCoding[Amount],tblCoding[Type],\"Asset\",tblCoding[Taxable],\"Yes\")",
         "Taxable purchases and expenses including GST (Box 13 reconciles to this)."),
        (12, "GST on purchases", "=-SUMIFS(tblCoding[GST],tblCoding[Type],\"Expense\")-SUMIFS(tblCoding[GST],tblCoding[Type],\"Asset\")",
         "Input GST on coded purchases, expenses and taxable assets."),
        (13, "Credit adjustments", 0, "Manual: credit notes received, adjustments."),
        (14, "Total GST credit", "=GST101_Box12+GST101_Box13", "Box 12 plus Box 13."),
        (15, "GST to pay (or refund)", "=GST101_Box10-GST101_Box14", "Positive pays IRD; negative is a refund."),
    )
    for offset, (box, description, value, source) in enumerate(rows):
        r = header_row + 1 + offset
        ws.cell(row=r, column=1, value=box).font = BOLD_FONT
        ws.cell(row=r, column=1).alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=2, value=description).font = BODY_FONT
        cell = ws.cell(row=r, column=3, value=value)
        cell.number_format = MONEY
        cell.font = BOLD_FONT if box in (10, 14, 15) else BODY_FONT
        ws.cell(row=r, column=4, value=source).font = NOTE_FONT
        ws.cell(row=r, column=4).alignment = Alignment(wrap_text=True, vertical="center")
        if box in (10, 14, 15):
            for c in (1, 2, 3):
                ws.cell(row=r, column=c).fill = TOTAL_FILL
        if box == 15:
            ws.cell(row=r, column=3).font = Font(name="Segoe UI", size=12, bold=True, color=ACCENT)
        _defined_name(wb, f"Box{box}", f"'{RETURN}'!$C${r}")
        _defined_name(wb, f"{BOX_ALIAS}{box}", f"'{RETURN}'!$C${r}")

    note_row = header_row + len(rows) + 2
    ws.cell(row=note_row, column=1, value="Supporting figures").font = Font(name="Segoe UI", size=11, bold=True, color=ACCENT)
    support = (
        ("Income total", "=SUMIFS(tblCoding[Amount],tblCoding[Type],\"Income\")"),
        ("Expense total", "=SUMIFS(tblCoding[Amount],tblCoding[Type],\"Expense\")"),
        ("Transactions in period", '=COUNTIFS(tblCoding[Tx ID],"<>")'),
        ("Uncoded rows", '=COUNTIFS(tblCoding[Tx ID],"<>",tblCoding[Status],"Uncoded")'),
        ("Net GST position", "=GST101_Box15"),
    )
    for offset, (label, formula) in enumerate(support, start=1):
        r = note_row + offset
        ws.cell(row=r, column=2, value=label).font = BODY_FONT
        cell = ws.cell(row=r, column=3, value=formula)
        cell.number_format = MONEY
        cell.font = BODY_FONT
    ws.cell(row=note_row + len(support) + 2, column=1,
            value="Boxes 9 and 13 are the only typed figures. Everything else is a formula over the Coding sheet.").font = NOTE_FONT

    ws.print_area = f"A1:D{note_row + len(support) + 2}"
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def _workpaper_sheet(wb: Workbook) -> None:
    ws = wb.create_sheet(WORKPAPER)
    ws.sheet_properties.tabColor = TAB_NEUTRAL
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 4
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 40
    ws.column_dimensions["D"].width = 16
    ws.column_dimensions["E"].width = 16
    ws.column_dimensions["F"].width = 16
    ws.column_dimensions["G"].width = 16

    ws["B2"] = "GST Workpaper"
    ws["B2"].font = TITLE_FONT
    ws["B3"] = "=Cfg_ClientName"
    ws["B3"].font = Font(name="Segoe UI", size=12, color=SLATE)
    ws["B4"] = '="Period "&TEXT(Cfg_PeriodStart,"dd mmm yyyy")&" to "&TEXT(Cfg_PeriodEnd,"dd mmm yyyy")&"  |  "&Cfg_BankName'
    ws["B4"].font = SUB_FONT

    _header_row(ws, 6, ("Code", "Account", "Gross", "GST", "Net"), start_col=2)
    ws["B8"] = "Run Build workpaper to write the account detail. The sections follow the chart of accounts."
    ws["B8"].font = NOTE_FONT
    ws.merge_cells("B8:G8")

    ws.print_area = "A1:G120"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def _checks_sheet(wb: Workbook) -> str:
    ws = wb.create_sheet(CHECKS)
    ws.sheet_properties.tabColor = TAB_NEUTRAL
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Checks"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = "A workpaper is only fileable when every blocking check passes. Nothing is hidden in a hard-coded range."
    ws["A2"].font = NOTE_FONT

    header_row = 4
    _header_row(ws, header_row, ("Check", "Result", "Severity", "What it proves"),
                width={"Check": 52, "Result": 10, "Severity": 12, "What it proves": 84})

    checks = (
        ("Every bank row has been coded",
         # A row whose code was cleared by hand keeps Status "Coded" but falls out
         # of every box, so a blank Code fails this check too.
         '=IF(COUNTIFS(tblCoding[Tx ID],"<>",tblCoding[Status],"Uncoded")+COUNTIFS(tblCoding[Tx ID],"<>",tblCoding[Status],"<>Excluded",tblCoding[Code],"")=0,"PASS","FAIL")',
         "Blocking", "No transaction is missing from the return."),
        ("No duplicate bank rows",
         '=IF(SUMPRODUCT((tblTx[Fingerprint]<>"")*(COUNTIF(tblTx[Fingerprint],tblTx[Fingerprint])>1))=0,"PASS","FAIL")',
         "Blocking", "The same line was not imported twice with a different ID."),
        ("Bank total agrees with the coding total",
         '=IF(ABS(SUM(tblTx[Amount])-SUM(tblCoding[Amount]))<0.005,"PASS","FAIL")',
         "Blocking", "Every banked dollar reached the workpaper once."),
        ("Every code exists in the chart",
         '=IF(COUNTIFS(tblCoding[Tx ID],"<>",tblCoding[Code],"<>",tblCoding[Account],"")=0,"PASS","FAIL")',
         "Blocking", "Every code typed on Coding is an account in the chart."),
        ("Every coded row has a GST treatment",
         '=IF(COUNTIFS(tblCoding[Tx ID],"<>",tblCoding[Code],"<>",tblCoding[GST Treatment],"")=0,"PASS","FAIL")',
         "Blocking", "GST is known for every coded row."),
        ("Box 15 = Box 10 - Box 14",
         '=IF(ABS(GST101_Box15-(GST101_Box10-GST101_Box14))<0.005,"PASS","FAIL")',
         "Blocking", "The return lines add up."),
        ("GST number and period are set",
         '=IF(AND(Cfg_GSTNumber<>"",Cfg_PeriodStart<>"",Cfg_PeriodEnd<>""),"PASS","FAIL")',
         "Blocking", "The return can be identified and filed."),
        ("GST rate is a sensible percentage",
         '=IF(AND(Cfg_GSTRate>=0,Cfg_GSTRate<1),"PASS","FAIL")',
         "Blocking", "A mis-keyed rate cannot scale the whole return."),
        ("Bank movement reconciles to the closing balance",
         '=IF(COUNT(tblTx[Balance])=0,"PASS",IF(ABS((Cfg_OpeningBalance+SUM(tblTx[Amount]))'
         '-INDEX(tblTx[Balance],COUNT(tblTx[Balance])))<0.01,"PASS","FAIL"))',
         "Blocking", "Opening balance plus every imported amount equals the last balance printed."),
        ("Rows needing review are cleared",
         '=IF(COUNTIFS(tblCoding[Status],"Review",tblCoding[Tx ID],"<>")=0,"PASS","FAIL")',
         "Warning", "The accountant has looked at every low-confidence row."),
        ("API key is set when rows still need coding",
         '=IF(OR(COUNTIFS(tblCoding[Status],"Uncoded",tblCoding[Tx ID],"<>")=0,Cfg_LLMKey<>""),"PASS","FAIL")',
         "Warning", "The AI coding step can run if you ask it to."),
    )
    for offset, (name, formula, severity, proof) in enumerate(checks):
        r = header_row + 1 + offset
        ws.cell(row=r, column=1, value=name).font = BODY_FONT
        result = ws.cell(row=r, column=2, value=formula)
        result.font = BOLD_FONT
        result.alignment = Alignment(horizontal="center")
        result.number_format = "@"
        ws.cell(row=r, column=3, value=severity).font = BODY_FONT
        ws.cell(row=r, column=4, value=proof).font = NOTE_FONT
        ws.cell(row=r, column=4).alignment = Alignment(wrap_text=True, vertical="center")
    last = header_row + len(checks)
    _add_table(ws, "tblChecks", f"A{header_row}:D{last}", style="TableStyleLight1")
    first = header_row + 1
    result_range = f"B{first}:B{last}"
    ws.conditional_formatting.add(result_range, CellIsRule(
        operator="equal", formula=['"PASS"'], fill=PatternFill("solid", fgColor=GOOD_FILL),
        font=Font(color=GOOD_TEXT, bold=True)))
    # A failing warning is amber; a failing blocking check is red.
    ws.conditional_formatting.add(result_range, FormulaRule(
        formula=[f'AND(B{first}="FAIL",C{first}="Warning")'],
        fill=PatternFill("solid", fgColor=WARN_FILL), font=Font(color=WARN_TEXT, bold=True),
        stopIfTrue=True))
    ws.conditional_formatting.add(result_range, CellIsRule(
        operator="equal", formula=['"FAIL"'], fill=PatternFill("solid", fgColor=BAD_FILL),
        font=Font(color=BAD_TEXT, bold=True)))
    ws.freeze_panes = f"A{header_row + 1}"
    return f"A{header_row}:D{last}"


def _memory_sheet(wb: Workbook) -> None:
    ws = wb.create_sheet(MEMORY)
    ws.sheet_properties.tabColor = TAB_NEUTRAL
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Learned codes"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = ("Reviewed, hand-typed and accepted LLM codes are remembered here and in the memory file "
                "beside the workbook. Auto-code asks this list before the LLM, so a supplier coded once "
                "is coded again without a call. Delete a row to forget a supplier; a blank Amount "
                "means the code applies whatever the amount.")
    ws["A2"].font = NOTE_FONT
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="center")
    ws.merge_cells("A2:I2")
    ws.row_dimensions[2].height = 40

    header_row = 4
    _header_row(ws, header_row, MEMORY_COLS, width={
        "Key": 34, "Amount": 12, "Code": 9, "Uses": 7, "Trust": 7, "Source": 10,
        "Last Seen": 12, "Workpaper": 30, "Sample": 56,
    })
    for c in range(1, len(MEMORY_COLS) + 1):
        ws.cell(row=header_row + 1, column=c).fill = PAPER_FILL
    ws.cell(row=header_row + 1, column=2).number_format = MONEY
    _add_table(ws, T_MEMORY, f"A{header_row}:I{header_row + 1}", style="TableStyleLight1")
    code_col = MEMORY_COLS.index("Code") + 1
    for row in range(header_row + 1, header_row + 5001):
        ws.cell(row=row, column=code_col).number_format = "@"
    ws.freeze_panes = f"A{header_row + 1}"


def _history_sheet(wb: Workbook) -> None:
    ws = wb.create_sheet(HISTORY)
    ws.sheet_properties.tabColor = TAB_NEUTRAL
    ws.sheet_view.showGridLines = False
    ws["A1"] = "History"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = ("Old workpapers read by Eat old workpapers. The layout shown here can be changed, "
                "then Scan again re-reads the same files. Each unmapped heading is asked once per client "
                "and saved in the header map file on Setup. Finish writes the learned codes to Memory.")
    ws["A2"].font = NOTE_FONT
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="center")
    ws.merge_cells("A2:I2")
    ws.row_dimensions[2].height = 40

    # Buttons are drawn by modGSTW_UI on rows 4 and 6, above both tables.
    header_row = 8
    _header_row(ws, header_row, HISTORY_COLS, width={
        "File": 30, "Sheet": 18, "Row": 7, "Layout": 12, "Payee": 38,
        "Heading": 28, "Code": 9, "Status": 16, "Reason": 58,
    })
    for c in range(1, len(HISTORY_COLS) + 1):
        ws.cell(row=header_row + 1, column=c).fill = PAPER_FILL
    _add_table(ws, T_HISTORY, f"A{header_row}:J{header_row + 1}", style="TableStyleLight1")
    history_code_col = HISTORY_COLS.index("Code") + 1
    for row in range(header_row + 1, header_row + 5001):
        ws.cell(row=row, column=history_code_col).number_format = "@"

    layout_dv = DataValidation(
        type="list", formula1='"Vertical,Horizontal,Skip"', allow_blank=True
    )
    ws.add_data_validation(layout_dv)
    layout_dv.add(f"D{header_row + 1}:D{header_row + 1000}")

    # The mapping list sits to the right so either table can grow on its own.
    map_start = 12  # L
    _header_row(ws, header_row, HEADERMAP_COLS, start_col=map_start, width={
        "Heading": 30, "Rows": 8, "Samples": 46, "Code": 12, "Status": 18,
        "New Type": 12, "New GST": 14,
    })
    for c in range(map_start, map_start + len(HEADERMAP_COLS)):
        ws.cell(row=header_row + 1, column=c).fill = PAPER_FILL
    map_end = get_column_letter(map_start + len(HEADERMAP_COLS) - 1)
    _add_table(ws, T_HEADERMAP, f"L{header_row}:{map_end}{header_row + 1}", style="TableStyleLight1")
    ws.freeze_panes = f"A{header_row + 1}"

    # A list validation cannot mix a table reference with the literal IGNORE,
    # so the dropdown reads the labelled helper range instead. Column AA is the
    # list the dropdown uses; column Z stays a plain-code list for old files.
    code_row = HEADERMAP_COLS.index("Code")
    code_col = get_column_letter(map_start + code_row)
    code_dv = DataValidation(
        type="list", formula1=HEADER_MAP_CODES, allow_blank=True, showErrorMessage=False
    )
    ws.add_data_validation(code_dv)
    code_dv.add(f"{code_col}{header_row + 1}:{code_col}{header_row + 1000}")
    for r in range(header_row + 1, header_row + 501):
        cell = ws.cell(row=r, column=map_start + code_row)
        cell.fill = ACCENT_FILL
        cell.number_format = "@"

    type_row = HEADERMAP_COLS.index("New Type")
    type_col = get_column_letter(map_start + type_row)
    type_dv = DataValidation(
        type="list", formula1='"' + ",".join(ACCOUNT_TYPES) + '"', allow_blank=True,
        showErrorMessage=False,
    )
    ws.add_data_validation(type_dv)
    type_dv.add(f"{type_col}{header_row + 1}:{type_col}{header_row + 1000}")

    gst_row = HEADERMAP_COLS.index("New GST")
    gst_col = get_column_letter(map_start + gst_row)
    gst_dv = DataValidation(
        type="list", formula1='"' + ",".join(GST_TREATMENTS) + '"', allow_blank=True,
        showErrorMessage=False,
    )
    ws.add_data_validation(gst_dv)
    gst_dv.add(f"{gst_col}{header_row + 1}:{gst_col}{header_row + 1000}")

    helper_letter = get_column_letter(HEADER_MAP_HELPER_COL)
    label_letter = get_column_letter(HEADER_MAP_LABEL_COL)
    ws.cell(row=1, column=HEADER_MAP_HELPER_COL, value="Header map codes").font = NOTE_FONT
    ws.cell(row=1, column=HEADER_MAP_LABEL_COL, value="Header map choices").font = NOTE_FONT
    ws.cell(row=2, column=HEADER_MAP_HELPER_COL, value="IGNORE").font = BODY_FONT
    _put_text(ws.cell(row=2, column=HEADER_MAP_LABEL_COL), "IGNORE")
    _put_text(ws.cell(row=3, column=HEADER_MAP_LABEL_COL), "NEW - Add as new account")
    _defined_name(wb, HEADER_MAP_CODES, f"'{HISTORY}'!${label_letter}$2:${label_letter}$3")
    ws.column_dimensions[helper_letter].hidden = True
    ws.column_dimensions[label_letter].hidden = True


def _refresh_header_map_codes(wb: Workbook) -> None:
    """Rebuild the IGNORE/NEW/chart helper after the chart is final."""
    if HISTORY not in wb.sheetnames or COA not in wb.sheetnames:
        return
    ws = wb[HISTORY]
    chart = wb[COA]
    table = chart.tables[T_COA]
    match = re.match(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", table.ref)
    if not match:
        return
    header_row, last_row = int(match.group(2)), int(match.group(4))
    code_col = COA_COLS.index("Code") + 1
    account_col = COA_COLS.index("Account") + 1
    accounts = []
    for r in range(header_row + 1, last_row + 1):
        code = chart.cell(row=r, column=code_col).value
        if code not in (None, ""):
            account = chart.cell(row=r, column=account_col).value
            accounts.append((str(code), str(account or "")))

    for r in range(2, 2002):
        ws.cell(row=r, column=HEADER_MAP_HELPER_COL).value = None
        ws.cell(row=r, column=HEADER_MAP_LABEL_COL).value = None

    _put_text(ws.cell(row=2, column=HEADER_MAP_HELPER_COL), "IGNORE")
    for offset, (code, _account) in enumerate(accounts, start=3):
        cell = ws.cell(row=offset, column=HEADER_MAP_HELPER_COL)
        _put_text(cell, code)
        cell.number_format = "@"

    _put_text(ws.cell(row=2, column=HEADER_MAP_LABEL_COL), "IGNORE")
    _put_text(ws.cell(row=3, column=HEADER_MAP_LABEL_COL), "NEW - Add as new account")
    for offset, (code, account) in enumerate(accounts, start=4):
        cell = ws.cell(row=offset, column=HEADER_MAP_LABEL_COL)
        _put_text(cell, f"{code} {account}".strip())
        cell.number_format = "@"

    label_letter = get_column_letter(HEADER_MAP_LABEL_COL)
    last = 3 + len(accounts)
    _defined_name(wb, HEADER_MAP_CODES, f"'{HISTORY}'!${label_letter}$2:${label_letter}${last}")

def _log_sheet(wb: Workbook, name: str, title: str, columns: tuple, widths: dict) -> None:
    ws = wb.create_sheet(name)
    ws.sheet_properties.tabColor = TAB_NEUTRAL
    ws.sheet_view.showGridLines = False
    ws["A1"] = title
    ws["A1"].font = Font(name="Segoe UI", size=14, bold=True, color=INK)
    _header_row(ws, 3, columns, width=widths)
    ws.freeze_panes = "A4"
    _add_table(ws, "tbl" + name, f"A3:{get_column_letter(len(columns))}4", style="TableStyleLight1")


def _guide_sheet(wb: Workbook) -> None:
    ws = wb.create_sheet(GUIDE)
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["B"].width = 110
    ws["B2"] = "How this workbook runs"
    ws["B2"].font = TITLE_FONT
    sections = [
        ("Start here with old workpapers",
         "1. Press 0 Eat old workpapers on Home and choose your old GST workpapers.\n"
         "2. Check the detected layouts and map any unknown headings once on the History sheet.\n"
         "3. Press Finish; the source workpapers are opened read-only and never changed."),
        ("1. Fill Setup", "Client, period, GST number, and the LLM API key. Nothing else needs maintaining."),
        ("2. Import the bank file", "Import bank file reads the CSV exactly as the bank exported it. Dates and amounts are "
                                    "normalised, duplicates are refused, and the raw memo is kept for audit. "
                                    "Import then codes with the rules and rebuilds the workpaper automatically."),
        ("3. Auto-code", "Supplier memory codes a payee the same way it was coded last time. Chart keywords code the "
                         "obvious ones. Anything the rules cannot prove stays uncoded."),
        ("4. LLM code", "Only the leftovers are sent, in batches, to the endpoint in Setup. The model may only return a "
                        "code that exists in the chart. Low confidence becomes Review, not Coded."),
        ("5. Build workpaper", "Writes the account summary, the needs-attention list (largest exposure first) and refreshes "
                              "GST101 from the Coding sheet - no stored figures, no fixed sum ranges. "
                              "The checks sheet says whether the return can be filed."),
        ("Audit", "Every import, rule run and LLM request is appended to Audit and LLMLog with a timestamp, the model, "
                  "the tokens and a hash of the response, so the evidence chain survives a reviewer."),
        ("Rules of the road", "Sign convention: money in is positive, money out is negative. GST follows the account. "
                             "Box 9 and Box 13 are the only typed figures on the return."),
        ("Security", "The key lives on Setup and only on Setup. Clear it before the workbook leaves your machine; "
                     "the Clear API key button does that in one click."),
    ]
    sections.append(("About this workbook", "EXCEL4GST by Mengma AI Labs, Auckland. Open source under the "
                                  "Apache License 2.0. The Mengma AI Labs name and logo are trademarks - "
                                  "see NOTICE in the repository; do not remove them or present a modified "
                                  "copy as ours."))
    sections.append(("Learning", "Reviewed, hand-typed and accepted LLM codes are written to the memory file "
                                  "named on Setup (GST_Memory.csv beside the workbook by default). The next "
                                  "workpaper loads that file before anything else, so a supplier coded once is "
                                  "coded again without the LLM. A payee with two different codes from different "
                                  "jobs comes back as Review with both codes named; a correction inside the "
                                  "same job replaces that job's entry."))

    row = 4
    for title, body in sections:
        cell = ws.cell(row=row, column=2, value=title)
        cell.font = Font(name="Segoe UI", size=11, bold=True, color=ACCENT)
        row += 1
        text = ws.cell(row=row, column=2, value=body)
        text.font = BODY_FONT
        text.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[row].height = 32 + 14 * body.count("\n")
        row += 2


# Publisher credit. The logo ships beside the package; a missing file only
# drops the picture, never the credit line.
BRAND_NAME = "Mengma AI Labs"
BRAND_URL = "https://www.mengmaailabs.com"
BRAND_LOGO = Path(__file__).resolve().parent / "assets" / "mengma_logo.png"


def _brand(ws, logo_anchor: str, credit_row: int) -> None:
    if BRAND_LOGO.exists():
        img = XLImage(str(BRAND_LOGO))
        scale = 64 / img.height
        img.height, img.width = 64, int(img.width * scale)
        ws.add_image(img, logo_anchor)
    cell = ws.cell(row=credit_row, column=2,
                   value=f"EXCEL4GST - open source (Apache-2.0) - built by {BRAND_NAME}")
    cell.font = NOTE_FONT
    link = ws.cell(row=credit_row + 1, column=2, value=BRAND_URL)
    link.hyperlink = BRAND_URL
    link.font = Font(name="Segoe UI", size=9, color=ACCENT, underline="single")


def build_workbook(
    path,
    *,
    client: Optional[dict] = None,
    period: Optional[tuple] = None,
    coa: Optional[Iterable[tuple]] = None,
) -> Path:
    """Write the workbook shell to ``path`` and return it.

    ``client``: {"name": str, "gst_number": str}
    ``period``: (start, end) as date or ISO string
    ``coa``: rows of (code, account, type, gst_treatment, keywords)
    """
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    wb.remove(wb.active)
    wb.calculation.fullCalcOnLoad = True

    _home_sheet(wb)
    _setup_sheet(wb)
    _coa_sheet(wb)
    _bank_sheet(wb)
    _coding_sheet(wb)
    _return_sheet(wb)
    _workpaper_sheet(wb)
    _checks_sheet(wb)
    _memory_sheet(wb)
    _history_sheet(wb)
    _log_sheet(wb, LLMLOG, "LLM request log", (
        "Request", "Timestamp", "Model", "Rows", "Prompt tokens", "Completion tokens",
        "Latency ms", "HTTP", "Response hash", "Note",
    ), {"Request": 14, "Timestamp": 20, "Model": 18, "Rows": 8, "Prompt tokens": 13,
        "Completion tokens": 15, "Latency ms": 12, "HTTP": 8, "Response hash": 20, "Note": 46})
    _log_sheet(wb, AUDIT, "Audit trail", (
        "Timestamp", "User", "Action", "Detail", "Payload hash",
    ), {"Timestamp": 20, "User": 22, "Action": 24, "Detail": 80, "Payload hash": 20})
    _guide_sheet(wb)

    # Workbook cannot have a sheet named "History" clash; keep the order.
    wb.active = 0

    _apply_setup_values(wb, client=client, period=period, coa=coa)
    wb.save(path)
    return path


_ILLEGAL_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def _put_text(cell, value) -> None:
    """Write user text as text - never as a formula.

    A client called "=HYPERLINK(...)" or a GST number starting with "=" would
    otherwise be stored as a formula (openpyxl decides by the leading "="), and
    Excel would evaluate it when the accountant opens the workpaper.
    """
    text = _ILLEGAL_XML.sub("", str(value))
    cell.value = text
    if cell.data_type == "f":
        cell.data_type = "s"


def _named_cell(wb: Workbook, name: str):
    """Resolve a workbook name to its cell, so values never drift from labels."""
    sheet_part, cell_part = wb.defined_names[name].attr_text.split("!")
    return wb[sheet_part.strip("'")][cell_part.replace("$", "")]


def _set_named(wb: Workbook, name: str, value, fmt: Optional[str] = None) -> None:
    cell = _named_cell(wb, name)
    if isinstance(value, str):
        _put_text(cell, value)
    else:
        cell.value = value
    if fmt:
        cell.number_format = fmt


def _apply_setup_values(wb: Workbook, *, client, period, coa) -> None:
    if client:
        _set_named(wb, "Cfg_ClientName", client.get("name") or "")
        _set_named(wb, "Cfg_GSTNumber", client.get("gst_number") or "")
    if period:
        start, end = period
        _set_named(wb, "Cfg_PeriodStart", _as_date(start), DATE_FMT)
        _set_named(wb, "Cfg_PeriodEnd", _as_date(end), DATE_FMT)

    if coa:
        sheet = wb[COA]
        rows = list(coa)
        header_row = 3
        # Clear the seeded chart before writing the client's own chart. Clear to
        # the end of the existing table, not to a fixed 200: a shorter old chart
        # would otherwise leave stale accounts inside the new table range.
        table = sheet.tables[T_COA]
        old_last = int(table.ref.rsplit(":", 1)[1][1:])
        clear_to = max(old_last, header_row + 200, header_row + len(rows))
        for row in sheet.iter_rows(min_row=header_row + 1, max_row=clear_to, max_col=len(COA_COLS)):
            for cell in row:
                cell.value = None
        for offset, row_values in enumerate(rows):
            r = header_row + 1 + offset
            values = list(row_values)
            for c, value in enumerate(values, start=1):
                cell = sheet.cell(row=r, column=c)
                if isinstance(value, str):
                    _put_text(cell, value)
                else:
                    cell.value = value
                cell.font = BODY_FONT
                if c == 1:
                    cell.number_format = "@"
            # An explicit Judgement (including a deliberate blank) wins; only
            # derive it when the caller left the column out.
            supplied = values[len(COA_COLS) - 1] if len(values) >= len(COA_COLS) else None
            if supplied is None:
                code = str(values[0]) if values else ""
                cell = sheet.cell(row=r, column=len(COA_COLS))
                _put_text(cell, "Y" if code in COA_JUDGEMENT else "")
                cell.font = BODY_FONT
        last = header_row + max(len(rows), 1)
        sheet.tables[T_COA].ref = f"A{header_row}:H{last}"

    _refresh_header_map_codes(wb)


def workbook_filename(client_name: str = "", start=None, end=None) -> str:
    name = re.sub(r"[^A-Za-z0-9]+", "_", str(client_name or "client")).strip("_") or "client"
    start = _as_date(start)
    end = _as_date(end)
    if start and end:
        return f"GST_Workpaper_{name}_{start:%Y%m%d}_{end:%Y%m%d}.xlsx"
    return f"GST_Workpaper_{name}.xlsx"
