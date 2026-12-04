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

SHEETS = (HOME, SETUP, COA, BANK, CODING, RETURN, WORKPAPER, CHECKS, MEMORY, HISTORY,
          LLMLOG, AUDIT, GUIDE)

# --- Table names and columns (VBA looks columns up by these exact headers) ---
T_COA = "tblCOA"
T_TX = "tblTx"
T_CODING = "tblCoding"
T_MEMORY = "tblMemory"
T_HISTORY = "tblHistory"
T_HEADERMAP = "tblHeaderMap"

COA_COLS = ("Code", "Account", "Type", "GST Treatment", "Keywords", "Active", "Notes")
TX_COLS = ("ID", "Date", "Memo", "Amount", "Balance", "Source", "Fingerprint", "Imported")
CODING_COLS = (
    "Tx ID", "Date", "Memo", "Amount", "Code", "Account", "Type",
    "GST Treatment", "Taxable", "GST", "Net", "Method", "Confidence",
    "Reason", "Status", "Reviewed By", "Reviewed At",
)
MEMORY_COLS = (
    "Key", "Amount", "Code", "Uses", "Trust", "Source", "Last Seen", "Workpaper", "Sample",
)
HISTORY_COLS = ("File", "Sheet", "Row", "Layout", "Payee", "Heading", "Code", "Status", "Reason")
HEADERMAP_COLS = ("Heading", "Rows", "Samples", "Code", "Status", "New Type", "New GST")

# The mapping list's Code dropdown is a hidden list on History: one entry per
# chart account ("310 Accounting fees"), plus the two non-account choices. The
# macros take the leading token, so "310 ..." resolves to code 310.
CODE_IGNORE = "IGNORE"
CODE_NEW = "NEW - Add as new account"
CODE_CHOICES_HEADER_ROW = 4
CODE_CHOICES_COL = "K"

LAYOUTS = ("Vertical", "Horizontal", "Skip")
HISTORY_STATUSES = ("Ready", "Needs mapping", "Ignored", "Split row", "Skipped")
MAPPING_STATUSES = ("Auto (chart)", "Auto (remembered)", "Choose", "Ignored", "New account")

GST_TREATMENTS = ("Standard", "Standard 50%", "Zero", "Exempt", "None")
ACCOUNT_TYPES = ("Income", "Expense", "Asset", "Liability", "Equity")
CODING_STATUSES = ("Uncoded", "Coded", "Review", "Excluded")

MONEY = '#,##0.00;[Red](#,##0.00)'
DATE_FMT = "dd mmm yyyy"

# --- Palette / styles ---
INK = "1F2937"
SLATE = "475569"
MUTED = "64748B"
ACCENT = "0F766E"
PAPER = "F8FAFC"
LINE = "E2E8F0"

TITLE_FONT = Font(name="Calibri", size=22, bold=True, color=INK)
SUB_FONT = Font(name="Calibri", size=11, color=MUTED)
LABEL_FONT = Font(name="Calibri", size=10, bold=True, color=SLATE)
HEAD_FONT = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
BODY_FONT = Font(name="Calibri", size=10, color=INK)
BOLD_FONT = Font(name="Calibri", size=10, bold=True, color=INK)
NOTE_FONT = Font(name="Calibri", size=9, italic=True, color=MUTED)

HEAD_FILL = PatternFill("solid", fgColor=INK)
LABEL_FILL = PatternFill("solid", fgColor="F1F5F9")
ACCENT_FILL = PatternFill("solid", fgColor="ECFDF5")
PAPER_FILL = PatternFill("solid", fgColor=PAPER)
TOTAL_FILL = PatternFill("solid", fgColor="F1F5F9")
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


def _add_table(ws, name: str, ref: str, style: str = "TableStyleMedium2") -> Table:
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
    ("370", "Insurance", "Expense", "Exempt", "insurance;premium;policy"),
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


def _setup_sheet(wb: Workbook) -> None:
    ws = wb.create_sheet(SETUP)
    ws.sheet_properties.tabColor = SLATE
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
        cell.font = Font(name="Calibri", size=11, bold=True, color=ACCENT)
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
    row = field(row, "API endpoint", "https://api.openai.com/v1/chat/completions",
                "Cfg_LLMEndpoint", None,
                "Any OpenAI-compatible chat completions endpoint.")
    row = field(row, "Model", "gpt-4o-mini", "Cfg_LLMModel", None,
                "A small, fast model is enough: it only picks account codes.")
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
                "The heading-to-code decisions made on the History sheet. Same folder rule as the "
                "memory file, so every job for this client asks each heading only once.")
    learn_auto_row = row
    row = field(row, "Learn automatically", "Y", "Cfg_LearnAuto", None,
                "Y adds reviewed, hand-typed and accepted LLM codes to the memory file on every build. "
                "Set N to keep this workbook from teaching the file.")

    order_dv = DataValidation(type="list", formula1='"DMY,MDY,Auto"', allow_blank=False)
    ws.add_data_validation(order_dv)
    order_dv.add("C12")

    learn_dv = DataValidation(type="list", formula1='"Y,N"', allow_blank=False)
    ws.add_data_validation(learn_dv)
    learn_dv.add(f"C{learn_auto_row}")

    row += 1
    ws.cell(row=row, column=2, value="Notes").font = Font(name="Calibri", size=11, bold=True, color=ACCENT)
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
    ws["B3"].font = Font(name="Calibri", size=13, color=SLATE)
    ws["B4"] = '=IF(Cfg_PeriodStart="","Set the period in Setup","Period "&TEXT(Cfg_PeriodStart,"dd mmm yyyy")&" to "&TEXT(Cfg_PeriodEnd,"dd mmm yyyy")&"  |  GST "&Cfg_GSTNumber)'
    ws["B4"].font = SUB_FONT

    cards = (
        ("KPI_Imported", "Imported", '=COUNTIF(tblTx[ID],"<>")'),
        ("KPI_Coded", "Coded", '=COUNTIFS(tblCoding[Status],"Coded",tblCoding[Tx ID],"<>")'),
        ("KPI_Review", "Needs review", '=COUNTIFS(tblCoding[Status],"Review",tblCoding[Tx ID],"<>")'),
        ("KPI_Uncoded", "Uncoded", '=COUNTIFS(tblCoding[Status],"Uncoded",tblCoding[Tx ID],"<>")'),
        ("KPI_Box15", "Box 15 - GST to pay", "=Box15"),
        ("KPI_ChecksFailed", "Checks failing", '=COUNTIF(tblChecks[Result],"FAIL")'),
        ("KPI_UncodedValue", "Uncoded value", '=SUMIFS(tblCoding[Amount],tblCoding[Code],"",tblCoding[Tx ID],"<>")'),
    )
    col = 2
    for name, label, formula in cards:
        head = ws.cell(row=6, column=col, value=label)
        head.font = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
        head.fill = PatternFill("solid", fgColor=SLATE)
        head.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        value = ws.cell(row=7, column=col, value=formula)
        value.font = Font(name="Calibri", size=18, bold=True, color=INK)
        value.fill = PAPER_FILL
        value.alignment = Alignment(horizontal="center", vertical="center")
        value.border = BOX
        if name in ("KPI_Box15", "KPI_UncodedValue"):
            value.number_format = MONEY
        _defined_name(wb, name, f"'{HOME}'!${get_column_letter(col)}$7")
        col += 1
    ws.row_dimensions[6].height = 30
    ws.row_dimensions[7].height = 34

    ws["B10"] = "Run"
    ws["B10"].font = Font(name="Calibri", size=11, bold=True, color=ACCENT)
    ws["B11"] = ("Buttons are added by the workbook macros the first time the file opens. "
                 "Each button is one step; Run all does 1-4 in order.")
    ws["B11"].font = NOTE_FONT
    ws.merge_cells("B11:H11")

    ws["B32"] = "The only setting to maintain is the LLM API key"
    ws["B32"].font = Font(name="Calibri", size=12, bold=True, color=ACCENT)
    lines = (
        "Setup holds the client, the period and the key. The key is the one thing you look after;",
        "the macros, the GST boxes and the workpaper look after themselves.",
        "",
        "0. Eat old workpapers - reads last year's workpapers once and turns their coding into",
        "   memory. A heading the chart does not know is asked once, on the History sheet.",
        "1. Import bank file - reads the CSV, refuses duplicates, then codes with the rules and",
        "   rebuilds the workpaper in the same click. No second button to remember.",
        "2. Auto-code - this workbook's payee memory, then codes learned from earlier workpapers, then",
        "   chart keywords. A learned code is marked Method = Learned, so the evidence stays visible.",
        "3. LLM code - the model codes only rows the rules could not prove and the memory has not seen.",
        "4. Build workpaper - rewrites the summary, the needs-attention list and the checks.",
        "",
        "Cells with a green fill are inputs. Everything else is calculated or written by the macros.",
    )
    for offset, line in enumerate(lines, start=33):
        cell = ws.cell(row=offset, column=2, value=line)
        cell.font = BODY_FONT if line[:1].isdigit() else NOTE_FONT
    ws.sheet_view.zoomScale = 110


def _coa_sheet(wb: Workbook) -> int:
    ws = wb.create_sheet(COA)
    ws.sheet_properties.tabColor = SLATE
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Chart of accounts"
    ws["A1"].font = TITLE_FONT

    header_row = 3
    _header_row(ws, header_row, COA_COLS, width={
        "Code": 10, "Account": 34, "Type": 12, "GST Treatment": 16,
        "Keywords": 58, "Active": 8, "Notes": 30,
    })
    for offset, (code, account, kind, treatment, keywords) in enumerate(DEFAULT_COA):
        r = header_row + 1 + offset
        values = (code, account, kind, treatment, keywords, "Y", "")
        for c, value in enumerate(values, start=1):
            cell = ws.cell(row=r, column=c, value=value)
            cell.font = BODY_FONT
            cell.alignment = Alignment(vertical="center")
            if c == 1:
                cell.number_format = "@"
            if c == 5:
                cell.alignment = Alignment(vertical="center", wrap_text=False)
    last = header_row + len(DEFAULT_COA)
    _add_table(ws, T_COA, f"A{header_row}:G{last}", style="TableStyleMedium7")
    ws.freeze_panes = f"A{header_row + 1}"

    type_dv = DataValidation(type="list", formula1='"' + ",".join(ACCOUNT_TYPES) + '"', allow_blank=True)
    treatment_dv = DataValidation(type="list", formula1='"' + ",".join(GST_TREATMENTS) + '"', allow_blank=True)
    ws.add_data_validation(type_dv)
    ws.add_data_validation(treatment_dv)
    type_dv.add(f"C{header_row + 1}:C{header_row + 500}")
    treatment_dv.add(f"D{header_row + 1}:D{header_row + 500}")

    ws["A2"] = ("Type drives the GST101 boxes. GST Treatment drives GST: Standard is 15/115, "
                "Standard 50% claims half (entertainment), Zero keeps the sale in Box 5/6 with no GST, "
                "Exempt and None pay no GST and stay out of Box 5.")
    ws["A2"].font = NOTE_FONT
    ws.merge_cells("A2:G2")
    _defined_name(wb, "COA_FirstDataRow", f"'{COA}'!$A${header_row + 1}")
    return last


def _bank_sheet(wb: Workbook) -> str:
    ws = wb.create_sheet(BANK)
    ws.sheet_properties.tabColor = "94A3B8"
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
    _add_table(ws, T_TX, f"A{header_row}:H{header_row + 1}", style="TableStyleMedium2")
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
    _add_table(ws, T_CODING, f"A{header_row}:Q{header_row + 1}", style="TableStyleMedium2")
    ws.freeze_panes = f"E{header_row + 1}"
    ws.column_dimensions["D"].width = 14


def _return_sheet(wb: Workbook) -> None:
    ws = wb.create_sheet(RETURN)
    ws.sheet_properties.tabColor = "B91C1C"
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 52
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 72

    ws["A1"] = "GST101"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = "=Cfg_ClientName"
    ws["A2"].font = Font(name="Calibri", size=12, color=SLATE)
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
        (10, "GST collected", "=Box8+Box9", "Box 8 plus Box 9."),
        (11, "Total purchases and expenses", "=-SUMIFS(tblCoding[Amount],tblCoding[Type],\"Expense\",tblCoding[Taxable],\"Yes\")-SUMIFS(tblCoding[Amount],tblCoding[Type],\"Asset\",tblCoding[Taxable],\"Yes\")",
         "Taxable purchases and expenses including GST (Box 13 reconciles to this)."),
        (12, "GST on purchases", "=-SUMIFS(tblCoding[GST],tblCoding[Type],\"Expense\")-SUMIFS(tblCoding[GST],tblCoding[Type],\"Asset\")",
         "Input GST on coded purchases, expenses and taxable assets."),
        (13, "Credit adjustments", 0, "Manual: credit notes received, adjustments."),
        (14, "Total GST credit", "=Box12+Box13", "Box 12 plus Box 13."),
        (15, "GST to pay (or refund)", "=Box10-Box14", "Positive pays IRD; negative is a refund."),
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
            ws.cell(row=r, column=3).font = Font(name="Calibri", size=12, bold=True, color=ACCENT)
        _defined_name(wb, f"Box{box}", f"'{RETURN}'!$C${r}")

    note_row = header_row + len(rows) + 2
    ws.cell(row=note_row, column=1, value="Supporting figures").font = Font(name="Calibri", size=11, bold=True, color=ACCENT)
    support = (
        ("Income total", "=SUMIFS(tblCoding[Amount],tblCoding[Type],\"Income\")"),
        ("Expense total", "=SUMIFS(tblCoding[Amount],tblCoding[Type],\"Expense\")"),
        ("Transactions in period", '=COUNTIFS(tblCoding[Tx ID],"<>")'),
        ("Uncoded rows", '=COUNTIFS(tblCoding[Tx ID],"<>",tblCoding[Status],"Uncoded")'),
        ("Net GST position", "=Box15"),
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
    ws.sheet_properties.tabColor = "0369A1"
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
    ws["B3"].font = Font(name="Calibri", size=12, color=SLATE)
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
    ws.sheet_properties.tabColor = "CA8A04"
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
         '=IF(COUNTIFS(tblCoding[Tx ID],"<>",tblCoding[Status],"Uncoded")=0,"PASS","FAIL")',
         "Blocking", "No transaction is missing from the return."),
        ("No duplicate bank rows",
         '=IF(SUMPRODUCT((tblTx[Fingerprint]<>"")*(COUNTIF(tblTx[Fingerprint],tblTx[Fingerprint])>1))=0,"PASS","FAIL")',
         "Blocking", "The same line was not imported twice with a different ID."),
        ("Bank total agrees with the coding total",
         '=IF(ABS(SUM(tblTx[Amount])-SUM(tblCoding[Amount]))<0.005,"PASS","FAIL")',
         "Blocking", "Every banked dollar reached the workpaper once."),
        ("Every code exists in the chart",
         '=IF(COUNTIFS(tblCoding[Tx ID],"<>",tblCoding[Code],"<>",tblCoding[Account],"")=0,"PASS","FAIL")',
         "Blocking", "No code that VLOOKUP cannot resolve."),
        ("Every coded row has a GST treatment",
         '=IF(COUNTIFS(tblCoding[Tx ID],"<>",tblCoding[Code],"<>",tblCoding[GST Treatment],"")=0,"PASS","FAIL")',
         "Blocking", "GST is known for every coded row."),
        ("Box 15 = Box 10 - Box 14",
         '=IF(ABS(Box15-(Box10-Box14))<0.005,"PASS","FAIL")',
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
         "Warning", "The LLM step can run if you ask it to."),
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
    _add_table(ws, "tblChecks", f"A{header_row}:D{last}", style="TableStyleMedium2")
    ws.freeze_panes = f"A{header_row + 1}"
    return f"A{header_row}:D{last}"


def _memory_sheet(wb: Workbook) -> None:
    ws = wb.create_sheet(MEMORY)
    ws.sheet_properties.tabColor = "7C3AED"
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
    _add_table(ws, T_MEMORY, f"A{header_row}:I{header_row + 1}", style="TableStyleLight9")
    ws.freeze_panes = f"A{header_row + 1}"


def _history_sheet(wb: Workbook, coa) -> None:
    """The asking surface: one row per unknown heading, one row per source row.

    The Code dropdown is a hidden list in column K rather than a reference to
    ``tblCOA[Code]``: the accountant must also be able to say IGNORE or NEW, and
    a list of codes alone cannot carry that. The macros rewrite the list from
    the chart at scan time, so an account added by hand is offered next time.
    """
    ws = wb.create_sheet(HISTORY)
    ws.sheet_properties.tabColor = "7C3AED"
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Old workpapers"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = ("Point Eat old workpapers at a folder of old files once. A heading the chart does not "
                "know is asked here, one line per heading: pick a code, add it as a new account, or "
                "ignore the column. The answer is saved beside the workbook and never asked again.")
    ws["A2"].font = NOTE_FONT
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="center")
    ws.merge_cells("A2:I2")
    ws.row_dimensions[2].height = 40

    widths = {"A": 32, "B": 12, "C": 34, "D": 20, "E": 34, "F": 20, "G": 18, "H": 16, "I": 40}
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    # Buttons are drawn here by the macros (row 4 and row 6, column B).
    for r in (4, 6):
        ws.row_dimensions[r].height = 26
    ws.row_dimensions[5].height = 6

    ws["A8"] = "Mapping list - answer once per heading"
    ws["A8"].font = Font(name="Calibri", size=11, bold=True, color=ACCENT)

    header_row = 9
    _header_row(ws, header_row, HEADERMAP_COLS, width={
        "Heading": 32, "Rows": 12, "Samples": 34, "Code": 20,
        "Status": 18, "New Type": 20, "New GST": 18,
    })
    for c in range(1, len(HEADERMAP_COLS) + 1):
        ws.cell(row=header_row + 1, column=c).fill = PAPER_FILL
    ws.cell(row=header_row + 1, column=4).fill = ACCENT_FILL  # green: the only input
    _add_table(ws, T_HEADERMAP, f"A{header_row}:G{header_row + 1}", style="TableStyleMedium2")

    ws["A12"] = "Rows read from the old workpapers"
    ws["A12"].font = Font(name="Calibri", size=11, bold=True, color=ACCENT)

    history_row = 13
    _header_row(ws, history_row, HISTORY_COLS, width={
        "File": 32, "Sheet": 12, "Row": 34, "Layout": 20, "Payee": 34,
        "Heading": 20, "Code": 18, "Status": 16, "Reason": 40,
    })
    for c in range(1, len(HISTORY_COLS) + 1):
        ws.cell(row=history_row + 1, column=c).fill = PAPER_FILL
    _add_table(ws, T_HISTORY, f"A{history_row}:I{history_row + 1}", style="TableStyleLight9")
    ws.freeze_panes = f"A{header_row + 1}"

    # Hidden helper list for the Code dropdown.
    ws.cell(row=CODE_CHOICES_HEADER_ROW, column=11, value="Code choices").font = NOTE_FONT
    _write_code_choices(ws, coa or DEFAULT_COA)
    ws.column_dimensions["K"].hidden = True
    ws.column_dimensions["L"].hidden = True

    code_dv = DataValidation(type="list", formula1="=$K$5:$K$400", allow_blank=True)
    status_map_dv = DataValidation(type="list", formula1='"' + ",".join(MAPPING_STATUSES) + '"',
                                   allow_blank=True)
    new_type_dv = DataValidation(type="list", formula1='"' + ",".join(ACCOUNT_TYPES) + '"',
                                 allow_blank=True)
    new_gst_dv = DataValidation(type="list", formula1='"' + ",".join(GST_TREATMENTS) + '"',
                                allow_blank=True)
    for dv in (code_dv, status_map_dv, new_type_dv, new_gst_dv):
        ws.add_data_validation(dv)
    code_dv.add(f"D{header_row + 1}:D{header_row + 400}")
    status_map_dv.add(f"E{header_row + 1}:E{header_row + 400}")
    new_type_dv.add(f"F{header_row + 1}:F{header_row + 400}")
    new_gst_dv.add(f"G{header_row + 1}:G{header_row + 400}")

    layout_dv = DataValidation(type="list", formula1='"' + ",".join(LAYOUTS) + '"', allow_blank=True)
    history_status_dv = DataValidation(type="list", formula1='"' + ",".join(HISTORY_STATUSES) + '"',
                                       allow_blank=True)
    ws.add_data_validation(layout_dv)
    ws.add_data_validation(history_status_dv)
    layout_dv.add(f"D{history_row + 1}:D{history_row + 2000}")
    history_status_dv.add(f"H{history_row + 1}:H{history_row + 2000}")


def _write_code_choices(ws, coa) -> None:
    """Rewrite the hidden mapping-list dropdown from a chart."""
    first = CODE_CHOICES_HEADER_ROW + 1
    for row in range(first, first + 400):
        ws.cell(row=row, column=11).value = None
    choices = [f"{code} {account}" for code, account, *_rest in coa]
    choices += [CODE_IGNORE, CODE_NEW]
    for offset, choice in enumerate(choices, start=first):
        ws.cell(row=offset, column=11, value=choice).font = NOTE_FONT


def _log_sheet(wb: Workbook, name: str, title: str, columns: tuple, widths: dict) -> None:
    ws = wb.create_sheet(name)
    ws.sheet_properties.tabColor = "94A3B8"
    ws.sheet_view.showGridLines = False
    ws["A1"] = title
    ws["A1"].font = Font(name="Calibri", size=14, bold=True, color=INK)
    _header_row(ws, 3, columns, width=widths)
    ws.freeze_panes = "A4"
    _add_table(ws, "tbl" + name, f"A3:{get_column_letter(len(columns))}4", style="TableStyleLight9")


def _guide_sheet(wb: Workbook) -> None:
    ws = wb.create_sheet(GUIDE)
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["B"].width = 110
    ws["B2"] = "How this workbook runs"
    ws["B2"].font = TITLE_FONT
    sections = [
        ("Start here with old workpapers", "If this client has GST workpapers from earlier years, press 0 above step 1 and "
                                           "point it at the folder. Any layout, accounts across the top or a code column. "
                                           "A heading the chart does not know is asked once on History; the answer is "
                                           "remembered beside the workbook. The old files are read-only and never change."),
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
    sections.append(("Learning", "Reviewed, hand-typed and accepted LLM codes are written to the memory file "
                                  "named on Setup (GST_Memory.csv beside the workbook by default). The next "
                                  "workpaper loads that file before anything else, so a supplier coded once is "
                                  "coded again without the LLM. A payee with two different codes from different "
                                  "jobs comes back as Review with both codes named; a correction inside the "
                                  "same job replaces that job's entry."))

    row = 4
    for title, body in sections:
        cell = ws.cell(row=row, column=2, value=title)
        cell.font = Font(name="Calibri", size=11, bold=True, color=ACCENT)
        row += 1
        text = ws.cell(row=row, column=2, value=body)
        text.font = BODY_FONT
        text.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[row].height = 32
        row += 2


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

    # The chart is read twice (History's dropdown, then tblCOA); a one-shot
    # iterable would be empty the second time.
    if coa is not None:
        coa = list(coa)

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
    _history_sheet(wb, coa)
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
        for row in sheet.iter_rows(min_row=header_row + 1, max_row=clear_to, max_col=7):
            for cell in row:
                cell.value = None
        for offset, row_values in enumerate(rows):
            r = header_row + 1 + offset
            for c, value in enumerate(row_values, start=1):
                cell = sheet.cell(row=r, column=c)
                if isinstance(value, str):
                    _put_text(cell, value)
                else:
                    cell.value = value
                cell.font = BODY_FONT
                if c == 1:
                    cell.number_format = "@"
        last = header_row + max(len(rows), 1)
        sheet.tables[T_COA].ref = f"A{header_row}:G{last}"
        _write_code_choices(wb[HISTORY], rows)


def workbook_filename(client_name: str = "", start=None, end=None) -> str:
    name = re.sub(r"[^A-Za-z0-9]+", "_", str(client_name or "client")).strip("_") or "client"
    start = _as_date(start)
    end = _as_date(end)
    if start and end:
        return f"GST_Workpaper_{name}_{start:%Y%m%d}_{end:%Y%m%d}.xlsx"
    return f"GST_Workpaper_{name}.xlsx"
