"""Synthetic historical workpapers, built with openpyxl at test time.

Nothing here is client data: the payees are the public names from the
acceptance table plus invented vendors. The files are written to a temporary
folder by the tests, never committed.

Two shapes are made:

* horizontal - accounts are columns and the amount sits under the heading it
  was coded to; the fixture carries the acceptance payees, one total row, one
  split row, one narrow (``#####``) column, one text amount and one heading
  that is not in the chart;
* vertical - one transaction per row with a Code column, including an empty
  code and the out-of-chart code ``999``.
"""

import datetime as dt

from openpyxl import Workbook
from openpyxl.styles import Font

HORIZONTAL_TITLE = "Synthetic Demo Client - GST workpaper FY2024 (fixture)"
HORIZONTAL_HEADER_ROW = 3
HORIZONTAL_HEADINGS = (
    "Bodycorp",
    "Donation",
    "Drawing",
    "Entertainment",
    "Accounting fee",
    "Bank Fees",
    "Suspense",
)
HORIZONTAL_HEADER = ("Date", "Paid to") + HORIZONTAL_HEADINGS + ("Total",)

# (payee as written in the old workpaper, heading it was coded under, amount)
HORIZONTAL_ACCEPTANCE = (
    ("Body Corp Admin", "Bodycorp", 612.50),
    ("cancer society", "Donation", 50.00),
    ("blind foundation", "Donation", 30.00),
    ("fred hollows", "Donation", 25.00),
    ("ANZ CASHBACK VISA", "Drawing", 400.00),
    ("CHEQUE WITHDRAWAL", "Drawing", 1000.00),          # shows ##### in the narrow column
    ("FONG MEI CAFE", "Entertainment", 86.40),
    ("STAR VIETNAM FOOD", "Entertainment", 54.00),
    ("WYNN RESTAURANT", "Entertainment", 212.00),
    ("WYNN RESTAURANT", "Drawing", 95.00),               # the conflict: two codes
    ("S.M. CHAN & partners", "Accounting fee", 1150.00),
    ("TRANSACTION FEE", "Bank Fees", 3.50),
)
HORIZONTAL_SPLIT = ("SPLIT VENDOR", (("Entertainment", 40.00), ("Donation", 10.00)))
HORIZONTAL_TEXT = ("TEXT AMOUNT", "Donation", "n/a")
HORIZONTAL_UNKNOWN = ("UNKNOWN VENDOR", "Suspense", 42.00)
HORIZONTAL_TOTAL_PAYEE = "Total"
NARROW_HEADING = "Drawing"
NARROW_WIDTH = 3

VERTICAL_HEADER = ("Date", "Description", "Amount", "Code")
# (date, description, amount, code)
VERTICAL_ROWS = (
    ("2023-04-03", "SPARK NZ BROADBAND", -95.00, "450"),
    ("2023-04-10", "Z ENERGY 1234 AUCKLAND", -88.40, "390"),
    ("2023-04-18", "WAREHOUSE STATIONERY", -42.90, "400"),
    ("2023-05-20", "NO CODE VENDOR", -10.00, ""),
    ("2023-06-01", "MYSTERY TRADER", -77.00, "999"),
)
VERTICAL_UNMAPPED_CODE = "999"
VERTICAL_EMPTY_CODE_PAYEE = "NO CODE VENDOR"


def _blank_row(header):
    return [None] * len(header)


def write_horizontal(path):
    """Write the synthetic horizontal workpaper to ``path``."""
    wb = Workbook()
    ws = wb.active
    ws.title = "GST FY2024"
    ws["A1"] = HORIZONTAL_TITLE
    ws["A1"].font = Font(bold=True)
    ws.append([])                                   # leave row 2 blank
    ws.append(list(HORIZONTAL_HEADER))
    for c in range(1, len(HORIZONTAL_HEADER) + 1):
        ws.cell(row=HORIZONTAL_HEADER_ROW, column=c).font = Font(bold=True)

    day = dt.date(2023, 4, 1)
    data_row = HORIZONTAL_HEADER_ROW + 1
    for i, (payee, heading, amount) in enumerate(HORIZONTAL_ACCEPTANCE):
        row = _blank_row(HORIZONTAL_HEADER)
        row[0] = day + dt.timedelta(days=7 * i)
        row[1] = payee
        row[2 + HORIZONTAL_HEADINGS.index(heading)] = amount
        ws.append(row)

    row = _blank_row(HORIZONTAL_HEADER)
    row[0] = day + dt.timedelta(days=7 * len(HORIZONTAL_ACCEPTANCE))
    row[1] = HORIZONTAL_SPLIT[0]
    for heading, amount in HORIZONTAL_SPLIT[1]:
        row[2 + HORIZONTAL_HEADINGS.index(heading)] = amount
    ws.append(row)                                  # split row: two numbers

    row = _blank_row(HORIZONTAL_HEADER)
    row[0] = day + dt.timedelta(days=7 * (len(HORIZONTAL_ACCEPTANCE) + 1))
    row[1], heading, text = HORIZONTAL_TEXT
    row[2 + HORIZONTAL_HEADINGS.index(heading)] = text
    ws.append(row)                                  # text amount, not a number

    row = _blank_row(HORIZONTAL_HEADER)
    row[0] = day + dt.timedelta(days=7 * (len(HORIZONTAL_ACCEPTANCE) + 2))
    row[1], heading, amount = HORIZONTAL_UNKNOWN
    row[2 + HORIZONTAL_HEADINGS.index(heading)] = amount
    ws.append(row)                                  # heading not in the chart

    total = _blank_row(HORIZONTAL_HEADER)
    total[1] = HORIZONTAL_TOTAL_PAYEE
    total[-1] = sum(amount for _payee, _heading, amount in HORIZONTAL_ACCEPTANCE)
    ws.append(total)                                # total row: skipped

    for c in range(1, len(HORIZONTAL_HEADER) + 1):
        ws.column_dimensions[ws.cell(row=HORIZONTAL_HEADER_ROW, column=c).column_letter].width = 16
    ws.column_dimensions["B"].width = 24
    # Too narrow to show the number: Excel displays #####, the value is intact.
    narrow = 3 + HORIZONTAL_HEADINGS.index(NARROW_HEADING)
    ws.column_dimensions[ws.cell(row=HORIZONTAL_HEADER_ROW, column=narrow).column_letter].width = NARROW_WIDTH
    wb.save(path)
    return data_row


def write_vertical(path):
    """Write the synthetic vertical workpaper to ``path``."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Coding 2023"
    ws.append(list(VERTICAL_HEADER))
    for c in range(1, len(VERTICAL_HEADER) + 1):
        ws.cell(row=1, column=c).font = Font(bold=True)
    for date, memo, amount, code in VERTICAL_ROWS:
        ws.append([dt.date.fromisoformat(date), memo, amount, code])
    ws.column_dimensions["B"].width = 30
    wb.save(path)


def write_fixtures(folder):
    """Write both fixtures into ``folder`` and return their paths."""
    import os

    os.makedirs(str(folder), exist_ok=True)
    horizontal = os.path.join(str(folder), "history_horizontal.xlsx")
    vertical = os.path.join(str(folder), "history_vertical.xlsx")
    write_horizontal(horizontal)
    write_vertical(vertical)
    return horizontal, vertical

# --- Shape replicas for the scan hardening (R8-R10) ---------------------------
# Synthetic copies of the sheet shapes a real trial met; no client data.

V8_CODING = (
    # (date, description, amount, code) - SPARK repeats: three real uses
    ("2021-03-01", "SPARK NZ BROADBAND", -95.00, "Telephone & internet"),
    ("2021-03-02", "Z ENERGY 1234 AUCKLAND", -88.40, "Motor vehicle"),
    ("2021-03-08", "SPARK NZ BROADBAND", -95.00, "Telephone & internet"),
    ("2021-03-09", "BODY CORP ADMIN", -612.50, "Bodycorp"),
    ("2021-03-15", "SPARK NZ BROADBAND", -95.00, "Telephone & internet"),
    ("2021-03-20", "CANCER SOCIETY", -50.00, "Donation"),
)
V8_MONTH = (
    # same payees, other dates: a different month, not a copy
    ("2021-04-01", "SPARK NZ BROADBAND", -95.00, "Telephone & internet"),
    ("2021-04-02", "Z ENERGY 1234 AUCKLAND", -70.10, "Motor vehicle"),
)
V8_PAYEE_CODING = (
    ("2021-05-01", "WAREHOUSE STATIONERY", -42.90, "Office expenses"),
    ("2021-05-02", "MERIDIAN ENERGY", -120.00, "Power"),
)


def _vertical_sheet(ws, rows, title=None):
    if title:
        ws.append([title])
    ws.append(["Date", "Description", "Amount", "Code"])
    for date, memo, amount, code in rows:
        ws.append([dt.date.fromisoformat(date), memo, amount, code])


def write_v8_shapes(path):
    """A V8-style workpaper: bank paste, coding table, its copies, a month tab,
    a payee-coding tab, an account-numbered paste and a title-row sheet."""
    wb = Workbook()
    raw = wb.active
    raw.title = "Raw"
    raw.append(["Client", None, None, None, "Synthetic Client Ltd"])
    raw.append([])
    raw.append(["Date", "Particulars", "PAID", "GST", "Synthetic Client Ltd"])
    for i, (date, memo, amount, _code) in enumerate(V8_CODING):
        raw.append([dt.date.fromisoformat(date), memo, -amount, round(-amount * 3 / 23, 2),
                    1.0 if i == 0 else None])

    _vertical_sheet(wb.create_sheet("Coding&Sorting"), V8_CODING)

    recut = wb.create_sheet("Coding&Sorting (2)")
    headings = sorted({code for _d, _m, _a, code in V8_CODING})
    recut.append(["Date", "Paid to", "PAID"] + headings)
    for date, memo, amount, code in V8_CODING[:4]:
        line = [dt.date.fromisoformat(date), memo, -amount] + [None] * len(headings)
        line[3 + headings.index(code)] = -amount
        recut.append(line)

    sorted_copy = sorted(V8_CODING, key=lambda row: row[1])
    _vertical_sheet(wb.create_sheet("paste-Sorted"), sorted_copy)
    _vertical_sheet(wb.create_sheet("202104"), V8_MONTH)
    _vertical_sheet(wb.create_sheet("Payee coding"), V8_PAYEE_CODING)

    paste = wb.create_sheet("1234-5678")
    paste.append(["Date", "Details", "PAID", None, "Client"])
    for date, memo, amount, _code in V8_CODING:
        paste.append([dt.date.fromisoformat(date), memo, -amount, 1000.0 + amount, None])

    title = wb.create_sheet("GST From IRD")
    title.append(["Name:", "Synthetic Client Ltd"])
    title.append(["Period", 1.0, 2.0, 3.0])
    title.append(["GST", 10.0, 20.0, 30.0])
    wb.save(path)


def write_split_heavy(path):
    """A real horizontal workpaper where most rows are split across accounts."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Coding"
    ws.append(["Date", "Paid to", "Motor vehicle", "Drawing", "Total"])
    day = dt.date(2021, 3, 1)
    for i in range(6):
        ws.append([day + dt.timedelta(days=i), f"MIXED VENDOR {i}", 30.0, 20.0, 50.0])
    for i in range(4):
        ws.append([day + dt.timedelta(days=10 + i), f"FUEL STOP {i}", 60.0, None, 60.0])
    wb.save(path)


def write_undated_copies(path, partial=False):
    """Two coding tabs without a Date column; the second repeats the first."""
    wb = Workbook()
    first = wb.active
    first.title = "Coding"
    first.append(["Description", "Code"])
    for memo, code in (("SPARK NZ", "Telephone & internet"), ("SPARK NZ", "Telephone & internet"),
                       ("BODY CORP ADMIN", "Bodycorp")):
        first.append([memo, code])
    second = wb.create_sheet("Coding copy")
    second.append(["Description", "Code"])
    second.append(["SPARK NZ", "Telephone & internet"])
    second.append(["BODY CORP ADMIN", "Bodycorp"])
    if partial:
        second.append(["NEW VENDOR LTD", "Bodycorp"])
    wb.save(path)
