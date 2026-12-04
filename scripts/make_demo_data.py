"""Generate the synthetic demo data for the video and the Windows run sheet.

Nothing here is client data: every payee is a public organisation or an invented name, and
the files are written to dist/demo/ (git-ignored), never committed.

    python scripts/make_demo_data.py            -> dist/demo/

Writes:
  sample-bank-2025q2.csv                  a BNZ-style export (Date, Description, Amount, Balance)
  old-workpapers/GST_FY2024_horizontal.xlsx  accounts as columns, amounts under the coded column
  old-workpapers/GST_FY2023_vertical.xlsx    one row per transaction with a Code column
  README.txt                              what each file is meant to show on camera
"""

import csv
import datetime as dt
import os

from openpyxl import Workbook
from openpyxl.styles import Font

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "dist", "demo")
OPENING_BALANCE = 8450.00

# (payee as written in the old workpaper, heading it was coded under, amount)
HORIZONTAL_ROWS = [
    ("Body Corp Admin", "Bodycorp", 612.50),
    ("cancer society", "Donation", 50.00),
    ("blind foundation", "Donation", 30.00),
    ("fred hollows", "Donation", 25.00),
    ("ANZ CASHBACK VISA", "Drawing", 400.00),
    ("CHEQUE WITHDRAWAL", "Drawing", 1000.00),
    ("FONG MEI CAFE", "Entertainment", 86.40),
    ("STAR VIETNAM FOOD", "Entertainment", 54.00),
    ("WYNN RESTAURANT", "Entertainment", 212.00),
    ("WYNN RESTAURANT", "Entertainment", 168.50),
    ("WYNN RESTAURANT", "Drawing", 95.00),          # the conflict: offered both on camera
    ("SMITH & PARTNERS", "Accounting fee", 1150.00),
    ("TRANSACTION FEE", "Bank Fees", 3.50),
    ("TRANSACTION FEE", "Bank Fees", 2.50),
    ("AMI INSURANCE", "Insurance", 145.20),
    ("AIA LIFE", "Drawing", 88.00),                 # private life cover: the owner's cost
]
HEADINGS = ["Accounting fee", "Bank Fees", "Bodycorp", "Donation", "Drawing",
            "Entertainment", "Insurance"]

VERTICAL_ROWS = [  # (date, description, amount, code)
    ("2023-04-03", "SPARK NZ BROADBAND", -95.00, "450"),
    ("2023-04-10", "Z ENERGY 1234 AUCKLAND", -88.40, "390"),
    ("2023-04-18", "WAREHOUSE STATIONERY", -42.90, "400"),
    ("2023-05-02", "AUCKLAND COUNCIL RATES", -640.00, "410"),
    ("2023-05-15", "MICROSOFT 365", -32.00, "340"),
    ("2023-05-20", "", -10.00, ""),                 # skipped: no payee, no code
    ("2023-06-01", "MYSTERY TRADER", -77.00, "999"),  # listed: code not in the chart
]

# (date, bank memo, amount) - money out negative, as the bank exports it
BANK_ROWS = [
    ("01/04/2025", "BODY CORP ADMIN LTD QTR LEVY", -612.50),
    ("02/04/2025", "CANCER SOCIETY OF NZ DD 4471", -50.00),
    ("03/04/2025", "Z ENERGY 1234 AUCKLAND", -91.20),
    ("04/04/2025", "FONG MEI CAFE NEWMARKET", -64.80),
    ("05/04/2025", "WYNN RESTAURANT AKL", -180.00),
    ("07/04/2025", "SMITH & PARTNERS INV 2207", -1150.00),
    ("08/04/2025", "COFFEE CULTURE PONSONBY", -4.50),
    ("08/04/2025", "COFFEE CULTURE PONSONBY", -4.50),   # two real coffees: both must import
    ("10/04/2025", "SPARK NZ BROADBAND", -95.00),
    ("12/04/2025", "CUSTOMER PAYMENT INV 1043", 3450.00),
    ("15/04/2025", "AMI INSURANCE POLICY 88231", -145.20),
    ("15/04/2025", "AIA LIFE PREMIUM", -88.00),
    ("18/04/2025", "BLIND FOUNDATION DONATION", -30.00),
    ("22/04/2025", "TRANSACTION FEE", -3.50),
    ("02/05/2025", "KIWI BAKERY SUPPLIES LTD", -230.00),  # unknown: left for the LLM
    ("09/05/2025", "ANZ CASHBACK VISA", -400.00),
    ("16/05/2025", "CUSTOMER PAYMENT INV 1051", 2880.00),
    ("20/05/2025", "STAR VIETNAM FOOD", -54.00),
    ("28/05/2025", "AUCKLAND COUNCIL RATES", -640.00),
    ("03/06/2025", "GREEN THUMB GARDEN SERVICES", -185.00),  # unknown: left for the LLM
    ("12/06/2025", "MICROSOFT 365", -32.00),
    ("20/06/2025", "CUSTOMER PAYMENT INV 1060", 1975.00),
    ("27/06/2025", "TRANSACTION FEE", -2.50),
    ("30/06/2025", "MONTHLY ACCOUNT FEE", -5.00),
]


def write_bank(path):
    balance = OPENING_BALANCE
    with open(path, "w", newline="", encoding="utf-8") as handle:
        out = csv.writer(handle)
        out.writerow(["Date", "Description", "Amount", "Balance"])
        for date, memo, amount in BANK_ROWS:
            balance = round(balance + amount, 2)
            out.writerow([date, memo, "%.2f" % amount, "%.2f" % balance])
    return balance


def write_horizontal(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "GST FY2024"
    ws["A1"] = "Demo Client Ltd - GST workpaper FY2024 (hand-coded)"
    ws["A1"].font = Font(bold=True)
    header = ["Date", "Paid to"] + HEADINGS + ["Total"]
    ws.append([])
    ws.append(header)
    for c in range(1, len(header) + 1):
        ws.cell(row=3, column=c).font = Font(bold=True)
    day = dt.date(2023, 4, 1)
    for i, (payee, heading, amount) in enumerate(HORIZONTAL_ROWS):
        row = [day + dt.timedelta(days=9 * i), payee] + [None] * len(HEADINGS) + [amount]
        row[2 + HEADINGS.index(heading)] = amount
        ws.append(row)
    total_row = ["", "Total"] + [None] * len(HEADINGS) + [sum(r[2] for r in HORIZONTAL_ROWS)]
    ws.append(total_row)                       # skipped on import: a total row
    for col in range(1, len(header) + 1):
        ws.column_dimensions[ws.cell(row=3, column=col).column_letter].width = 16
    ws.column_dimensions["B"].width = 24
    wb.save(path)


def write_vertical(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Coding 2023"
    ws.append(["Date", "Description", "Amount", "Code"])
    for c in range(1, 5):
        ws.cell(row=1, column=c).font = Font(bold=True)
    for date, memo, amount, code in VERTICAL_ROWS:
        ws.append([dt.date.fromisoformat(date), memo, amount, code])
    ws.column_dimensions["B"].width = 30
    wb.save(path)


def main():
    os.makedirs(os.path.join(OUT, "old-workpapers"), exist_ok=True)
    closing = write_bank(os.path.join(OUT, "sample-bank-2025q2.csv"))
    write_horizontal(os.path.join(OUT, "old-workpapers", "GST_FY2024_horizontal.xlsx"))
    write_vertical(os.path.join(OUT, "old-workpapers", "GST_FY2023_vertical.xlsx"))
    with open(os.path.join(OUT, "README.txt"), "w", encoding="utf-8") as handle:
        handle.write(
            "Synthetic demo data - no client data.\n"
            "Setup: client 'Demo Client Ltd', period 2025-04-01 to 2025-06-30, "
            "opening balance %.2f, closing balance %.2f.\n"
            "old-workpapers/: point '0. Eat old workpapers' at this folder.\n"
            "  Bodycorp, Donation -> not in the chart: choose 'Add as new account'.\n"
            "  Accounting fee -> 310 Accounting fees; Drawing -> 480; Bank Fees, Entertainment, "
            "Insurance map by themselves.\n"
            "  WYNN RESTAURANT is coded two ways -> Review, both codes offered.\n"
            "  AIA LIFE -> Drawing (private life cover), AMI INSURANCE -> Insurance.\n"
            "sample-bank-2025q2.csv: import after eating the old workpapers.\n"
            "  KIWI BAKERY SUPPLIES and GREEN THUMB GARDEN are new: left for the LLM.\n"
            "  The two COFFEE CULTURE lines on 08/04 are both real and must both import.\n"
            % (OPENING_BALANCE, closing))
    print("demo data written to %s (closing balance %.2f)" % (OUT, closing))


if __name__ == "__main__":
    main()
