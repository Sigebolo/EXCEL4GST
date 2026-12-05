"""Reference model of the "Eat old workpapers" scan in modGSTW_History.bas.

This is deliberately small and readable: it is the executable version of the
rules the macros implement, so the tests can exercise the behaviour on
openpyxl-read cell values instead of only grepping the .bas source. Nothing
here runs the macros; it is a reference, not a second implementation.

It mirrors:

  * header row search in the first 30 rows (R2.1);
  * a code heading means vertical, a payee heading plus at least two numeric
    columns below means horizontal (R2.2-R2.4);
  * the payee column and the bookkeeping columns that are not accounts
    (R2.5, R3.3);
  * total rows, split rows, blank payees/codes and text amounts (R3.4-R3.6);
  * heading normalisation and exact chart / header-map resolution (R4.1);
  * bank-side and blank headings are never account columns, and horizontal
    needs two named account columns with numbers (R8.1-R8.3);
  * a sheet with nothing to learn collapses to one row (R8.4);
  * a header row that is a bank statement, or a payee heading with only
    bank-side columns next to it, is one Row-0 line naming the override
    (R8.6, R8.7);
  * a row copied from another sheet of the same file is not learned twice
    (R9), and the accountant's Row-0 Layout override (R10.1).

Values are read the way ``Value2`` reads them: a number stays a number even
when the column is too narrow to display it, and a text amount stays text.
"""

from collections import namedtuple

HEADER_SCAN_ROWS = 30
MAX_COLUMNS = 60
NUMERIC_LOOKAHEAD = 25
TOTAL_CHECK_COLUMNS = 4

# Normalised with norm_heading() before comparison, exactly like the VBA.
CODE_HEADING_WORDS = (
    "CODE", "ACCOUNT", "ACCOUNTCODE", "AC", "GL", "GLCODE",
    "科目", "编码",
)
PAYEE_HEADING_WORDS = (
    "PAIDTO", "PAYEE", "DESCRIPTION", "DETAILS", "PARTICULARS",
    "MEMO", "NARRATIVE", "OTHERPARTY", "NAME", "收款方", "描述",
)
# The R2.5 words: structure and money columns that never hold a coding
# decision, whatever the layout.
LEDGER_HEADING_WORDS = (
    "DATE", "REF", "REFERENCE", "AMOUNT", "TOTAL", "TOTALS",
    "BANK", "BALANCE", "GST", "NET", "GROSS", "MONTH", "NOTES",
    "COMMENT", "TYPE", "TRANTYPE",
)
# The R8.1 bank-side words: the money moved, not the account it was coded to.
# Under a forced Horizontal (R10.1) they count as account columns.
BANK_SIDE_HEADING_WORDS = (
    "PAID", "RECEIVED", "DEBIT", "DEBITS", "CREDIT", "CREDITS",
    "WITHDRAWAL", "WITHDRAWALS", "DEPOSIT", "DEPOSITS", "MONEYIN", "MONEYOUT",
)
# Their union, the full bookkeeping list the R8.1/R8.2 rules use.
BOOKKEEPING_HEADING_WORDS = LEDGER_HEADING_WORDS + BANK_SIDE_HEADING_WORDS
DATE_HEADING = "DATE"
CANDIDATE_STATUSES = ("Ready", "Needs mapping", "Ignored")
ACCOUNTANT_SKIP = "skipped by the accountant"
# R8.6 / R8.7: why a sheet that is not a workpaper table is left out, and what
# the accountant sets to read it anyway. The VBA carries the same strings.
BANK_STATEMENT_REASON = "bank statement columns - set Layout to Vertical to read it"
PAYEE_ONLY_REASON = "only bank-side columns next to the payee - set Layout to Horizontal to read it"
# R8.6: the NZ bank export columns. A header row holding all three is a bank
# statement even when it also has a code or payee heading. BALANCE alone does
# not decide: a cashbook workpaper often keeps a running balance (round 2b).
BANK_STATEMENT_ALL = ("PARTICULARS", "CODE", "REFERENCE")
TOTAL_ROW_WORDS = (
    "TOTAL", "SUBTOTAL", "GRANDTOTAL", "BALANCEBF", "BROUGHTFORWARD",
    "合计", "小计",
)
CODE_IGNORE = "IGNORE"

HistoryRow = namedtuple(
    "HistoryRow", "file sheet row layout payee heading code status reason file_hash"
)
# ``dates`` maps a History row number to its date key ("" when the sheet has
# no Date column). It is scan-time only, never written to the History table.
SheetScan = namedtuple("SheetScan", "file sheet layout header_row rows dates",
                       defaults=(None,))


def _is_heading_char(code):
    return (
        48 <= code <= 57                 # 0-9
        or 65 <= code <= 90              # A-Z
        or 192 <= code <= 591            # Latin extended, macrons
        or 880 <= code <= 1279           # Greek, Cyrillic
        or 12352 <= code <= 12543        # Hiragana, Katakana
        or 13312 <= code <= 19903        # CJK ext A
        or 19968 <= code <= 40959        # CJK
        or 44032 <= code <= 55203        # Hangul
        or 65296 <= code <= 65305        # full width digits
        or 65313 <= code <= 65338        # full width A-Z
    )


def norm_heading(text):
    """Uppercase, keep only letters/digits/CJK - the only heading compare."""
    text = str(text if text is not None else "").strip().upper()
    return "".join(ch for ch in text if _is_heading_char(ord(ch)))


def _text(value):
    if value is None:
        return ""
    return str(value).strip()


def _cell(values, row, column):
    if row < 1 or column < 1 or row > len(values):
        return None
    line = values[row - 1]
    if column > len(line):
        return None
    return line[column - 1]


def is_number_value(value):
    """Mirror IsNumberValue: real numbers only, never text that looks numeric."""
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def _in_words(text, words):
    norm = norm_heading(text)
    return bool(norm) and norm in words


def is_code_heading(text):
    return _in_words(text, CODE_HEADING_WORDS)


def is_payee_heading(text):
    return _in_words(text, PAYEE_HEADING_WORDS)


def is_bookkeeping_heading(text):
    return _in_words(text, BOOKKEEPING_HEADING_WORDS)


def is_account_heading(text, bank_side_are_accounts=False):
    """A column can hold an account only under a non-blank, non-bookkeeping
    heading (R8.1, R8.2). Under a forced Horizontal (R10.1) the bank-side
    words count as accounts too, so the override can read the sheet; the
    R2.5 ledger words never do."""
    if not norm_heading(text):
        return False
    if bank_side_are_accounts and _in_words(text, BANK_SIDE_HEADING_WORDS):
        return True
    return not is_bookkeeping_heading(text)


def is_total_row(values, row, last_col):
    """Mirror IsTotalRow: only the first four cells are checked."""
    for column in range(1, min(last_col, TOTAL_CHECK_COLUMNS) + 1):
        if _in_words(_text(_cell(values, row, column)), TOTAL_ROW_WORDS):
            return True
    return False


def _numeric_columns_below(values, header_row, payee_col, last_row, last_col,
                           bank_side_are_accounts=False):
    bottom = min(header_row + NUMERIC_LOOKAHEAD, last_row)
    found = 0
    for column in range(1, last_col + 1):
        if column == payee_col:
            continue
        if not is_account_heading(_text(_cell(values, header_row, column)),
                                  bank_side_are_accounts):
            continue
        for row in range(header_row + 1, bottom + 1):
            if is_number_value(_cell(values, row, column)):
                found += 1
                break
    return found


def row_has_bookkeeping_heading(values, row, last_col):
    """R8.7 (round 2b): does this row hold at least one bookkeeping heading
    (the full R2.5 + R8.1 list) in another column? Distinguishes a bank-side
    paste (Particulars next to PAID) from a title-row sheet (Name: + a name)."""
    for column in range(1, last_col + 1):
        if is_bookkeeping_heading(_text(_cell(values, row, column))):
            return True
    return False


def first_payee_row(values, first_row, last_row, last_col):
    """The first row in the first 30 with a payee heading: the header row a
    forced layout reads from when detection found none (R10.1)."""
    bottom = min(first_row + HEADER_SCAN_ROWS - 1, last_row)
    for row in range(first_row, bottom + 1):
        for column in range(1, last_col + 1):
            if is_payee_heading(_text(_cell(values, row, column))):
                return row
    return 0


def is_bank_statement_row(values, row, last_col):
    """R8.6: a header row is a bank statement when it holds all of
    PARTICULARS, CODE and REFERENCE (the NZ bank export columns) - even when
    it also has a code or payee heading. BALANCE alone does not decide
    (round 2b): a cashbook keeps a running balance."""
    seen = set()
    for column in range(1, last_col + 1):
        norm = norm_heading(_text(_cell(values, row, column)))
        if norm:
            seen.add(norm)
    return all(word in seen for word in BANK_STATEMENT_ALL)


def date_key(value):
    """Mirror DateKey: Value2 serial day for dates and numbers, else text."""
    import datetime as _dt

    if isinstance(value, _dt.datetime):
        value = value.date()
    if isinstance(value, _dt.date):
        return str((value - _dt.date(1899, 12, 30)).days)
    if is_number_value(value):
        return str(int(value // 1))
    return norm_heading(value)


def detect_layout(values, first_row, last_row, last_col):
    """Return (layout, header_row): "Vertical", "Horizontal" or ("", 0)."""
    bottom = min(first_row + HEADER_SCAN_ROWS - 1, last_row)
    for row in range(first_row, bottom + 1):
        code_col = 0
        payee_col = 0
        for column in range(1, last_col + 1):
            heading = _text(_cell(values, row, column))
            if code_col == 0 and is_code_heading(heading):
                code_col = column
            if payee_col == 0 and is_payee_heading(heading):
                payee_col = column
        if code_col > 0:
            return "Vertical", row
        if payee_col > 0 and _numeric_columns_below(
            values, row, payee_col, last_row, last_col
        ) >= 2:
            return "Horizontal", row
    return "", 0


def _find_column(values, header_row, last_col, predicate):
    for column in range(1, last_col + 1):
        if predicate(_text(_cell(values, header_row, column))):
            return column
    return 0


def resolve_heading(heading, chart, header_map=None):
    """Chart code, IGNORE, or "" - exact normalised match only, never a guess."""
    norm = norm_heading(heading)
    if not norm:
        return ""
    for entry in chart:
        code, account = entry[0], entry[1]
        if norm_heading(code) == norm:
            return str(code)
        if norm_heading(account) == norm:
            return str(code)
    if header_map and norm in header_map:
        return str(header_map[norm])
    return ""


def _resolved_row(file_label, sheet_name, row_number, layout, payee, heading,
                  chart, header_map, file_hash=""):
    resolved = resolve_heading(heading, chart, header_map)
    if resolved == CODE_IGNORE:
        return HistoryRow(file_label, sheet_name, row_number, layout, payee,
                          heading, "", "Ignored", "column ignored", file_hash)
    if resolved:
        return HistoryRow(file_label, sheet_name, row_number, layout, payee,
                          heading, resolved, "Ready", "mapped to " + resolved, file_hash)
    return HistoryRow(file_label, sheet_name, row_number, layout, payee,
                      heading, "", "Needs mapping", "heading is not in the chart", file_hash)


def _skip_row(file_label, sheet_name, row_number, layout, reason, file_hash=""):
    return HistoryRow(file_label, sheet_name, row_number, layout, "", "", "",
                      "Skipped", reason, file_hash)


def _read_vertical(values, file_label, sheet_name, header_row, last_row,
                   last_col, chart, header_map, file_hash=""):
    code_col = _find_column(values, header_row, last_col, is_code_heading)
    payee_col = _find_column(values, header_row, last_col, is_payee_heading)
    if code_col == 0 or payee_col == 0:
        return [_skip_row(file_label, sheet_name, header_row, "Vertical",
                          "no payee or code column", file_hash)]

    rows = []
    blank = 0
    for row in range(header_row + 1, last_row + 1):
        payee = _text(_cell(values, row, payee_col))
        if not payee:
            blank += 1
        elif is_total_row(values, row, last_col):
            rows.append(_skip_row(file_label, sheet_name, row, "Vertical",
                                  "total row", file_hash))
        else:
            code_value = _text(_cell(values, row, code_col))
            if not code_value:
                rows.append(_skip_row(file_label, sheet_name, row, "Vertical",
                                      "code is blank", file_hash))
            else:
                rows.append(_resolved_row(
                    file_label, sheet_name, row, "Vertical", payee, code_value,
                    chart, header_map, file_hash=file_hash,
                ))
    if blank:
        rows.append(_skip_row(file_label, sheet_name, header_row, "Vertical",
                              blank_payee_reason(blank), file_hash))
    return rows


def blank_payee_reason(count):
    """Blank-payee rows are counted per sheet, never listed one by one."""
    return f"{count} row(s) with a blank payee"


def _read_horizontal(values, file_label, sheet_name, header_row, last_row,
                     last_col, chart, header_map, bank_side_are_accounts=False,
                     file_hash=""):
    payee_col = _find_column(values, header_row, last_col, is_payee_heading)
    if payee_col == 0:
        return [_skip_row(file_label, sheet_name, header_row, "Horizontal",
                          "no payee column", file_hash)]

    headings = {
        column: _text(_cell(values, header_row, column))
        for column in range(1, last_col + 1)
    }

    rows = []
    blank = 0
    for row in range(header_row + 1, last_row + 1):
        payee = _text(_cell(values, row, payee_col))
        if not payee:
            blank += 1
            continue
        if is_total_row(values, row, last_col):
            rows.append(_skip_row(file_label, sheet_name, row, "Horizontal",
                                  "total row", file_hash))
            continue

        numeric_count = 0
        text_count = 0
        chosen = ""
        for column in range(1, last_col + 1):
            if column == payee_col:
                continue
            if not is_account_heading(headings[column], bank_side_are_accounts):
                continue
            value = _cell(values, row, column)
            if is_number_value(value):
                numeric_count += 1
                chosen = headings[column]
            elif _text(value):
                text_count += 1

        if numeric_count == 0:
            reason = "amount is text" if text_count > 0 else "no amount in an account column"
            rows.append(_skip_row(file_label, sheet_name, row, "Horizontal", reason, file_hash))
        elif numeric_count > 1:
            rows.append(HistoryRow(
                file_label, sheet_name, row, "Horizontal", payee, "", "",
                "Split row", "numbers in 2 or more account columns", file_hash,
            ))
        else:
            rows.append(_resolved_row(
                file_label, sheet_name, row, "Horizontal", payee, chosen,
                chart, header_map, file_hash=file_hash,
            ))
    if blank:
        rows.append(_skip_row(file_label, sheet_name, header_row, "Horizontal",
                              blank_payee_reason(blank), file_hash))
    return rows


def _date_column(values, header_row, last_col):
    return _find_column(values, header_row, last_col,
                        lambda text: norm_heading(text) == DATE_HEADING)


def _dates(values, header_row, last_col, rows):
    column = _date_column(values, header_row, last_col)
    if column == 0:
        return {}
    return {row.row: date_key(_cell(values, row.row, column))
            for row in rows if row.status in CANDIDATE_STATUSES}


def no_learnable_reason(rows):
    """R8.4: one line that says what the sheet held instead of every row."""
    splits = sum(1 for row in rows if row.status == "Split row")
    skipped = len(rows) - splits
    return f"no learnable rows: {splits} split, {skipped} skipped"


def _collapse_if_nothing_to_learn(file_label, sheet_name, rows, file_hash=""):
    if len(rows) <= 1:
        return rows
    if any(row.status in CANDIDATE_STATUSES for row in rows):
        return rows
    return [_skip_row(file_label, sheet_name, 0, "Skip", no_learnable_reason(rows), file_hash)]


def _no_table(file_label, sheet_name, reason="no workpaper table found", file_hash=""):
    return SheetScan(file_label, sheet_name, "Skip", 0,
                     [_skip_row(file_label, sheet_name, 0, "Skip", reason, file_hash)], {})


def scan_sheet(values, file_label, sheet_name, chart, header_map=None,
               override="", file_hash=""):
    """Scan one sheet given its cell-value matrix (row 1 first, 1-based access).

    ``override`` is the accountant's Layout for this sheet ("Vertical",
    "Horizontal", "Skip" or ""), as LayoutOverrides reads it (R2.6, R10.1).
    """
    forced = (override or "").upper()
    last_row = len(values)
    last_col = max((len(line) for line in values), default=0)
    if last_row < 2 or last_col < 2:
        return _no_table(file_label, sheet_name, file_hash=file_hash)

    last_col = min(last_col, MAX_COLUMNS)
    # R10.2 (round 2d): the accountant's Skip is written before anything else,
    # whatever the sheet holds - a skip on a sheet whose detection fails must
    # come back as `skipped by the accountant`, not as a scan reason, or the
    # skip would evaporate on the next scan.
    if forced == "SKIP":
        return _no_table(file_label, sheet_name, ACCOUNTANT_SKIP, file_hash)
    layout, header_row = detect_layout(values, 1, last_row, last_col)
    if header_row > 0 and not forced and is_bank_statement_row(values, header_row, last_col):
        # R8.6: the header row belongs to a bank statement. A forced layout
        # reads it as today; otherwise one Row-0 line names the override.
        return _no_table(file_label, sheet_name, BANK_STATEMENT_REASON, file_hash)
    if header_row == 0 and forced in ("VERTICAL", "HORIZONTAL"):
        header_row = first_payee_row(values, 1, last_row, last_col)
        if header_row == 0:
            return _no_table(file_label, sheet_name,
                             "no payee heading in the first 30 rows - Layout cannot be forced", file_hash)
    if header_row == 0:
        payee_row = first_payee_row(values, 1, last_row, last_col)
        if payee_row > 0 and row_has_bookkeeping_heading(values, payee_row, last_col):
            # R8.7: a payee heading with at least one bookkeeping heading
            # beside it, but no table qualified - only bank-side columns sit
            # next to the payee. A forced layout never reaches this branch:
            # it reads above, or reports that it cannot.
            return _no_table(file_label, sheet_name, PAYEE_ONLY_REASON, file_hash)
        return _no_table(file_label, sheet_name, file_hash=file_hash)

    if forced == "VERTICAL":
        layout = "Vertical"
    elif forced == "HORIZONTAL":
        layout = "Horizontal"

    # R10.1 (round 2b): under a forced Horizontal the bank-side words count as
    # account columns, so the override promised by the R8.7 reason can read.
    bank_side_are_accounts = (forced == "HORIZONTAL")
    if layout == "Vertical":
        rows = _read_vertical(values, file_label, sheet_name, header_row,
                              last_row, last_col, chart, header_map, file_hash=file_hash)
    else:
        rows = _read_horizontal(values, file_label, sheet_name, header_row,
                                last_row, last_col, chart, header_map,
                                bank_side_are_accounts, file_hash=file_hash)
    if forced not in ("VERTICAL", "HORIZONTAL"):
        collapsed = _collapse_if_nothing_to_learn(file_label, sheet_name, rows, file_hash)
        if collapsed is not rows:
            return SheetScan(file_label, sheet_name, "Skip", header_row, collapsed, {})
    return SheetScan(file_label, sheet_name, layout, header_row, rows,
                     _dates(values, header_row, last_col, rows))


# --- Copies (R9) -------------------------------------------------------------

def _copy_base(row):
    """Payee + code-or-heading: what a copy repeats whatever its layout."""
    return norm_heading(row.payee) + "|" + (row.code or norm_heading(row.heading))


def _candidates(scan):
    return [row for row in scan.rows if row.status in CANDIDATE_STATUSES]


def _is_dated(scan):
    return any(scan.dates.get(row.row) for row in _candidates(scan)) if scan.dates else False


def _tally(scan, dated):
    counts = {}
    for row in _candidates(scan):
        key = _copy_base(row)
        if dated:
            key += "|" + scan.dates.get(row.row, "")
        counts[key] = counts.get(key, 0) + 1
    return counts


def copy_reason(source, count):
    """R9.4 (round 2): a whole copy names where its rows already sit, not
    which tab is the original - the ranked sheet may be the later paste."""
    return f"all {count} rows already on {source}"


def partial_copy_reason(source, count):
    return f"{count} row(s) already on {source}"


def drop_copies(scans):
    """Per file: a candidate row already on a higher-ranked sheet is a copy.

    Sheets rank by candidate count, then tab order. A row is the n-th
    occurrence of its identity on its sheet; it is a copy of sheet A when A
    holds at least n of that identity. The identity is payee + code-or-heading,
    plus the date when both sheets have a Date column (R9.1, R9.2).
    """
    order = sorted(range(len(scans)), key=lambda i: (-len(_candidates(scans[i])), i))
    ranked = []
    tallies = {}
    result = list(scans)
    for index in order:
        scan = scans[index]
        cands = _candidates(scan)
        if not cands or not ranked:
            ranked.append(scan)
            continue
        dated = _is_dated(scan)
        seen_u, seen_d, copies, by_source = {}, {}, set(), {}
        for row in cands:
            base = _copy_base(row)
            seen_u[base] = seen_u.get(base, 0) + 1
            dkey = base + "|" + scan.dates.get(row.row, "") if dated else ""
            if dated:
                seen_d[dkey] = seen_d.get(dkey, 0) + 1
            for other in ranked:
                both = dated and _is_dated(other)
                if (other.sheet, both) not in tallies:
                    tallies[(other.sheet, both)] = _tally(other, both)
                tally = tallies[(other.sheet, both)]
                key, n = (dkey, seen_d[dkey]) if both else (base, seen_u[base])
                if tally.get(key, 0) >= n:
                    copies.add(row.row)
                    by_source[other.sheet] = by_source.get(other.sheet, 0) + 1
                    break
        ranked.append(scan)
        if not copies:
            continue
        source = max(by_source, key=lambda name: by_source[name])
        _fh = scan.rows[0].file_hash if scan.rows else ""
        if len(copies) == len(cands):
            result[index] = SheetScan(scan.file, scan.sheet, "Skip", scan.header_row,
                                      [_skip_row(scan.file, scan.sheet, 0, "Skip",
                                                 copy_reason(source, len(copies)), _fh)], {})
        else:
            kept = [row for row in scan.rows
                    if not (row.status in CANDIDATE_STATUSES and row.row in copies)]
            kept.append(_skip_row(scan.file, scan.sheet, 0, scan.layout,
                                  partial_copy_reason(source, len(copies)), _fh))
            result[index] = scan._replace(rows=kept)
    return result


def learn_uses(scans):
    """Uses per (payee key, code) after Finish: one per learned History row (R5.3)."""
    uses = {}
    for scan in scans:
        for row in scan.rows:
            if row.status == "Ready":
                key = (norm_heading(row.payee), row.code)
                uses[key] = uses.get(key, 0) + 1
    return uses


def layout_overrides(history_rows):
    """Mirror LayoutOverrides (round 2c): an explicit order per File|Sheet
    key, so the outcome never depends on row order.

    1. skip   - the accountant typed Skip into the Layout of a row of a read
                sheet (Status != Skipped), or the ACCOUNTANT_SKIP Row-0 line
                still shows Layout = Skip;
    2. force  - a Row-0 Skipped line whose Layout is Vertical/Horizontal:
                the accountant overrode a left-out sheet or undid a skip;
    3. pinned - any other row with Layout Vertical/Horizontal (R10.1a): a
                read sheet keeps its layout.

    Skip wins over everything for that sheet.
    """
    skips, forces, pinned = {}, {}, {}
    for row in history_rows:
        key = (row.file.upper(), row.sheet.upper())
        layout = row.layout.upper()
        if row.status != "Skipped" and layout == "SKIP":
            skips[key] = True
        elif row.row == 0 and row.reason == ACCOUNTANT_SKIP and layout == "SKIP":
            skips[key] = True
        elif row.status == "Skipped" and row.row == 0 and \
                layout in ("VERTICAL", "HORIZONTAL"):
            forces.setdefault(key, row.layout)
        elif layout in ("VERTICAL", "HORIZONTAL"):
            pinned.setdefault(key, row.layout)
    overrides = {key: "Skip" for key in skips}
    for key, layout in forces.items():
        overrides.setdefault(key, layout)
    for key, layout in pinned.items():
        overrides.setdefault(key, layout)
    return overrides


def scan_workbook(path, chart, header_map=None, overrides=None):
    """Read a workbook with openpyxl and scan every sheet, like ScanFile.

    Mirrors Excel's view of the files (test issue I4): trailing rows whose
    cells are all empty are dropped the way LastValueRow trims UsedRange, and
    a .csv is read as a single sheet named after the file stem, truncated to
    Excel's 31-character tab-name limit.
    """
    import csv
    import os

    file_label = os.path.basename(str(path))
    overrides = overrides or {}
    token = file_identity(path)

    if str(path).lower().endswith(".csv"):
        values = []
        with open(str(path), newline="", encoding="utf-8-sig", errors="replace") as handle:
            for record in csv.reader(handle):
                values.append([_csv_value(cell) for cell in record])
        sheet_name = os.path.splitext(file_label)[0][:31]
        return drop_copies([scan_sheet(values, file_label, sheet_name, chart,
                                       header_map, _override_for(overrides, file_label, sheet_name),
                                       file_hash=token)])

    from openpyxl import load_workbook

    wb = load_workbook(str(path), data_only=True)
    try:
        scans = []
        for ws in wb.worksheets:
            last_col = min(ws.max_column or 0, MAX_COLUMNS)
            values = []
            if ws.max_row and last_col:
                for row in ws.iter_rows(
                    min_row=1, max_row=ws.max_row, min_col=1, max_col=last_col
                ):
                    values.append([cell.value for cell in row])
            while values and not any(v is not None and v != "" for v in values[-1]):
                values.pop()                      # LastValueRow: formatted-but-empty rows
            override = _override_for(overrides, file_label, ws.title)
            scans.append(scan_sheet(values, file_label, ws.title, chart, header_map,
                                    override, file_hash=token))
        return drop_copies(scans)
    finally:
        wb.close()


def _override_for(overrides, file_label, sheet_name):
    return overrides.get((file_label.upper(), sheet_name.upper()), "")


def _csv_value(text):
    """A CSV cell: a float where the text parses as a number, else the text."""
    if text is None:
        return None
    try:
        return float(text)
    except (TypeError, ValueError):
        return text


# --- File identity (R11) ---------------------------------------------------

import os as _os_r11
import zlib as _zlib_r11


def file_identity(path):
    """CRC-32 (IEEE) + byte length token: ``id=crc32:XXXXXXXX:N``.

    Returns ``""`` when the bytes cannot be read (R11.9).
    """
    try:
        with open(str(path), "rb") as handle:
            data = handle.read()
    except (OSError, IOError):
        return ""
    crc = _zlib_r11.crc32(data) & 0xFFFFFFFF
    return "id=crc32:%08X:%d" % (crc, len(data))


def _detail_field(detail, field):
    if not detail:
        return ""
    for part in str(detail).split(" | "):
        if part.startswith(field + "="):
            return part[len(field) + 1:]
    return ""


def parse_audit_detail(detail):
    detail = str(detail or "")
    name = detail.split(" | ", 1)[0] if " | " in detail else detail
    token = ""
    path = _detail_field(detail, "path")
    for part in detail.split(" | "):
        if part.startswith("id=") and len(part) > 3:
            token = part
            break
    return name, token, path


def audit_detail(name, token, full_path, sheets_text="", learned=0, conflicts=0,
                 skip_text=""):
    parts = [str(name), str(token), "path=" + str(full_path)]
    if sheets_text:
        parts.append(str(sheets_text))
    parts.append("%d row(s)" % learned)
    parts.append("%d conflict(s)" % conflicts)
    if skip_text:
        parts.append(str(skip_text))
    return " | ".join(parts)


def import_verdict(label, token, full_path, audit_rows):
    identity = False
    changed = False
    name_only = False
    same_name = False

    for row in (audit_rows or []):
        if hasattr(row, "get"):
            action = row.get("Action", row.get("action", ""))
            detail = row.get("Detail", row.get("detail", ""))
        else:
            try:
                action = getattr(row, "Action", getattr(row, "action", ""))
                detail = getattr(row, "Detail", getattr(row, "detail", ""))
            except Exception:
                action, detail = "", ""
        if str(action) != "History file":
            continue
        name, row_token, row_path = parse_audit_detail(detail)
        # R11.3: content identity decides first, whatever the name or folder.
        if token and row_token and row_token == token:
            identity = True
        elif str(name).lower() == str(label).lower():
            # The name-based branches are decided only after identity.
            if row_token:
                if row_path and str(row_path).lower() == str(full_path).lower():
                    changed = True
                else:
                    same_name = True
            else:
                name_only = True

    if identity:
        return "identity"
    if changed:
        return "changed"
    if name_only:
        return "name-only"
    if same_name:
        return "same-name"
    return "none"
