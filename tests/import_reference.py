"""Reference model of the VBA bank-import dedupe in modGSTW_Import.bas.

This is deliberately small and readable: it is the executable version of the
rules the macros implement, so the contract tests can exercise the behaviour
instead of only grepping the .bas source. Keep it in step with the VBA:

  * base = SimpleHash("yyyymmdd|NormaliseMemo(memo)|amount|balance")
  * balance is 0 when the file has no balance column (or the cell is blank)
  * identical lines are numbered per base within the file: base#1, base#2, ...
  * a stored fingerprint without "#" is a pre-V2 key, read as occurrence 1
  * the legacy ASCII memo rule is also checked for old workbooks

Nothing here runs the macros; it is a reference, not a second implementation.
"""

import re
from collections import namedtuple

OCCURRENCE_SEPARATOR = "#"
LEGACY_KEY_OCCURRENCE = 1

BankRow = namedtuple("BankRow", "date memo amount balance", defaults=(0.0,))
AcceptedRow = namedtuple("AcceptedRow", "row fingerprint")
ImportResult = namedtuple("ImportResult", "accepted duplicates")


def _is_letter_code(code):
    ranges = (
        (0xC0, 0xD6), (0xD8, 0xF6), (0xF8, 0x2AF),
        (0x370, 0x37D), (0x37F, 0x3FF),
        (0x400, 0x4FF),
        (0x531, 0x556), (0x561, 0x587),
        (0x900, 0x97F),
        (0x1E00, 0x1EFF),
        (0x3041, 0x3096), (0x30A1, 0x30FA), (0x30FC, 0x30FF),
        (0x3400, 0x4DBF),
        (0x4E00, 0x9FFF),
        (0xAC00, 0xD7AF),
        (0xF900, 0xFAFF),
        (0x20000, 0x2FA1F),
    )
    return any(lo <= code <= hi for lo, hi in ranges)


def normalise_memo_legacy(memo):
    """Frozen pre-V3 ASCII-only rule: letters/digits up, everything else space."""
    memo = memo.strip().upper()
    out = []
    last_space = False
    for ch in memo:
        if ("A" <= ch <= "Z") or ("0" <= ch <= "9"):
            out.append(ch)
            last_space = False
        elif not last_space:
            out.append(" ")
            last_space = True
    return "".join(out).strip()


def normalise_memo(memo):
    """Current Unicode-aware, macron-folding rule from NormaliseMemo."""
    folds = {
        0x100: "A", 0x101: "A", 0x112: "E", 0x113: "E",
        0x12A: "I", 0x12B: "I", 0x14C: "O", 0x14D: "O",
        0x16A: "U", 0x16B: "U",
    }
    out = []
    last_space = False
    for ch in memo.strip():
        code = ord(ch)
        folded = folds.get(code, "")
        if folded:
            out.append(folded)
            last_space = False
        elif ("A" <= ch <= "Z") or ("a" <= ch <= "z") or ("0" <= ch <= "9"):
            out.append(ch.upper())
            last_space = False
        elif code > 127 and _is_letter_code(code):
            out.append(ch.upper())
            last_space = False
        elif not last_space:
            out.append(" ")
            last_space = True
    return "".join(out).strip()


def simple_hash(text):
    """Mirror of modGSTW_Audit.SimpleHash."""
    d = 5381
    for ch in text:
        code = ord(ch)
        if code < 0:
            code += 65536
        d = d * 33 + code
        d = d - int(d / 2147483647) * 2147483647
    return "%08X" % (int(d) & 0xFFFFFFFF)


def _date_key(value):
    if hasattr(value, "strftime"):
        return value.strftime("%Y%m%d")
    text = str(value).strip()
    if re.fullmatch(r"\d{8}", text):
        return text
    raise ValueError("pass a date or a yyyymmdd string, got %r" % (value,))


def _fingerprint(d, memo, amount, balance, normalise):
    key = "%s|%s|%.2f|%.2f" % (
        _date_key(d), normalise(memo), float(amount), float(balance or 0.0),
    )
    return simple_hash(key)


def base_fingerprint(d, memo, amount, balance=0.0):
    return _fingerprint(d, memo, amount, balance, normalise_memo)


def legacy_base_fingerprint(d, memo, amount, balance=0.0):
    return _fingerprint(d, memo, amount, balance, normalise_memo_legacy)


def stored_key(base, occurrence):
    return "%s%s%s" % (base, OCCURRENCE_SEPARATOR, occurrence)


def stored_occurrence(key):
    """A stored key with no "#' is an old row, so it counts as occurrence 1."""
    if OCCURRENCE_SEPARATOR not in key:
        return stored_key(key, LEGACY_KEY_OCCURRENCE)
    return key


def import_rows(rows, existing_keys=()):
    """Apply the VBA dedupe to rows and return what the import would keep.

    rows are BankRow(date, memo, amount[, balance]). A missing/blank balance is
    zero, exactly like ParseAmount("") in the macro.
    """
    seen = set()
    legacy_stored = set()
    for key in existing_keys:
        if key:
            normalised = stored_occurrence(key)
            seen.add(normalised)
            legacy_stored.add(normalised)

    occurrences = {}
    accepted = []
    duplicates = 0
    for row in rows:
        amount = float(row.amount)
        balance = float(row.balance or 0.0)
        base = base_fingerprint(row.date, row.memo, amount, balance)
        legacy_base = legacy_base_fingerprint(row.date, row.memo, amount, balance)
        occurrence = occurrences.get(base, 0) + 1
        occurrences[base] = occurrence
        fingerprint = stored_key(base, occurrence)

        if (fingerprint in seen
                or legacy_base in legacy_stored
                or stored_key(legacy_base, occurrence) in legacy_stored):
            duplicates += 1
        else:
            accepted.append(AcceptedRow(row, fingerprint))
            seen.add(fingerprint)

    return ImportResult(tuple(accepted), duplicates)


def csv_line(values):
    """Reference model of modGSTW_Learn.CsvLine: quote only when needed."""
    def field(value):
        text = str(value)
        if any(ch in text for ch in ',"\r\n'):
            return '"' + text.replace('"', '""') + '"'
        return text

    return ",".join(field(value) for value in values)


def parse_csv_line(line):
    """Reference model of modGSTW_Learn.ParseCsvLine: keep every field a string."""
    fields = []
    field = []
    in_quotes = False
    i = 0
    while i < len(line):
        ch = line[i]
        if in_quotes:
            if ch == '"':
                if i + 1 < len(line) and line[i + 1] == '"':
                    field.append('"')
                    i += 2
                    continue
                in_quotes = False
            else:
                field.append(ch)
        elif ch == '"':
            in_quotes = True
        elif ch == ",":
            fields.append("".join(field))
            field = []
        else:
            field.append(ch)
        i += 1
    fields.append("".join(field))
    return fields
