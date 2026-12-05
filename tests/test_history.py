"""Contract tests for the "Eat old workpapers" scan.

VBA cannot run here, so these tests do two things:

* run the Python reference model of the scan on the synthetic fixtures (and on
  the demo workpapers) to prove the rules do what the requirements say;
* compare the VBA vocabulary lists with the reference model's lists, so the
  two cannot drift silently.
"""

import importlib.util
import re
from pathlib import Path

from openpyxl import load_workbook

from gst_workpaper import builder

ROOT = Path(__file__).resolve().parent.parent
VBA_HISTORY = ROOT / "gst_workpaper" / "vba" / "modGSTW_History.bas"

CHART = tuple((row[0], row[1]) for row in builder.DEFAULT_COA)


def _load_module(name, path):
    spec = importlib.util.spec_from_file_location(name, path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


reference = _load_module("history_reference", Path(__file__).parent / "history_reference.py")
fixtures = _load_module("fixtures_history", Path(__file__).parent / "fixtures_history.py")


def _single(path):
    scans = reference.scan_workbook(path, CHART)
    assert len(scans) == 1
    return scans[0]


def _candidate_pairs(scan):
    return {
        (row.payee, row.heading)
        for row in scan.rows
        if row.status in ("Ready", "Needs mapping", "Split row")
    }


def _row(scan, payee, heading=None):
    for row in scan.rows:
        if row.payee == payee and (heading is None or row.heading == heading):
            return row
    return None


def test_horizontal_fixture_is_detected_and_read(tmp_path):
    path = tmp_path / "history_horizontal.xlsx"
    fixtures.write_horizontal(path)

    scan = _single(path)
    assert scan.layout == "Horizontal"
    pairs = _candidate_pairs(scan)

    expected = {
        ("Body Corp Admin", "Bodycorp"),
        ("cancer society", "Donation"),
        ("blind foundation", "Donation"),
        ("fred hollows", "Donation"),
        ("ANZ CASHBACK VISA", "Drawing"),
        ("CHEQUE WITHDRAWAL", "Drawing"),
        ("FONG MEI CAFE", "Entertainment"),
        ("STAR VIETNAM FOOD", "Entertainment"),
        ("WYNN RESTAURANT", "Entertainment"),
        ("WYNN RESTAURANT", "Drawing"),
        ("S.M. CHAN & partners", "Accounting fee"),
        ("TRANSACTION FEE", "Bank Fees"),
    }
    assert expected <= pairs

    # Chart names resolve exactly; headings that are not account names stay
    # listed for the accountant instead of being guessed.
    assert _row(scan, "TRANSACTION FEE").code == "330"
    assert _row(scan, "FONG MEI CAFE").code == "360"
    assert _row(scan, "Body Corp Admin").status == "Needs mapping"
    assert _row(scan, "cancer society").status == "Needs mapping"

    # Total row skipped, never learned.
    assert any(row.status == "Skipped" and row.reason == "total row" for row in scan.rows)
    assert not any(row.payee == fixtures.HORIZONTAL_TOTAL_PAYEE for row in scan.rows)

    # Split row flagged, not learned.
    split = _row(scan, fixtures.HORIZONTAL_SPLIT[0])
    assert split is not None and split.status == "Split row"

    # A text amount is skipped, not treated as zero or a number. A skipped
    # row has no payee in History, exactly like the macro writes it.
    assert any(row.status == "Skipped" and row.reason == "amount is text"
               for row in scan.rows)
    assert not any(row.payee == fixtures.HORIZONTAL_TEXT[0] for row in scan.rows)

    # One unknown heading is listed, not dropped.
    unknown = _row(scan, fixtures.HORIZONTAL_UNKNOWN[0])
    assert unknown is not None
    assert unknown.heading == fixtures.HORIZONTAL_UNKNOWN[1]
    assert unknown.status == "Needs mapping"


def test_horizontal_fixture_keeps_the_narrow_column_numeric(tmp_path):
    path = tmp_path / "history_horizontal.xlsx"
    fixtures.write_horizontal(path)

    wb = load_workbook(path)
    try:
        ws = wb.active
        narrow = 3 + fixtures.HORIZONTAL_HEADINGS.index(fixtures.NARROW_HEADING)
        letter = ws.cell(row=fixtures.HORIZONTAL_HEADER_ROW, column=narrow).column_letter
        assert ws.column_dimensions[letter].width < 5

        amount = None
        for row in ws.iter_rows(min_row=fixtures.HORIZONTAL_HEADER_ROW + 1, max_col=narrow):
            if row[1].value == "CHEQUE WITHDRAWAL":
                amount = row[narrow - 1].value
        assert isinstance(amount, (int, float)), "a narrow ##### column must keep its number"
        assert amount == 1000.00
    finally:
        wb.close()


def test_vertical_fixture_is_detected_and_read(tmp_path):
    path = tmp_path / "history_vertical.xlsx"
    fixtures.write_vertical(path)

    scan = _single(path)
    assert scan.layout == "Vertical"

    mapped = _row(scan, "SPARK NZ BROADBAND")
    assert mapped is not None and mapped.status == "Ready" and mapped.code == "450"

    empty = [row for row in scan.rows
             if row.status == "Skipped" and row.reason == "code is blank"]
    assert len(empty) == 1
    assert not any(row.payee == fixtures.VERTICAL_EMPTY_CODE_PAYEE for row in scan.rows)

    unmapped = [row for row in scan.rows if row.heading == fixtures.VERTICAL_UNMAPPED_CODE]
    assert len(unmapped) == 1
    assert unmapped[0].payee == "MYSTERY TRADER"
    assert unmapped[0].status == "Needs mapping"
    assert unmapped[0].code == ""


def test_reference_normalisation_and_chart_header_map_resolution():
    assert reference.norm_heading("  Bank  Fees!! ") == "BANKFEES"
    assert reference.norm_heading("Accounting fee") == "ACCOUNTINGFEE"

    assert reference.resolve_heading("Entertainment", CHART) == "360"
    assert reference.resolve_heading("Bank Fees", CHART) == "330"
    assert reference.resolve_heading("Bodycorp", CHART) == ""

    header_map = {"BODYCORP": "455", "DONATION": reference.CODE_IGNORE}
    assert reference.resolve_heading("Bodycorp", CHART, header_map) == "455"
    assert reference.resolve_heading("Donation", CHART, header_map) == reference.CODE_IGNORE


def _demo_workpapers(tmp_path):
    """Use dist/demo if it is there; otherwise build it in tmp, never in dist."""
    demo_dir = ROOT / "dist" / "demo" / "old-workpapers"
    if demo_dir.is_dir():
        return demo_dir

    demo = _load_module("make_demo_data", ROOT / "scripts" / "make_demo_data.py")
    out = tmp_path / "demo" / "old-workpapers"
    out.mkdir(parents=True)
    demo.write_horizontal(str(out / "GST_FY2024_horizontal.xlsx"))
    demo.write_vertical(str(out / "GST_FY2023_vertical.xlsx"))
    return out


def test_demo_workpapers_scan_and_match_the_acceptance_table(tmp_path):
    folder = _demo_workpapers(tmp_path)

    horizontal = _single(folder / "GST_FY2024_horizontal.xlsx")
    vertical = _single(folder / "GST_FY2023_vertical.xlsx")
    assert horizontal.layout == "Horizontal"
    assert vertical.layout == "Vertical"

    pairs = _candidate_pairs(horizontal)
    assert {
        ("Body Corp Admin", "Bodycorp"),
        ("cancer society", "Donation"),
        ("blind foundation", "Donation"),
        ("fred hollows", "Donation"),
        ("ANZ CASHBACK VISA", "Drawing"),
        ("CHEQUE WITHDRAWAL", "Drawing"),
        ("FONG MEI CAFE", "Entertainment"),
        ("STAR VIETNAM FOOD", "Entertainment"),
        ("WYNN RESTAURANT", "Entertainment"),
        ("WYNN RESTAURANT", "Drawing"),
        ("TRANSACTION FEE", "Bank Fees"),
    } <= pairs
    assert any(row.status == "Skipped" and row.reason == "total row"
               for row in horizontal.rows)
    assert any(row.heading == fixtures.VERTICAL_UNMAPPED_CODE and row.status == "Needs mapping"
               for row in vertical.rows)


def _vba_proc(text, marker, ender="\nEnd Function"):
    start = text.index(marker)
    return text[start:text.index(ender, start)]


def _vba_list_words(source, marker):
    """Decode a VBA InNormList literal (strings plus ChrW$ escapes) to words."""
    body = _vba_proc(source, marker)
    body = re.sub(r"[ \t]_[ \t]*\r?\n[ \t]*", " ", body)
    parts = []
    pattern = re.compile(r'"([^"]*)"|ChrW\$\(&H([0-9A-Fa-f]+)\)')
    for match in pattern.finditer(body):
        if match.group(1) is not None:
            parts.append(match.group(1))
        else:
            parts.append(chr(int(match.group(2), 16)))
    return {word for word in "".join(parts).split("|") if word}


def test_vba_vocabulary_matches_the_reference_model():
    source = VBA_HISTORY.read_text(encoding="utf-8")

    assert _vba_list_words(source, "Private Function IsCodeHeading(") == \
        set(reference.CODE_HEADING_WORDS)
    assert _vba_list_words(source, "Private Function IsPayeeHeading(") == \
        set(reference.PAYEE_HEADING_WORDS)
    # The bookkeeping list is split (round 2b): the ledger words and the
    # bank-side words live in separate functions, each parity-checked, and
    # their union is still the full bookkeeping list.
    assert _vba_list_words(source, "Private Function IsLedgerHeading(") == \
        set(reference.LEDGER_HEADING_WORDS)
    assert _vba_list_words(source, "Private Function IsBankSideHeading(") == \
        set(reference.BANK_SIDE_HEADING_WORDS)
    assert set(reference.LEDGER_HEADING_WORDS) | set(reference.BANK_SIDE_HEADING_WORDS) == \
        set(reference.BOOKKEEPING_HEADING_WORDS)
    assert _vba_list_words(source, "Private Function IsTotalRow(") == \
        set(reference.TOTAL_ROW_WORDS)


# --- Scan hardening (R8-R10): content rules, copies, overrides --------------

def _by_sheet(scans):
    return {scan.sheet: scan for scan in scans}


def _row0_reason(scan):
    reasons = [row.reason for row in scan.rows if row.row == 0]
    assert len(reasons) == 1, reasons
    return reasons[0]


def _statuses(scan):
    return [row.status for row in scan.rows]


def test_bank_pastes_and_title_rows_are_not_workpaper_tables(tmp_path):
    path = tmp_path / "v8.xlsx"
    fixtures.write_v8_shapes(path)
    sheets = _by_sheet(reference.scan_workbook(path, CHART))

    # Round 2, tightened in round 2b: a sheet with a payee heading AND a
    # bookkeeping heading beside it (Particulars next to PAID) gets the R8.7
    # reason; a title-row sheet (Name: + a name, no bookkeeping heading) goes
    # back to the bare "no workpaper table found".
    for name in ("Raw", "1234-5678"):
        assert sheets[name].layout == "Skip", name
        assert _row0_reason(sheets[name]) == reference.PAYEE_ONLY_REASON, name
    assert sheets["GST From IRD"].layout == "Skip"
    assert _row0_reason(sheets["GST From IRD"]) == "no workpaper table found"
    every_heading = {reference.norm_heading(row.heading)
                     for scan in sheets.values() for row in scan.rows}
    assert "PAID" not in every_heading


def test_tab_names_never_decide(tmp_path):
    """Month tabs and a 'Payee coding' tab are read: names carry no rule."""
    path = tmp_path / "v8.xlsx"
    fixtures.write_v8_shapes(path)
    sheets = _by_sheet(reference.scan_workbook(path, CHART))

    assert sheets["202104"].layout == "Vertical"
    assert _statuses(sheets["202104"]).count("Ready") == 2
    assert sheets["Payee coding"].layout == "Vertical"
    assert len([r for r in sheets["Payee coding"].rows if r.status == "Needs mapping"]) == 2
    source = VBA_HISTORY.read_text(encoding="utf-8")
    assert "TriageByName" not in source


def test_copies_on_other_sheets_are_learned_once(tmp_path):
    path = tmp_path / "v8.xlsx"
    fixtures.write_v8_shapes(path)
    scans = reference.scan_workbook(path, CHART)
    sheets = _by_sheet(scans)

    coding = sheets["Coding&Sorting"]
    assert coding.layout == "Vertical"
    assert len([r for r in coding.rows if r.status in ("Ready", "Needs mapping")]) == 6
    # A repeat inside one sheet is evidence: SPARK keeps three rows.
    assert [r.payee for r in coding.rows].count("SPARK NZ BROADBAND") == 3

    assert _row0_reason(sheets["paste-Sorted"]) == reference.copy_reason("Coding&Sorting", 6)
    assert len(sheets["paste-Sorted"].rows) == 1
    # A horizontal re-cut of the vertical table is a copy too.
    assert _row0_reason(sheets["Coding&Sorting (2)"]) == reference.copy_reason("Coding&Sorting", 4)

    uses = reference.learn_uses(scans)
    assert uses[("SPARKNZBROADBAND", "450")] == 3 + 1      # coding tab + April tab
    alone = reference.learn_uses([coding, sheets["202104"]])
    assert uses == alone


def test_same_payees_on_other_dates_are_not_copies(tmp_path):
    path = tmp_path / "v8.xlsx"
    fixtures.write_v8_shapes(path)
    month = _by_sheet(reference.scan_workbook(path, CHART))["202104"]
    assert not any(row.row == 0 for row in month.rows)


def test_undated_copies_use_occurrence_counts(tmp_path):
    full = tmp_path / "full.xlsx"
    fixtures.write_undated_copies(full)
    sheets = _by_sheet(reference.scan_workbook(full, CHART))
    assert _row0_reason(sheets["Coding copy"]) == reference.copy_reason("Coding", 2)
    assert len([r for r in sheets["Coding"].rows if r.status == "Ready"]) == 2

    partial = tmp_path / "partial.xlsx"
    fixtures.write_undated_copies(partial, partial=True)
    copy = _by_sheet(reference.scan_workbook(partial, CHART))["Coding copy"]
    assert copy.layout == "Vertical"
    assert [r.payee for r in copy.rows if r.status != "Skipped"] == ["NEW VENDOR LTD"]
    assert _row0_reason(copy) == reference.partial_copy_reason("Coding", 2)


def test_split_heavy_horizontal_sheet_keeps_its_candidates(tmp_path):
    path = tmp_path / "split.xlsx"
    fixtures.write_split_heavy(path)
    scan = _single(path)
    assert scan.layout == "Horizontal"
    assert _statuses(scan).count("Split row") == 6
    assert _statuses(scan).count("Ready") == 4


def test_a_sheet_with_nothing_to_learn_is_one_row(tmp_path):
    rows = [["Date", "Paid to", "Motor vehicle", "Drawing"]]
    rows += [[None, f"MIXED {i}", 1.0, 2.0] for i in range(5)]
    scan = reference.scan_sheet(rows, "f.xlsx", "Mixed", CHART)
    assert scan.layout == "Skip"
    assert _row0_reason(scan) == "no learnable rows: 5 split, 0 skipped"

    forced = reference.scan_sheet(rows, "f.xlsx", "Mixed", CHART, override="Horizontal")
    assert _statuses(forced).count("Split row") == 5


def test_row0_layout_override_reads_a_skipped_sheet(tmp_path):
    path = tmp_path / "v8.xlsx"
    fixtures.write_v8_shapes(path)
    first = reference.scan_workbook(path, CHART)
    history = [row for scan in first for row in scan.rows]

    raw_row = next(r for r in history if r.sheet == "Raw" and r.row == 0)
    copy_row = next(r for r in history if r.sheet == "paste-Sorted" and r.row == 0)
    assert reference.layout_overrides(history).get(("V8.XLSX", "RAW")) is None
    edited = [r._replace(layout="Horizontal") if r is raw_row else
              r._replace(layout="Vertical") if r is copy_row else r for r in history]
    overrides = reference.layout_overrides(edited)
    assert overrides[("V8.XLSX", "RAW")] == "Horizontal"

    sheets = _by_sheet(reference.scan_workbook(path, CHART, overrides=overrides))
    assert sheets["Raw"].layout == "Horizontal"
    assert any(r.status in ("Ready", "Needs mapping") for r in sheets["Raw"].rows)
    # Forcing a layout never turns a copy back into evidence.
    assert _row0_reason(sheets["paste-Sorted"]) == reference.copy_reason("Coding&Sorting", 6)


def test_accountant_skip_survives_the_next_scan(tmp_path):
    path = tmp_path / "v8.xlsx"
    fixtures.write_v8_shapes(path)
    scans = reference.scan_workbook(path, CHART, overrides={("V8.XLSX", "202104"): "Skip"})
    history = [row for scan in scans for row in scan.rows]
    assert reference.layout_overrides(history)[("V8.XLSX", "202104")] == "Skip"


def test_accountant_skips_a_read_sheet_by_typing_skip(tmp_path):
    """Round 2c: the way an accountant actually skips a sheet that was READ -
    typing Skip into the Layout of one of its rows. The next scan writes one
    ACCOUNTANT_SKIP line, and a third scan keeps it."""
    path = tmp_path / "v8.xlsx"
    fixtures.write_v8_shapes(path)
    key = ("V8.XLSX", "202104")
    scans = reference.scan_workbook(path, CHART)
    history = [r._replace(layout="Skip") if r.sheet == "202104" else r
               for scan in scans for r in scan.rows]
    assert reference.layout_overrides(history)[key] == "Skip"

    second = reference.scan_workbook(path, CHART, overrides={key: "Skip"})
    second_history = [row for scan in second for row in scan.rows]
    skip_lines = [r for r in second_history if r.sheet == "202104"]
    assert len(skip_lines) == 1
    assert skip_lines[0].reason == reference.ACCOUNTANT_SKIP
    assert skip_lines[0].row == 0
    assert reference.layout_overrides(second_history)[key] == "Skip"

    third = reference.scan_workbook(path, CHART,
                                    overrides=reference.layout_overrides(second_history))
    third_lines = [r for r in (row for scan in third for row in scan.rows)
                   if r.sheet == "202104"]
    assert len(third_lines) == 1
    assert third_lines[0].reason == reference.ACCOUNTANT_SKIP


def test_accountant_skip_on_the_first_or_last_row(tmp_path):
    """Round 2c: Skip wins over everything for that sheet, however the rows
    are ordered - typing Skip on the last row and on the first row both work,
    even when other rows pin Vertical."""
    path = tmp_path / "v8.xlsx"
    fixtures.write_v8_shapes(path)
    key = ("V8.XLSX", "202104")
    scans = reference.scan_workbook(path, CHART)
    rows_202104 = [r for scan in scans for r in scan.rows if r.sheet == "202104"]
    others = [r for scan in scans for r in scan.rows if r.sheet != "202104"]

    last = others + rows_202104[:-1] + [rows_202104[-1]._replace(layout="Skip")]
    assert reference.layout_overrides(last)[key] == "Skip"
    first = others + [rows_202104[0]._replace(layout="Skip")] + rows_202104[1:]
    assert reference.layout_overrides(first)[key] == "Skip"

    # Even with a Vertical row pinned beside it, Skip wins.
    mixed = others + rows_202104[:-1] + [rows_202104[-1]._replace(layout="Skip")]
    mixed = [r._replace(layout="Vertical") if r.sheet == "202104" and r.layout != "Skip"
             else r for r in mixed]
    assert reference.layout_overrides(mixed)[key] == "Skip"


def test_accountant_skip_line_set_back_to_vertical_reads_again(tmp_path):
    """Round 2c: changing the ACCOUNTANT_SKIP line's Layout to Vertical
    undoes the skip - the sheet is read again."""
    path = tmp_path / "v8.xlsx"
    fixtures.write_v8_shapes(path)
    key = ("V8.XLSX", "202104")
    scans = reference.scan_workbook(path, CHART, overrides={key: "Skip"})
    history = [r._replace(layout="Vertical") if r.sheet == "202104" else r
               for scan in scans for r in scan.rows]
    assert reference.layout_overrides(history)[key] == "Vertical"


def test_accountant_skip_survives_on_a_left_out_sheet(tmp_path):
    """Round 2d (OCR P1): a Skip on a sheet the scan leaves out (no header
    row) must come back as `skipped by the accountant` on the next scan and
    the one after - not as the R8.7 / no-table scan reason, which would let
    the skip evaporate."""
    path = tmp_path / "debit.xlsx"
    fixtures.write_debit_horizontal(path)
    key = ("DEBIT.XLSX", "DEBIT SHEET")
    scans = reference.scan_workbook(path, CHART, overrides={key: "Skip"})
    history = [row for scan in scans for row in scan.rows]
    skip_lines = [r for r in history if r.sheet == "Debit sheet"]
    assert len(skip_lines) == 1
    assert skip_lines[0].reason == reference.ACCOUNTANT_SKIP
    assert skip_lines[0].row == 0
    assert reference.layout_overrides(history)[key] == "Skip"

    third = reference.scan_workbook(
        path, CHART, overrides=reference.layout_overrides(history))
    third_lines = [r for r in (row for scan in third for row in scan.rows)
                   if r.sheet == "Debit sheet"]
    assert len(third_lines) == 1
    assert third_lines[0].reason == reference.ACCOUNTANT_SKIP


def test_accountant_skip_beats_the_bank_statement_reason(tmp_path):
    """Round 2d: a forced Skip on a bank-statement sheet (R8.6) writes the
    ACCOUNTANT_SKIP line, not the R8.6 reason."""
    path = tmp_path / "bank_export.xlsx"
    fixtures.write_bank_export(path)
    key = ("BANK_EXPORT.XLSX", "TRANSACTIONS")
    scans = reference.scan_workbook(path, CHART, overrides={key: "Skip"})
    rows = [r for scan in scans for r in scan.rows]
    assert len(rows) == 1
    assert rows[0].reason == reference.ACCOUNTANT_SKIP


def test_vba_mirrors_the_hardening_rules():
    source = VBA_HISTORY.read_text(encoding="utf-8")
    for name in ("Private Sub DropCopies(", "Private Function DateKey(",
                 "Private Function FirstPayeeRow(", "Private Sub CollapseIfNothingToLearn(",
                 "Private Function IsAccountHeading(", "Private Function IsBankStatementRow(",
                 "Private Function RowHasBookkeepingHeading(",
                 "Private Function IsBankSideHeading(", "Private Function IsLedgerHeading("):
        assert name in source, name
    assert '"no learnable rows: "' in source
    assert '"all "' in source and '" rows already on "' in source
    assert '" row(s) already on "' in source
    assert reference.BANK_STATEMENT_REASON in source
    assert reference.PAYEE_ONLY_REASON in source
    assert ACCOUNTANT_SKIP_VBA in source
    # Nothing scan-time survives into Finish: no fold/replay state.
    for gone in ("dupCounts", "FoldedFor", "seenKeys", "triagedList"):
        assert gone not in source, gone
    assert "LeftOutText(stats)" in _vba_proc(source, "Private Function FinishText(")
    overrides = _vba_proc(source, "Private Function LayoutOverrides(")
    assert "VERTICAL" in overrides and "HORIZONTAL" in overrides
    assert "ACCOUNTANT_SKIP" in overrides
    # Round 2c: the explicit per-key order - Skip wins over force and pin.
    assert "skipSheets" in overrides and "forceSheets" in overrides \
        and "pinnedSheets" in overrides
    flush = _vba_proc(source, "Private Sub FlushHistoryRows(", ender="\nEnd Sub")
    for column in ("File", "Sheet", "Payee", "Heading", "Code"):
        assert f'RequireCol(lo, "{column}")' in flush, column


ACCOUNTANT_SKIP_VBA = 'ACCOUNTANT_SKIP As String = "skipped by the accountant"'


def test_accountant_can_undo_their_own_skip(tmp_path):
    path = tmp_path / "v8.xlsx"
    fixtures.write_v8_shapes(path)
    key = ("V8.XLSX", "202104")
    scans = reference.scan_workbook(path, CHART, overrides={key: "Skip"})
    history = [r._replace(layout="Vertical") if r.sheet == "202104" else r
               for scan in scans for r in scan.rows]
    assert reference.layout_overrides(history)[key] == "Vertical"


# --- Round 2: bank statements, payee-only sheets, copy wording (R8.6-R10.3) --

def test_bank_export_is_one_row0_line_and_the_override_reads_it(tmp_path):
    """R8.6: the NZ bank export header is a bank statement even though its
    CODE column matches the code-heading word; Layout=Vertical reads it."""
    path = tmp_path / "bank_export.xlsx"
    fixtures.write_bank_export(path)
    scan = _single(path)
    assert scan.layout == "Skip"
    assert _row0_reason(scan) == reference.BANK_STATEMENT_REASON

    sheets = _by_sheet(reference.scan_workbook(path, CHART,
                                               overrides={("BANK_EXPORT.XLSX", "TRANSACTIONS"): "Vertical"}))
    read = sheets["Transactions"]
    assert read.layout == "Vertical"
    candidates = [r for r in read.rows if r.status in ("Ready", "Needs mapping")]
    assert len(candidates) == 5
    # The bank's own CODE column is the code column: every row needs mapping.
    assert all(r.status == "Needs mapping" for r in candidates)


def test_bank_csv_variant_inside_a_macro_workbook_is_skipped(tmp_path):
    """The real-folder shape: five title rows, the bank header at row 6."""
    path = tmp_path / "bank_macro.xlsx"
    fixtures.write_bank_export(path, in_macro_workbook=True)
    scan = _single(path)
    assert scan.layout == "Skip"
    assert _row0_reason(scan) == reference.BANK_STATEMENT_REASON


def test_real_coding_table_with_code_heading_is_not_a_bank_statement(tmp_path):
    """The coding table's header (Date, Paid to, PAID, GST, CODE, MEMO, TAX,
    Client) has no BALANCE and no all-three bank trio: still read Vertical."""
    path = tmp_path / "v8.xlsx"
    fixtures.write_v8_shapes(path)
    sheets = _by_sheet(reference.scan_workbook(path, CHART))
    assert sheets["Coding&Sorting"].layout == "Vertical"


def test_debit_only_horizontal_sheet_gets_the_payee_only_reason(tmp_path):
    """R8.7: a payee heading with only bank-side columns next to it names the
    Horizontal override instead of 'no workpaper table found'. Under the
    override the Debit column is read as an account column (R10.1, round 2b):
    candidate rows land with heading Debit."""
    path = tmp_path / "debit.xlsx"
    fixtures.write_debit_horizontal(path)
    scan = _single(path)
    assert scan.layout == "Skip"
    assert _row0_reason(scan) == reference.PAYEE_ONLY_REASON

    sheets = _by_sheet(reference.scan_workbook(path, CHART,
                                               overrides={("DEBIT.XLSX", "DEBIT SHEET"): "Horizontal"}))
    read = sheets["Debit sheet"]
    assert read.layout == "Horizontal"
    ready = [r for r in read.rows if r.status in ("Ready", "Needs mapping")]
    assert len(ready) == 3
    assert all(r.heading == "Debit" for r in ready)


def test_forced_horizontal_reads_the_paid_column_of_raw(tmp_path):
    """R10.1 (round 2b): a forced Horizontal reads bank-side words as account
    columns. The Raw bank paste gives candidates under PAID; GST, a bookkeeping
    word of the R2.5 list, never does."""
    path = tmp_path / "v8.xlsx"
    fixtures.write_v8_shapes(path)
    sheets = _by_sheet(reference.scan_workbook(path, CHART,
                                               overrides={("V8.XLSX", "RAW"): "Horizontal"}))
    raw = sheets["Raw"]
    assert raw.layout == "Horizontal"
    candidates = [r for r in raw.rows if r.status in ("Ready", "Needs mapping")]
    assert candidates
    assert {r.heading for r in candidates} == {"PAID"}


def test_cashbook_with_balance_is_not_a_bank_statement(tmp_path):
    """R8.6 (round 2b): BALANCE alone does not decide - a cashbook keeps a
    running balance and is read Horizontal with Ready rows."""
    path = tmp_path / "cashbook.xlsx"
    fixtures.write_cashbook(path)
    scan = _single(path)
    assert scan.layout == "Horizontal"
    ready = [r for r in scan.rows if r.status == "Ready"]
    assert len(ready) == 2
    assert {r.heading for r in ready} == {"Motor vehicle"}


def test_title_row_sheet_without_a_bookkeeping_heading_is_not_payee_only(tmp_path):
    """R8.7 (round 2b): 'Name:' next to title columns has no bookkeeping
    heading, so the reason stays 'no workpaper table found'."""
    rows = [["Name:", "Synthetic Client Ltd"], ["Period", 1.0, 2.0, 3.0]]
    scan = reference.scan_sheet(rows, "f.xlsx", "Title", CHART)
    assert scan.layout == "Skip"
    assert _row0_reason(scan) == "no workpaper table found"


def test_sheets_without_a_payee_heading_still_say_no_workpaper_table(tmp_path):
    """R8.7 fires only when a payee heading exists in the first 30 rows."""
    rows = [["Q1", 1.0, 2.0, 3.0], ["Q2", 4.0, 5.0, 6.0]]
    scan = reference.scan_sheet(rows, "f.xlsx", "Totals", CHART)
    assert scan.layout == "Skip"
    assert _row0_reason(scan) == "no workpaper table found"


def test_copy_reasons_use_the_round2_wording(tmp_path):
    """R9.4: a whole copy says where its rows already sit; R10.3 counts the
    new wording as copy sheets in LeftOutText's input."""
    path = tmp_path / "full.xlsx"
    fixtures.write_undated_copies(path)
    sheets = _by_sheet(reference.scan_workbook(path, CHART))
    assert _row0_reason(sheets["Coding copy"]) == "all 2 rows already on Coding"
    assert reference.copy_reason("Coding", 2) == "all 2 rows already on Coding"
    assert reference.partial_copy_reason("Coding", 2) == "2 row(s) already on Coding"

    partial = tmp_path / "partial.xlsx"
    fixtures.write_undated_copies(partial, partial=True)
    copy = _by_sheet(reference.scan_workbook(partial, CHART))["Coding copy"]
    assert _row0_reason(copy) == "2 row(s) already on Coding"


def test_v8_fixture_reasons_under_the_round2_wording(tmp_path):
    """The copy tabs of the v8 workbook under the new R9.4 wording."""
    path = tmp_path / "v8.xlsx"
    fixtures.write_v8_shapes(path)
    sheets = _by_sheet(reference.scan_workbook(path, CHART))
    assert _row0_reason(sheets["paste-Sorted"]) == "all 6 rows already on Coding&Sorting"
    assert _row0_reason(sheets["Coding&Sorting (2)"]) == "all 4 rows already on Coding&Sorting"
    # The bank pastes keep the R8.7 reason; the title-row sheet (round 2b)
    # has no bookkeeping heading beside Name:, so it stays "no workpaper table".
    for name in ("Raw", "1234-5678"):
        assert _row0_reason(sheets[name]) == reference.PAYEE_ONLY_REASON, name
    assert _row0_reason(sheets["GST From IRD"]) == "no workpaper table found"


def test_trailing_empty_rows_are_trimmed_like_excel(tmp_path):
    """I4: formatted-but-empty trailing rows never become a blank-payee line."""
    path = tmp_path / "trailing.xlsx"
    fixtures.write_trailing_blank_rows(path)
    scan = _single(path)
    assert scan.layout == "Vertical"
    assert not any("blank payee" in row.reason for row in scan.rows)
    assert len([r for r in scan.rows if r.status == "Ready"]) == 1


def test_csv_source_is_scanned_with_the_excel_tab_name(tmp_path):
    """I4/I6: the reference model reads .csv like RunScan does, and names the
    sheet with Excel's 31-character tab-name truncation."""
    long_name = "bank export october 2024 final version.csv"
    path = tmp_path / long_name
    fixtures.write_bank_export_csv(path)
    scan = _single(path)
    assert scan.file == long_name
    assert scan.sheet == "bank export october 2024 final vers"[:31]
    assert len(scan.sheet) == 31
    assert scan.layout == "Skip"
    assert _row0_reason(scan) == reference.BANK_STATEMENT_REASON


# --- File identity (R11) ----------------------------------------------------

def _audit(name, token, path):
    return {"Action": "History file",
            "Detail": reference.audit_detail(name, token, path)}


def _finish(files, audit):
    """Mimic FinishHistory on (path, scans) pairs: learn a file whose verdict
    does not suppress it, then record its Audit row. Returns (Uses, Audit)."""
    uses = {}
    new_audit = list(audit)
    for path, scans in files:
        label = Path(path).name
        token = scans[0].rows[0].file_hash if scans and scans[0].rows else ""
        verdict = reference.import_verdict(label, token, str(path), new_audit)
        if verdict in ("identity", "changed", "name-only"):
            continue
        for key, count in reference.learn_uses(scans).items():
            uses[key] = uses.get(key, 0) + count
        new_audit.append(_audit(label, token, str(path)))
    return uses, new_audit


def test_file_identity_uses_the_standard_crc32_and_a_fixed_token(tmp_path):
    path = tmp_path / "vector.bin"
    path.write_bytes(b"123456789")
    assert reference.file_identity(path) == "id=crc32:CBF43926:9"

    empty = tmp_path / "empty.bin"
    empty.write_bytes(b"")
    assert reference.file_identity(empty) == "id=crc32:00000000:0"

    # R11.9: unreadable bytes fall back to an empty token, never an exception.
    assert reference.file_identity(tmp_path / "missing.bin") == ""


def test_import_verdict_classifies_each_case():
    t1 = "id=crc32:11111111:10"
    t2 = "id=crc32:22222222:10"
    row = _audit("old.xlsx", t1, "C:\\A\\old.xlsx")

    # R11.3: a copy under a new name is already imported by identity.
    assert reference.import_verdict("new.xlsx", t1, "C:\\B\\new.xlsx", [row]) == "identity"
    # R11.4: same path, different token, paths compare case-insensitively.
    assert reference.import_verdict("old.xlsx", t2, "c:\\a\\OLD.XLSX", [row]) == "changed"
    # R11.5: same name, different token and path.
    assert reference.import_verdict("old.xlsx", t2, "C:\\B\\old.xlsx", [row]) == "same-name"
    # R11.6: a legacy row with no token.
    legacy = _audit("old.xlsx", "", "")
    assert reference.import_verdict("old.xlsx", t2, "C:\\B\\old.xlsx", [legacy]) == "name-only"
    # Nothing matches.
    assert reference.import_verdict("other.xlsx", t2, "C:\\B\\other.xlsx", [row]) == "none"
    assert reference.import_verdict("old.xlsx", t2, "C:\\B\\old.xlsx", []) == "none"


def test_import_verdict_follows_the_precedence():
    """R11.6: identity > changed > name-only > same-name when several rows
    match one scanned file."""
    t1 = "id=crc32:11111111:10"
    t2 = "id=crc32:22222222:10"
    t3 = "id=crc32:33333333:10"
    t4 = "id=crc32:44444444:10"
    identity = _audit("other.xlsx", t1, "C:\\X\\other.xlsx")
    changed = _audit("f.xlsx", t2, "C:\\A\\f.xlsx")
    legacy = _audit("f.xlsx", "", "")
    same = _audit("f.xlsx", t4, "C:\\B\\f.xlsx")
    rows = [same, legacy, changed, identity]

    assert reference.import_verdict("f.xlsx", t1, "C:\\C\\f.xlsx", rows) == "identity"
    assert reference.import_verdict("f.xlsx", t3, "C:\\A\\f.xlsx", rows) == "changed"
    # Drop the changed row: the legacy name-only row wins over same-name.
    assert reference.import_verdict("f.xlsx", t3, "C:\\C\\f.xlsx", [same, legacy]) == "name-only"
    # Drop the legacy row too: only the same-name file is left.
    assert reference.import_verdict("f.xlsx", t3, "C:\\C\\f.xlsx", [same]) == "same-name"


def test_i2_same_name_in_two_folders_is_learned_twice(tmp_path):
    """Acceptance I2: one template name in two folders, different bytes, both
    learned and Uses grows; a second Finish re-learns neither."""
    name = "GST WORK SHEET 20240331 MACRO V12.xlsx"
    first = tmp_path / "2024 04 to 09"
    second = tmp_path / "2024 10 to 03"
    first.mkdir()
    second.mkdir()
    path_a = first / name
    path_b = second / name
    fixtures.write_horizontal(path_a)
    fixtures.write_vertical(path_b)

    scans_a = reference.scan_workbook(path_a, CHART)
    scans_b = reference.scan_workbook(path_b, CHART)
    token_a = scans_a[0].rows[0].file_hash
    token_b = scans_b[0].rows[0].file_hash
    assert token_a and token_b and token_a != token_b

    uses_a, audit = _finish([(path_a, scans_a)], [])
    assert sum(uses_a.values()) > 0
    assert reference.import_verdict(name, token_b, str(path_b), audit) == "same-name"

    uses_b, audit = _finish([(path_b, scans_b)], audit)
    assert sum(uses_b.values()) > 0
    assert len(audit) == 2

    # Scan + Finish again: both are identity matches now, so Uses is unchanged.
    uses_again, audit_again = _finish([(path_a, scans_a), (path_b, scans_b)], audit)
    assert uses_again == {}
    assert audit_again == audit
    for key, count in uses_a.items():
        assert count > 0


def test_same_path_resaved_is_changed_and_not_relearned(tmp_path):
    """R11.4: re-saving a file changes its bytes but not its path, so it is
    reported changed and not learned again."""
    path = tmp_path / "reports.xlsx"
    fixtures.write_vertical(path)
    scans_one = reference.scan_workbook(path, CHART)
    token_one = scans_one[0].rows[0].file_hash
    uses_one, audit = _finish([(path, scans_one)], [])
    assert sum(uses_one.values()) > 0

    wb = load_workbook(path)
    try:
        wb.active["C2"] = -96.0          # an accountant re-saved the file
        wb.save(path)
    finally:
        wb.close()

    scans_two = reference.scan_workbook(path, CHART)
    token_two = scans_two[0].rows[0].file_hash
    assert token_two != token_one
    assert reference.import_verdict(path.name, token_two, str(path), audit) == "changed"
    uses_two, audit_two = _finish([(path, scans_two)], audit)
    assert uses_two == {}
    assert audit_two == audit


def test_260_character_path_keeps_its_token_in_the_500_char_detail():
    """R11.2: the token sits before the path, so Detail truncation cannot
    reach it even at MAX_PATH."""
    token = "id=crc32:CBF43926:9"
    long_path = "C:\\" + ("a" * 250) + "\\f.xlsx"
    assert len(long_path) >= 260
    detail = reference.audit_detail("f.xlsx", token, long_path,
                                    "Sheet1 Vertical", 3, 0,
                                    " | skipped 1 (total row 1)")
    stored = detail[:500]
    assert token in stored
    name, parsed_token, _path = reference.parse_audit_detail(stored)
    assert name == "f.xlsx"
    assert parsed_token == token


def test_vba_writes_the_three_reimport_summary_lines():
    source = VBA_HISTORY.read_text(encoding="utf-8")
    finish = _vba_proc(source, "Private Function FinishText(")
    assert ("file(s) changed since they were imported - delete their Audit row "
            "to learn them again.") in finish
    assert ("file(s) share a name with an earlier import but are different files "
            "(their codes were learned).") in finish
    assert ("file(s) matched by name only - an older import; delete its Audit row "
            "to learn it.") in finish


def test_vba_identity_and_open_mode_follow_the_spec():
    source = VBA_HISTORY.read_text(encoding="utf-8")
    verdict = _vba_proc(source, "Private Function ImportVerdict(")
    # R11.3: the token is checked on every row before the name is compared.
    assert verdict.index("rowToken = token") < verdict.index(
        "StrComp(Trim$(namePart), fileLabel")
    identity = _vba_proc(source, "Private Function FileIdentity(")
    # R11.7: a read-only shared open, before any workbook work.
    assert "For Binary Access Read Shared" in identity
