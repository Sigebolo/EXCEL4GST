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
    assert _vba_list_words(source, "Private Function IsBookkeepingHeading(") == \
        set(reference.BOOKKEEPING_HEADING_WORDS)
    assert _vba_list_words(source, "Private Function IsTotalRow(") == \
        set(reference.TOTAL_ROW_WORDS)
