"""Excel parity: the real macros vs the reference model, on every fixture.

Opt-in and skipped unless the environment has Excel: set ``GSTW_EXCEL_PARITY=1``
and run ``python -m pytest -q tests/test_excel_parity.py`` on a Windows machine
with win32com and Excel. Everything happens in a temp folder - the workbook is
built there, the VBA modules are copied there with ``MsgBox`` swapped for a
logger, and the Excel process (whose PID the test prints) is always quit in
``finally``. If Excel hangs, kill only the printed PID.

Asserted here, on the real VBA:

* ``tblHistory`` equals the reference model row for row after a first scan;
* Row-0 Layout overrides change what the next scan reads;
* an accountant's Skip sticks on a third scan;
* a wholly copied sheet is one Row-0 line and adds no ``Uses``;
* the Finish summary carries the ``Left out:`` line.
"""

import gc
import importlib.util
import os
import re
import shutil
import sys
import tempfile
from pathlib import Path

import pytest

from gst_workpaper import builder, kit

ROOT = Path(__file__).resolve().parent.parent

pytestmark = pytest.mark.skipif(
    os.environ.get("GSTW_EXCEL_PARITY") != "1" or sys.platform != "win32",
    reason="opt-in Excel parity: needs GSTW_EXCEL_PARITY=1 on win32 with Excel",
)

pytest.importorskip("win32com.client")


def _load(name):
    spec = importlib.util.spec_from_file_location(name, ROOT / "tests" / f"{name}.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


CHART = tuple((row[0], row[1]) for row in builder.DEFAULT_COA)


@pytest.fixture(scope="module")
def parity(tmp_path_factory):
    """Build the xlsm and the fixture folder once; quit Excel at the end."""
    ref = _load("history_reference")
    fx = _load("fixtures_history")

    root = Path(tempfile.mkdtemp(prefix="gstw-parity-"))
    vba = root / "vba"
    shutil.copytree(kit.VBA_DIR, vba)
    for path in vba.glob("*.*"):
        text = path.read_text(encoding="utf-8")
        text = re.sub(r"\bMsgBox\b", "QuietBox", text)
        if path.name == "modGSTW_UI.bas":
            text = text.replace("Option Explicit", "Option Explicit\nPublic gLastSummary As String", 1)
            text = text.rstrip() + (
                "\n\nPublic Function QuietBox(ByVal prompt As String, Optional ByVal buttons As Long = 0, "
                "Optional ByVal title As String = \"\") As Long\n"
                "    gLastSummary = gLastSummary & \"[\" & title & \"] \" & prompt & vbLf\n"
                "    QuietBox = 1\nEnd Function\n\n"
                "Public Function TakeSummary() As String\n    TakeSummary = gLastSummary\n"
                "    gLastSummary = \"\"\nEnd Function\n"
            )
        path.write_text(text, encoding="utf-8")
    kit.VBA_DIR = vba
    try:
        xlsm = kit.try_build_xlsm(builder.build_workbook(root / "parity.xlsx"), root / "parity.xlsm")
    finally:
        kit.VBA_DIR = ROOT / "gst_workpaper" / "vba"
    if xlsm is None:
        pytest.fail("could not build the xlsm (Excel or VBProject trust unavailable)")

    src = root / "old"
    src.mkdir()
    fx.write_v8_shapes(src / "v8.xlsx")
    fx.write_split_heavy(src / "split.xlsx")
    fx.write_undated_copies(src / "full.xlsx")
    fx.write_undated_copies(src / "partial.xlsx", partial=True)
    fx.write_horizontal(src / "history_horizontal.xlsx")
    fx.write_vertical(src / "history_vertical.xlsx")
    fx.write_bank_export(src / "bank_export.xlsx")
    fx.write_bank_export(src / "bank_macro.xlsx", in_macro_workbook=True)
    fx.write_debit_horizontal(src / "debit.xlsx")
    fx.write_trailing_blank_rows(src / "trailing.xlsx")
    fx.write_bank_export_csv(src / "bank export october 2024 final version.csv")

    # Uses fixture: three SPARK rows on one tab, the same three pasted again.
    import datetime as dt

    from openpyxl import Workbook

    uses_src = root / "uses"
    uses_src.mkdir()
    wb = Workbook()
    coding = wb.active
    coding.title = "Coding"
    rows = [(dt.date(2023, 4, 3), "SPARK NZ BROADBAND", -95.0, "450"),
            (dt.date(2023, 5, 3), "SPARK NZ BROADBAND", -95.0, "450"),
            (dt.date(2023, 6, 3), "SPARK NZ BROADBAND", -95.0, "450"),
            (dt.date(2023, 4, 9), "Z ENERGY 1234 AUCKLAND", -80.0, "390")]
    coding.append(["Date", "Description", "Amount", "Code"])
    for row in rows:
        coding.append(list(row))
    paste = wb.create_sheet("paste-Sorted")
    paste.append(["Date", "Description", "Amount", "Code"])
    for row in sorted(rows, key=lambda r: r[1]):
        paste.append(list(row))
    wb.save(uses_src / "uses.xlsx")

    excel = None
    book = None
    import win32com.client
    import win32process

    excel = win32com.client.DispatchEx("Excel.Application")

    pid = win32process.GetWindowThreadProcessId(excel.Hwnd)[1]
    print(f"\nExcel PID: {pid}", flush=True)
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.AutomationSecurity = 1
    try:
        book = excel.Workbooks.Open(str(xlsm))
        yield root, src, uses_src, ref, fx, excel, book
    finally:
        if book is not None:
            try:
                book.Close(SaveChanges=False)
            except Exception:
                pass
        book = None
        gc.collect()
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
        excel = None
        gc.collect()


def _table(book, name):
    for sheet in book.Worksheets:
        for table in sheet.ListObjects:
            if table.Name == name:
                return table
    return None


def _vba_history(book):
    table = _table(book, "tblHistory")
    if table.DataBodyRange is None:
        return []
    heads = [column.Name for column in table.ListColumns]

    def text(value):
        if value is None:
            return ""
        if isinstance(value, float) and value.is_integer():
            return str(int(value))
        return str(value)

    return [
        tuple(text(cell) for cell in
              (row[0], row[1], row[2], row[3], row[4], row[5], row[6], row[7], row[8], row[9]))
        for row in table.DataBodyRange.Value
    ]


def _reference_rows(folder, ref, overrides=None):
    rows = []
    for path in sorted(Path(folder).iterdir()):
        if path.suffix.lower() not in (".xlsx", ".xlsm", ".xls", ".csv"):
            continue
        if path.name.startswith("~$"):
            continue
        for scan in ref.scan_workbook(path, CHART, overrides=overrides):
            rows.extend(scan.rows)
    return rows


def _normalise(rows):
    out = []
    for row in rows:
        if hasattr(row, "_asdict"):
            row = tuple(row)
        out.append(tuple(str(cell) if index != 2 else int(cell or 0)
                         for index, cell in enumerate(row)))
    return sorted(out)


def _run(book, folder):
    book.Application.Run("'" + book.Name + "'!modGSTW_History.RunScan", str(folder))


def test_parity_scan_overrides_and_summary(parity):
    root, src, uses_src, ref, fx, excel, book = parity

    # --- first scan: tblHistory equals the reference model row for row -----
    _run(book, src)
    vba_rows = _normalise(_vba_history(book))
    ref_rows = _normalise(_reference_rows(src, ref))
    assert vba_rows, "the scan wrote nothing"
    assert vba_rows == ref_rows

    # --- accountant edits: overrides on the Row-0 lines --------------------
    table = _table(book, "tblHistory")
    heads = [column.Name for column in table.ListColumns]
    column = {head: heads.index(head) + 1 for head in heads}
    excel.EnableEvents = False
    for i in range(1, table.ListRows.Count + 1):
        def cell(name, i=i):
            return table.DataBodyRange.Cells(i, column[name])

        # File/Sheet come back as text: FlushHistoryRows writes those columns
        # with NumberFormat "@" (round 2b), so "202104" is "202104" again.
        file_name, sheet_name, row_number = (str(cell("File").Value or ""),
                                             str(cell("Sheet").Value or ""),
                                             int(cell("Row").Value or 0))
        if file_name == "v8.xlsx" and sheet_name == "Raw" and row_number == 0:
            cell("Layout").Value = "Horizontal"
        if file_name == "bank_export.xlsx" and row_number == 0:
            cell("Layout").Value = "Vertical"
        if file_name == "debit.xlsx" and row_number == 0:
            cell("Layout").Value = "Horizontal"
        if file_name == "v8.xlsx" and sheet_name == "202104":
            # The way an accountant skips a read sheet (round 2c): type Skip
            # into the Layout of one of its rows. Skip wins for the sheet.
            if row_number > 0:
                cell("Layout").Value = "Skip"
    excel.EnableEvents = True

    def history_rows_of(tbl):
        rows = []
        for row in tbl.DataBodyRange.Value:
            if row[0] is None:
                continue
            rows.append(ref.HistoryRow(
                str(row[0] or ""), str(row[1] or ""), int(row[2] or 0),
                *[str(v) if v is not None else "" for v in row[3:]],
            ))
        return rows

    overrides = ref.layout_overrides(history_rows_of(table))
    assert overrides.get(("V8.XLSX", "RAW")) == "Horizontal"
    assert overrides.get(("BANK_EXPORT.XLSX", "TRANSACTIONS")) == "Vertical"
    assert overrides.get(("DEBIT.XLSX", "DEBIT SHEET")) == "Horizontal"
    assert overrides.get(("V8.XLSX", "202104")) == "Skip"

    # --- second scan: overrides are applied, reference agrees --------------
    _run(book, src)
    second = _normalise(_vba_history(book))
    assert second == _normalise(_reference_rows(src, ref, overrides=overrides))
    raw_layouts = {row[3] for row in second if row[0] == "v8.xlsx" and row[1] == "Raw"}
    assert "Horizontal" in raw_layouts
    # What the third scan reads is the LayoutOverrides of this table.
    overrides_2 = ref.layout_overrides(history_rows_of(table))
    assert overrides_2.get(("V8.XLSX", "202104")) == "Skip"

    # --- third scan: equals the second row for row (R10.1a: a forced layout
    # --- survives; the accountant's Skip sticks) ---------------------------
    _run(book, src)
    third = _normalise(_vba_history(book))
    assert third == second
    skip_reasons = {row[8] for row in third if row[1] == "202104"}
    assert "skipped by the accountant" in skip_reasons

    # --- fourth scan: the accountant skips a LEFT-OUT sheet (round 2d) -----
    # The debit sheet is left out again (detection finds no header row); the
    # accountant types Skip into one of its rows. The next scan must write the
    # ACCOUNTANT_SKIP line, not a scan reason - round 2d's OCR P1 - and the
    # skip must survive the scan after it.
    table = _table(book, "tblHistory")
    heads = [c.Name for c in table.ListColumns]
    col = {head: heads.index(head) + 1 for head in heads}
    excel.EnableEvents = False
    for i in range(1, table.ListRows.Count + 1):
        f = str(table.DataBodyRange.Cells(i, col["File"]).Value or "")
        s = str(table.DataBodyRange.Cells(i, col["Sheet"]).Value or "")
        r = int(table.DataBodyRange.Cells(i, col["Row"]).Value or 0)
        if f == "debit.xlsx" and s == "Debit sheet" and r > 0:
            table.DataBodyRange.Cells(i, col["Layout"]).Value = "Skip"
    excel.EnableEvents = True
    overrides_3 = ref.layout_overrides(history_rows_of(table))
    assert overrides_3.get(("DEBIT.XLSX", "DEBIT SHEET")) == "Skip"
    _run(book, src)
    fourth = _normalise(_vba_history(book))
    assert fourth == _normalise(_reference_rows(src, ref, overrides=overrides_3))
    debit_lines = [row for row in fourth if row[0] == "debit.xlsx" and row[1] == "Debit sheet"]
    assert len(debit_lines) == 1
    assert debit_lines[0][8] == "skipped by the accountant"
    # A fifth scan: the skip sticks (LayoutOverrides reads the ACCOUNTANT_SKIP
    # Row-0 line back even though detection still finds no header).
    overrides_4 = ref.layout_overrides(history_rows_of(table))
    assert overrides_4.get(("DEBIT.XLSX", "DEBIT SHEET")) == "Skip"
    _run(book, src)
    fifth = _normalise(_vba_history(book))
    assert fifth == fourth

    # --- Uses: a wholly copied sheet adds no use; Finish summary line ------
    _run(book, uses_src)
    summary = book.Application.Run("'" + book.Name + "'!modGSTW_UI.TakeSummary")
    memory = _table(book, "tblMemory")
    uses = {}
    mem_heads = [c.Name for c in memory.ListColumns]
    for row in memory.DataBodyRange.Value:
        record = dict(zip(mem_heads, row))
        if record.get("Source") == "History":
            uses[(str(record.get("Key") or ""), str(record.get("Code") or ""))] = \
                int(record.get("Uses") or 0)
    spark = [v for (key, code), v in uses.items()
             if "SPARK" in key.upper() and code == "450"]
    assert spark == [3], uses
    assert "Left out: 1 copy sheet(s)" in summary


def _run_macro(book, macro, *args):
    return book.Application.Run("'" + book.Name + "'!" + macro, *args)


def _write_ready_vertical(path, rows):
    """A fully coded vertical sheet: every code is in the chart, so RunScan
    auto-finishes without asking for a mapping."""
    import datetime as dt

    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.title = "Coding"
    ws.append(["Date", "Description", "Amount", "Code"])
    for date, memo, amount, code in rows:
        ws.append([dt.date.fromisoformat(date), memo, amount, code])
    wb.save(path)


def _history_uses(book):
    memory = _table(book, "tblMemory")
    if memory is None or memory.DataBodyRange is None:
        return 0
    heads = [c.Name for c in memory.ListColumns]
    total = 0
    for row in memory.DataBodyRange.Value:
        record = dict(zip(heads, row))
        if record.get("Source") == "History":
            total += int(record.get("Uses") or 0)
    return total


def test_file_identity_matches_python_and_is_fast(parity, tmp_path):
    """R11.1, R11.7, R11.11: the real VBA token equals the Python token on a
    fixture and on a ~5 MB file, and FileIdentity is timed under 2 s."""
    import time
    root, src, uses_src, ref, fx, excel, book = parity

    fixture = src / "history_vertical.xlsx"
    assert _run_macro(book, "modGSTW_History.FileIdentity", str(fixture)) == \
        ref.file_identity(fixture)

    big = tmp_path / "big.bin"
    big.write_bytes(b"A" * (5 * 1024 * 1024))
    start = time.perf_counter()
    vba_token = _run_macro(book, "modGSTW_History.FileIdentity", str(big))
    elapsed = time.perf_counter() - start
    assert vba_token == ref.file_identity(big)
    assert elapsed < 2.0, f"FileIdentity on 5 MB took {elapsed:.3f}s"
    print(f"\nFileIdentity 5 MB: {elapsed:.3f}s", flush=True)


def test_i2_two_folders_same_name_learn_both_and_do_not_double_uses(parity, tmp_path):
    """R11.3-R11.5, R11.10, Acceptance I2: one name in two folders, different
    bytes, both learned; the summary says the name is shared; a second Finish
    on the same folder does not double Uses."""
    root, src, uses_src, ref, fx, excel, book = parity
    name = "GST WORK SHEET twin fixture.xlsx"
    first = tmp_path / "i2" / "2024 04 to 09"
    second = tmp_path / "i2" / "2024 10 to 03"
    first.mkdir(parents=True)
    second.mkdir(parents=True)
    path_a = first / name
    path_b = second / name
    _write_ready_vertical(path_a, [("2023-04-03", "TWIN VENDOR ONE", -95.0, "450")])
    _write_ready_vertical(path_b, [("2023-10-03", "TWIN VENDOR TWO", -88.0, "390")])
    assert ref.file_identity(path_a) != ref.file_identity(path_b)

    uses_before = _history_uses(book)
    _run(book, first)
    after_first = excel.Run("'" + book.Name + "'!modGSTW_UI.TakeSummary")
    uses_after_first = _history_uses(book)
    assert uses_after_first > uses_before
    assert "already imported" not in after_first

    _run(book, second)
    after_second = excel.Run("'" + book.Name + "'!modGSTW_UI.TakeSummary")
    uses_after_second = _history_uses(book)
    assert uses_after_second > uses_after_first          # the second file learned
    assert "share a name with an earlier import" in after_second

    _run(book, second)                                  # Scan + Finish again
    after_third = excel.Run("'" + book.Name + "'!modGSTW_UI.TakeSummary")
    assert _history_uses(book) == uses_after_second      # R11.10: Uses unchanged
    assert "already imported" in after_third
    assert "share a name with an earlier import" not in after_third
    assert "changed since they were imported" not in after_third
