"""Regression tests for the PM review of hoppi/t4-finish.

Each test names the defect it guards. Where the behaviour lives in VBA (which
cannot run on Linux) the test pins the shape of the fix in the source; where it
lives in the generated workbook it checks the built file itself.
"""

import re

import pytest
from openpyxl import load_workbook

from gst_workpaper import builder, kit

VBA = kit.VBA_DIR


def _src(name: str) -> str:
    return (VBA / name).read_text(encoding="utf-8")


def _proc(text: str, start: str) -> str:
    i = text.index(start)
    j = text.index("\nEnd ", i)
    return text[i:j]


@pytest.fixture(scope="module")
def workbook(tmp_path_factory):
    path = builder.build_workbook(tmp_path_factory.mktemp("wb") / "workpaper.xlsx")
    return load_workbook(path)


# --- History --------------------------------------------------------------

def test_refresh_choices_writes_only_the_hidden_helper_columns():
    """RefreshChoices used to write column K rows 5-400, on top of tblHeaderMap
    (which starts at K8), wiping its header and Heading cells."""
    text = _src("modGSTW_History.bas")
    body = _proc(text, "Private Sub RefreshChoices()")
    assert ", 11)" not in body
    assert "CHOICE_LABEL_COL" in body and "CHOICE_CODE_COL" in body
    assert f"CHOICE_CODE_COL As Long = {builder.HEADER_MAP_HELPER_COL}" in text
    assert f"CHOICE_LABEL_COL As Long = {builder.HEADER_MAP_LABEL_COL}" in text
    assert f'CHOICE_NAME As String = "{builder.HEADER_MAP_CODES}"' in text
    assert "ThisWorkbook.Names(CHOICE_NAME).RefersTo" in body


def test_helper_columns_sit_outside_every_history_table(workbook):
    ws = workbook[builder.HISTORY]
    helper_cols = {builder.HEADER_MAP_HELPER_COL, builder.HEADER_MAP_LABEL_COL}
    from openpyxl.utils.cell import range_boundaries
    for table in ws.tables.values():
        min_col, _, max_col, _ = range_boundaries(table.ref)
        assert not any(min_col <= c <= max_col for c in helper_cols), table.name


def test_mapping_list_is_built_before_events_come_back_on():
    body = _proc(_src("modGSTW_History.bas"), "Private Sub RunScan(")
    assert body.index("inMappingApply = True") < body.index("BuildMappingList")
    assert body.index("BuildMappingList") < body.index("RestoreApp")


def test_scan_never_closes_a_workbook_the_user_has_open():
    text = _src("modGSTW_History.bas")
    body = _proc(text, "Private Sub ScanFile(")
    assert body.index("IsOpenWorkbook(path)") < body.index("Workbooks.Open(")
    assert "Private Function IsOpenWorkbook(" in text


def test_scan_trims_formatted_but_empty_rows():
    text = _src("modGSTW_History.bas")
    body = _proc(text, "Private Sub ScanSheet(")
    assert "LastValueRow(ws, lastRow, lastCol)" in body
    assert "SearchDirection:=xlPrevious" in text


def test_cell_text_survives_error_cells():
    text = _src("modGSTW_Table.bas")
    body = _proc(text, "Public Function CellText(")
    assert "SafeText(" in body
    assert "& \"\"" not in body
    assert "If IsError(v) Then Exit Function" in text


# --- Engine ---------------------------------------------------------------

def test_in_workbook_memory_learns_only_settled_rows():
    body = _proc(_src("modGSTW_Rules.bas"), "Private Function BuildMemory(")
    assert 'CellText(coding, i, "Status") = "Coded"' in body


def test_error_text_is_read_before_busy_end_resets_err():
    text = _src("modGSTW_Main.bas")
    assert "Private failText As String" in text
    for handler in re.findall(r"Fail:\r?\n(.*?)End Sub", text, re.S):
        assert "failText = Err.Description" in handler
        if "\n    BusyEnd" in handler:
            assert handler.index("failText = Err.Description") < handler.index("\n    BusyEnd")
        assert "Err.Description" not in handler.split("failText = Err.Description", 1)[1]


def test_headerless_file_keeps_its_first_line():
    assert "firstDataRow = IIf(hasHeader, headerRow + 1, 0)" in _src("modGSTW_Import.bas")


def test_signed_debit_column_cannot_flip_the_sign():
    text = _src("modGSTW_Import.bas")
    assert "Abs(ParseAmount(FieldAt(fields, colCredit))) - Abs(ParseAmount(FieldAt(fields, colDebit)))" in text


def test_percentage_confidence_is_not_rounded_up_to_certain():
    body = _proc(_src("modGSTW_LLM.bas"), "Private Function ConfidenceValue(")
    assert "value / 100" in body
    assert "value = 1" not in body


# --- GST101 boxes ---------------------------------------------------------

_CELL_LIKE = re.compile(r"(?<![A-Za-z0-9_\[\]'!.])([A-Za-z]{1,3})(\d{1,7})(?![A-Za-z0-9_(\[])")


def _is_cell_address(token: str) -> bool:
    m = re.fullmatch(r"([A-Za-z]{1,3})(\d{1,7})", token)
    if not m:
        return False
    col = 0
    for ch in m.group(1).upper():
        col = col * 26 + (ord(ch) - 64)
    return col <= 16384 and 1 <= int(m.group(2)) <= 1048576


def test_no_formula_uses_a_defined_name_that_is_also_a_cell_address(workbook):
    """Found in real Excel on 2026-12-05: =Box8+Box9 was read as cells BOX8 and
    BOX9, so Box 10, 14 and 15 were always 0 and the Box 15 check passed 0 = 0."""
    cell_like_names = {n for n in workbook.defined_names if _is_cell_address(n)}
    assert {"Box8", "Box10", "Box15"} <= cell_like_names  # the contract names stay
    for ws in workbook.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                v = cell.value
                if isinstance(v, str) and v.startswith("="):
                    for name in cell_like_names:
                        assert not re.search(rf"(?<![A-Za-z0-9_]){name}(?![A-Za-z0-9_])", v), \
                            f"{ws.title}!{cell.coordinate} uses {name}: {v}"


def test_gst101_alias_points_at_the_same_cells_as_the_box_names(workbook):
    for box in (5, 6, 8, 9, 10, 11, 12, 13, 14, 15):
        assert workbook.defined_names[f"Box{box}"].attr_text == \
            workbook.defined_names[f"{builder.BOX_ALIAS}{box}"].attr_text
        assert not _is_cell_address(f"{builder.BOX_ALIAS}{box}")


# --- Workbook UX ----------------------------------------------------------

def test_check_one_fails_when_a_code_is_cleared(workbook):
    ws = workbook[builder.CHECKS]
    formula = ws["B5"].value
    assert ws["A5"].value == "Every bank row has been coded"
    assert 'tblCoding[Code],""' in formula


def test_checks_and_statuses_are_coloured(workbook):
    def ranges(ws):
        return [str(r.sqref) for r in ws.conditional_formatting]

    assert any(r.startswith("B5") for r in ranges(workbook[builder.CHECKS]))
    status = builder.get_column_letter(builder.CODING_COLS.index("Status") + 1)
    assert any(r.startswith(f"{status}5") for r in ranges(workbook[builder.CODING]))


def test_code_dropdown_warns_on_a_code_outside_the_chart(workbook):
    ws = workbook[builder.CODING]
    code = builder.get_column_letter(builder.CODING_COLS.index("Code") + 1)
    dvs = [dv for dv in ws.data_validations.dataValidation if str(dv.sqref).startswith(f"{code}5")]
    assert dvs and dvs[0].showErrorMessage and dvs[0].errorStyle == "warning"


def test_home_always_says_what_to_do_next(workbook):
    ws = workbook[builder.HOME]
    assert ws["B8"].value == "Next step"
    formula = ws["C8"].value
    for needle in ("Setup", "Import bank file", "KPI_Uncoded", "KPI_Review", "Checks", "clear the API key"):
        assert needle in formula
    assert "Enable Content" in ws["B11"].value


def test_ai_prompt_says_what_leaves_the_machine():
    text = _src("modGSTW_Main.bas")
    assert text.count("sent over") + text.count("go over the internet") >= 2
    # Run all shows the rules result on its own before asking, so Yes only means send.
    body = _proc(text, "Public Sub GSTW_RunAll()")
    assert body.index('ShowSummary "Coding with rules done", result') < body.index("If Confirm(")


# --- Appearance ------------------------------------------------------------

def test_button_colour_is_a_setup_choice_the_vba_understands(workbook):
    ref = workbook.defined_names["Cfg_ButtonColour"].attr_text
    assert ref.startswith("'Setup'!")
    cell = workbook["Setup"][ref.split("!")[1].replace("$", "")]
    assert cell.value in builder.BUTTON_COLOURS
    ui = _src("modGSTW_UI.bas")
    body = _proc(ui, "Public Function ButtonColour(")
    for name in builder.BUTTON_COLOURS:
        assert f'Case "{name.lower()}"' in body or f'"{name.lower()}":' in body or f'"{name.lower()}"' in body
    assert 'Like "[0-9A-Fa-f]' in body  # any #RRGGBB
    assert "shp.Fill.ForeColor.RGB = ButtonColour()" in ui
    # Changing the cell redraws the buttons at once.
    this = _src("ThisWorkbook.cls")
    assert 'Names("Cfg_ButtonColour")' in this and "EnsureButtons SHEET_HISTORY" in this


def test_scan_never_runs_the_old_workbooks_macros():
    body = _proc(_src("modGSTW_History.bas"), "Private Sub ScanFile(")
    assert body.index("Application.AutomationSecurity = 3") < body.index("Workbooks.Open(")


def test_scan_counts_blank_payee_rows_instead_of_listing_them():
    text = _src("modGSTW_History.bas")
    code = "\n".join(l for l in text.splitlines() if not l.lstrip().startswith("'"))
    assert '"payee is blank"' not in code
    assert "NoteBlankRows" in _proc(text, "Private Sub ReadVertical(")
    assert "NoteBlankRows" in _proc(text, "Private Sub ReadHorizontal(")
    # The row block is passed by reference: ByVal copied 150k cells per call.
    assert "ByVal block As Variant" not in text


# --- A code outside this chart is never used blind --------------------------

def test_learned_code_outside_the_chart_leaves_the_row_uncoded():
    body = _proc(_src("modGSTW_Rules.bas"), "Public Function AutoCode(")
    guard = body.index("If Not chart.Exists(suggestion) Then")
    assert guard < body.index("SetCodeText coding, i, suggestion")
    assert "is not in this workbook's chart" in body


def test_header_map_code_outside_the_chart_is_asked_again():
    body = _proc(_src("modGSTW_History.bas"), "Public Function ResolveHeading(")
    assert "chartCodes.Exists(CStr(headerMap(norm)))" in body
    assert body.index("EnsureChartIndex") < body.index("chartCodes.Exists(CStr(headerMap(norm)))")


def test_llm_sends_each_payee_once_and_applies_the_answer_to_the_group():
    body = _proc(_src("modGSTW_LLM.bas"), "Public Function CodeWithLLM(")
    # grouping uses the one signature function, never a second matcher
    assert "MemoSignature(CellText(coding, pending(i), \"Memo\"))" in body
    assert body.index("groups.Add groupKey") < body.index("RowsPrompt(")
    assert "For Each member In groups(" in body
    assert "Same payee as " in body
