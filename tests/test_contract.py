"""Excel+VBA GST workpaper kit (issue #1119).

The macros cannot be executed on Linux, so these tests pin the contract the
VBA depends on: sheets, tables, named cells, table-driven formulas, and a kit
that never ships an API key. Any drift here breaks the macros, not just a test.
"""

import re
import zipfile

import pytest
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string

from gst_workpaper import builder, kit

CLIENT = {"name": "Acme Ltd", "gst_number": "123-456-789"}
PERIOD = ("2025-04-01", "2025-06-30")


@pytest.fixture
def workbook(tmp_path):
    path = builder.build_workbook(
        tmp_path / "workpaper.xlsx", client=CLIENT, period=PERIOD
    )
    return load_workbook(path)


def test_workbook_has_the_sheets_the_macros_expect(workbook):
    assert workbook.sheetnames == list(builder.SHEETS)
    assert workbook[builder.HOME]["B3"].value == "=Cfg_ClientName"


def test_tables_are_named_and_present(workbook):
    expected = {
        builder.COA: "tblCOA",
        builder.BANK: "tblTx",
        builder.CODING: "tblCoding",
        builder.CHECKS: "tblChecks",
        builder.MEMORY: "tblMemory",
        builder.LLMLOG: "tblLLMLog",
        builder.AUDIT: "tblAudit",
    }
    for sheet_name, table_name in expected.items():
        tables = {table.name for table in workbook[sheet_name].tables.values()}
        assert table_name in tables, f"{table_name} missing from {sheet_name}"


def test_config_names_and_boxes_are_defined(workbook):
    names = set(workbook.defined_names.keys())
    required = {
        "Cfg_ClientName", "Cfg_GSTNumber", "Cfg_PeriodStart", "Cfg_PeriodEnd",
        "Cfg_GSTRate", "Cfg_LLMEndpoint", "Cfg_LLMModel", "Cfg_LLMKey",
        "Cfg_LLMBatch", "Cfg_MaxRows", "Cfg_MinConfidence", "Cfg_Temperature",
        "Box5", "Box6", "Box8", "Box9", "Box10", "Box11", "Box12", "Box13",
        "Box14", "Box15", "KPI_Imported", "KPI_Coded", "KPI_Review",
        "KPI_Uncoded", "KPI_Box15", "KPI_ChecksFailed",
    }
    assert required <= names


def _named_cell(workbook, name):
    sheet, cell = workbook.defined_names[name].attr_text.split("!")
    return workbook[sheet.strip("'")][cell.replace("$", "")]


def test_client_and_period_land_in_their_named_cells(workbook):
    assert _named_cell(workbook, "Cfg_ClientName").value == CLIENT["name"]
    assert _named_cell(workbook, "Cfg_GSTNumber").value == CLIENT["gst_number"]
    assert _named_cell(workbook, "Cfg_PeriodStart").value.date().isoformat() == PERIOD[0]
    assert _named_cell(workbook, "Cfg_PeriodEnd").value.date().isoformat() == PERIOD[1]


def test_each_setup_value_sits_beside_its_label(workbook):
    """A value one row off its label puts the GST number in the client name cell."""
    setup = workbook[builder.SETUP]
    labelled = (
        ("Cfg_ClientName", "Client name"),
        ("Cfg_GSTNumber", "GST number"),
        ("Cfg_PeriodStart", "Period start"),
        ("Cfg_PeriodEnd", "Period end"),
        ("Cfg_OpeningBalance", "Opening bank balance"),
        ("Cfg_LLMKey", "API key"),
    )
    for name, label in labelled:
        cell = _named_cell(workbook, name)
        assert setup.cell(row=cell.row, column=cell.column - 1).value == label, name


def test_download_starts_without_an_api_key(workbook):
    # The key row is named, so find it instead of hard-coding a cell here.
    key_ref = workbook.defined_names["Cfg_LLMKey"].attr_text
    assert key_ref.startswith("'Setup'!")
    assert workbook[builder.SETUP][key_ref.split("!")[1].replace("$", "")].value in (None, "")


def test_gst_is_driven_by_the_chart_not_typed(workbook):
    coding_gst = workbook[builder.CODING]["J5"].value
    assert "tblCOA" in workbook[builder.CODING]["F5"].value
    assert "Cfg_GSTRate" in coding_gst
    assert "Standard 50%" in coding_gst

    # Box formulas reference the tables, never a fixed range.
    return_sheet = workbook[builder.RETURN]

    def box_formula(name):
        ref = workbook.defined_names[name].attr_text.split("!")[1].replace("$", "")
        return return_sheet[ref].value

    assert "tblCoding[Amount]" in box_formula("Box5")
    assert "tblCoding[GST]" in box_formula("Box8")
    assert "tblCoding[GST]" in box_formula("Box12")
    assert box_formula("Box15") == "=Box10-Box14"


def test_checks_are_formulas_over_tables(workbook):
    checks = workbook[builder.CHECKS]
    for row in range(5, 16):
        assert str(checks[f"B{row}"].value).startswith("=IF(")
    assert "tblCoding[Status]" in checks["B5"].value or "tblCoding[Tx" in checks["B5"].value


def test_download_is_a_kit_off_windows_and_carries_no_key(tmp_path):
    result = kit.build_download(client=CLIENT, period=PERIOD, out_dir=tmp_path)
    try:
        assert result.path.exists()
        if result.is_macro_workbook:  # a Windows host compiled the macros
            assert result.media_type == kit.MEDIA_XLSM
            return

        assert result.media_type == kit.MEDIA_ZIP
        with zipfile.ZipFile(result.path) as archive:
            names = archive.namelist()
            assert "GST_Workpaper_VBA/README.md" in names
            assert "GST_Workpaper_VBA/Install-GST-Workpaper.ps1" in names
            assert "GST_Workpaper_VBA/vba/modGSTW_LLM.bas" in names
            assert "GST_Workpaper_VBA/vba/modGSTW_Learn.bas" in names
            workbook_name = next(n for n in names if n.endswith(".xlsx"))
            assert workbook_name.startswith("GST_Workpaper_VBA/")

            archive.extract(workbook_name, tmp_path / "unpacked")
            shipped = load_workbook(tmp_path / "unpacked" / workbook_name)
            key_ref = shipped.defined_names["Cfg_LLMKey"].attr_text
            cell = shipped[builder.SETUP][key_ref.split("!")[1].replace("$", "")]
            assert cell.value in (None, "")
    finally:
        kit.clean(result)


def test_vba_sources_declare_their_contract():
    files = sorted(kit.VBA_DIR.glob("*.bas"))
    assert len(files) >= 8

    table_source = (kit.VBA_DIR / "modGSTW_Table.bas").read_text(encoding="utf-8")
    sheet_consts = dict(
        re.findall(r'Public Const (SHEET_\w+) As String = "([^"]+)"', table_source)
    )
    assert set(sheet_consts.values()) <= set(builder.SHEETS)

    all_source = ""
    for path in files + [kit.VBA_DIR / "ThisWorkbook.cls"]:
        text = path.read_text(encoding="utf-8")
        all_source += text
        assert "Option Explicit" in text, f"{path.name} is missing Option Explicit"
        # The broken V12 workbook looked sheets up by names it did not have.
        assert 'Sheets("Autofill")' not in text
        assert 'Sheets("GST")' not in text

    for token in set(re.findall(r"RequireSheet\((\w+)\)", all_source)):
        assert token in sheet_consts, f"RequireSheet({token}) has no sheet constant"
        assert sheet_consts[token] in builder.SHEETS

    # Every table the macros name must be one the builder creates.
    defined_tables = set(re.findall(r'Public Const T_\w+ As String = "([^"]+)"', table_source))
    assert {"tblCOA", "tblTx", "tblCoding", "tblChecks", "tblLLMLog", "tblAudit"} <= defined_tables


def _column_letters(table):
    from openpyxl.utils import get_column_letter
    match = re.match(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", table.ref)
    start = column_index_from_string(match.group(1))
    end = column_index_from_string(match.group(3))
    return [get_column_letter(i) for i in range(start, end + 1)]


# --- Hardening: failures that only surface inside Excel ----------------------

def test_table_columns_match_their_header_cells(workbook):
    """A mismatch between a table's column list and the sheet header makes Excel
    offer to repair the file on open."""
    from openpyxl.utils import column_index_from_string

    checked = 0
    for ws in workbook.worksheets:
        for table in ws.tables.values():
            match = re.match(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", table.ref)
            assert match, table.ref
            header_row = int(match.group(2))
            first = column_index_from_string(match.group(1))
            last = column_index_from_string(match.group(3))
            headers = [ws.cell(row=header_row, column=c).value for c in range(first, last + 1)]
            assert [c.name for c in table.tableColumns] == headers, table.name
            checked += 1
    assert checked >= 6


def test_chart_codes_are_unique_and_treatments_are_known(workbook):
    """GST treatment is a VLOOKUP into the chart: a typo silently drops GST."""
    from openpyxl.utils import column_index_from_string

    ws = workbook[builder.COA]
    table = ws.tables["tblCOA"]
    match = re.match(r"[A-Z]+(\d+):[A-Z]+(\d+)", table.ref)
    first, last = int(match.group(1)) + 1, int(match.group(2))
    header_row = int(match.group(1))
    headers = {}
    for col_letter, column in zip(_column_letters(table), table.tableColumns):
        headers[column.name] = column_index_from_string(col_letter)

    codes, treatments, kinds = [], [], []
    for r in range(first, last + 1):
        code = ws.cell(row=r, column=headers["Code"]).value
        if code in (None, ""):
            continue
        codes.append(str(code))
        treatments.append(ws.cell(row=r, column=headers["GST Treatment"]).value)
        kinds.append(ws.cell(row=r, column=headers["Type"]).value)

    assert codes, "the chart is empty"
    assert len(codes) == len(set(codes)), "duplicate codes break VLOOKUP"
    allowed = {"Standard", "Standard 50%", "Zero", "Exempt", "None"}
    assert set(treatments) <= allowed, set(treatments) - allowed
    assert set(kinds) <= set(builder.ACCOUNT_TYPES), set(kinds) - set(builder.ACCOUNT_TYPES)


def test_every_column_the_macros_name_exists_in_a_table(workbook):
    """The macros address columns by header text; a renamed header fails at runtime."""
    columns = {c.name for ws in workbook.worksheets for t in ws.tables.values()
               for c in t.tableColumns}

    source = "\n".join(p.read_text(encoding="utf-8") for p in kit.VBA_DIR.glob("*.bas"))
    named = set(re.findall(r'(?:CellText|CellNum|SetCell)\(\s*\w+\s*,\s*[^,]+,\s*"([^"]+)"', source))
    named |= set(re.findall(r'(?:RequireCol|ColIdx)\(\s*\w+\s*,\s*"([^"]+)"', source))
    assert named, "no column names found in the macros"
    assert named <= columns, named - columns

    settings = set(re.findall(r'Cfg(?:Text|Num|Date|Get|Set)\(\s*"([^"]+)"', source))
    assert settings, "no settings found in the macros"
    assert settings <= set(workbook.defined_names.keys()), settings - set(workbook.defined_names)


def test_defined_names_resolve_to_real_cells(workbook):
    for name, entry in workbook.defined_names.items():
        assert "!" in entry.attr_text, name
        sheet, cell = entry.attr_text.split("!")
        assert sheet.strip("'") in workbook.sheetnames, name
        workbook[sheet.strip("'")][cell.replace("$", "")]  # raises if out of range


def test_coding_template_row_has_live_formulas(workbook):
    """Every row the importer appends inherits these; blank cells mean no GST."""
    row = 5
    for column in "FGHIJK":
        value = workbook[builder.CODING][f"{column}{row}"].value
        assert isinstance(value, str) and value.startswith("="), column
    assert "VLOOKUP" in workbook[builder.CODING]["F5"].value
    assert "Cfg_GSTRate" in workbook[builder.CODING]["J5"].value


def test_bank_movement_reconciles_to_the_printed_closing_balance(workbook):
    """Opening + every imported amount must equal the last balance the bank printed."""
    checks = workbook[builder.CHECKS]
    rows = {checks[f"A{r}"].value: checks[f"B{r}"].value for r in range(5, 16)}
    formula = next(v for k, v in rows.items() if k and "reconcile" in k.lower())
    assert "Cfg_OpeningBalance" in formula
    assert "SUM(tblTx[Amount])" in formula
    assert "tblTx[Balance]" in formula

    # The identity the formula encodes, over the same kind of fixture the
    # importer writes: 1000.00 opening, three movements, closing 1805.00.
    opening = 1000.00
    movements = [1150.00, -115.00, -230.00]
    balances = [round(opening + sum(movements[: i + 1]), 2) for i in range(len(movements))]
    assert balances[-1] == 1805.00
    assert round(opening + sum(movements), 2) == balances[-1]


def test_client_text_is_stored_as_text_never_as_a_formula(tmp_path):
    """A client name starting with "=" must not become a formula in the workbook."""
    path = builder.build_workbook(
        tmp_path / "inject.xlsx",
        client={"name": '=HYPERLINK("http://example.com","x")', "gst_number": "=1+1"},
        period=PERIOD,
    )
    wb = load_workbook(path)
    for name in ("Cfg_ClientName", "Cfg_GSTNumber"):
        cell = _named_cell(wb, name)
        assert cell.data_type == "s", f"{name} was written as {cell.data_type}"
        assert cell.value.startswith("=")

    path = builder.build_workbook(
        tmp_path / "control.xlsx",
        client={"name": "Acme\x00 Ltd", "gst_number": ""},
        period=PERIOD,
    )
    assert _named_cell(load_workbook(path), "Cfg_ClientName").value == "Acme Ltd"


def test_replacing_a_long_chart_clears_every_old_row(tmp_path):
    """A shrink from 300 accounts to 1 must not leave stale rows inside tblCOA."""
    chart = [(str(1000 + i), f"Account {i}", "Expense", "Standard", "keyword") for i in range(300)]
    wb = load_workbook(builder.build_workbook(
        tmp_path / "long.xlsx", client=CLIENT, period=PERIOD, coa=chart))

    builder._apply_setup_values(
        wb, client=None, period=None,
        coa=[("100", "Sales", "Income", "Standard", "sale")])

    ws = wb[builder.COA]
    assert ws.tables["tblCOA"].ref.endswith(":G4")
    assert ws["A4"].value == "100"
    assert all(ws.cell(row=r, column=1).value is None for r in range(5, 304))


def test_kit_refuses_to_ship_without_vba_sources(tmp_path, monkeypatch):
    monkeypatch.setattr(kit, "VBA_DIR", tmp_path)  # empty: no .bas, no .cls
    with pytest.raises(RuntimeError, match="No VBA modules"):
        kit.build_download(client=CLIENT, period=PERIOD, out_dir=tmp_path / "out")


# --- Learning across workpapers --------------------------------------------

def test_memory_sheet_is_ready_for_the_macros(workbook):
    """The macros merge into this table, so its headers and its blank row are
    part of the contract, not decoration."""
    assert builder.MEMORY in workbook.sheetnames
    ws = workbook[builder.MEMORY]
    table = ws.tables["tblMemory"]
    assert [c.name for c in table.tableColumns] == list(builder.MEMORY_COLS)
    assert table.ref == "A4:I5"
    assert ws["A4"].value == "Key"
    assert all(ws.cell(row=5, column=c).value is None for c in range(1, 10))


def test_setup_carries_the_learning_settings(workbook):
    names = set(workbook.defined_names.keys())
    assert {"Cfg_MemoryPath", "Cfg_LearnAuto"} <= names
    assert _named_cell(workbook, "Cfg_MemoryPath").value == "GST_Memory.csv"
    assert _named_cell(workbook, "Cfg_LearnAuto").value == "Y"

    setup = workbook[builder.SETUP]
    for name, label in (("Cfg_MemoryPath", "Memory file"), ("Cfg_LearnAuto", "Learn automatically")):
        cell = _named_cell(workbook, name)
        assert setup.cell(row=cell.row, column=cell.column - 1).value == label, name


def test_learning_is_wired_into_coding_and_build():
    """Learning must not be a sheet nobody reads: rules consult it before the
    chart, and every build persists what the job taught."""
    learn = (kit.VBA_DIR / "modGSTW_Learn.bas").read_text(encoding="utf-8")
    rules = (kit.VBA_DIR / "modGSTW_Rules.bas").read_text(encoding="utf-8")
    build = (kit.VBA_DIR / "modGSTW_Return.bas").read_text(encoding="utf-8")
    main = (kit.VBA_DIR / "modGSTW_Main.bas").read_text(encoding="utf-8")
    ui = (kit.VBA_DIR / "modGSTW_UI.bas").read_text(encoding="utf-8")

    assert "Public Function LearnedCode" in learn
    assert "Public Function SaveMemory" in learn
    assert "LearnedCode(" in rules and 'method = "Learned"' in rules
    assert "LearnFromWorkpaper" in build and "Cfg_LearnAuto" in build
    assert "Public Sub GSTW_LearnNow" in main
    assert '"GSTW_LearnNow"' in ui


def test_the_memory_file_contract_matches_what_is_read_back():
    """The CSV header written must be the set of columns the reader asks for,
    or a saved memory silently loads empty on the next workpaper."""
    learn = (kit.VBA_DIR / "modGSTW_Learn.bas").read_text(encoding="utf-8")
    header_call = re.search(r'CsvLine\(Array\("Key".*?\)\)', learn, re.S)
    assert header_call, "the memory writer has no header row"
    assert set(re.findall(r'"([^"]+)"', header_call.group(0))) == set(builder.MEMORY_COLS)

    read_names = set(re.findall(r'FieldAt\(fields, map, "([^"]+)"\)', learn))
    assert read_names, "the memory reader names no columns"
    assert read_names <= {c.lower() for c in builder.MEMORY_COLS}, read_names


def test_a_learned_code_is_evidence_not_a_guess():
    """Human entries must outrank LLM entries, a disagreeing pair must land in
    Review rather than pick a winner, and learned hits must not be re-learned."""
    learn = (kit.VBA_DIR / "modGSTW_Learn.bas").read_text(encoding="utf-8")
    assert "TRUST_REVIEWED As Long = 2" in learn
    assert "TRUST_LLM As Long = 1" in learn
    assert "MIN_LEARN_CONFIDENCE As Double = 0.9" in learn
    assert "secondWeight * 1.5" in learn
    assert "confidence = 0.5" in learn
    assert "StrComp(CellText(lo, i, \"Workpaper\"), job, vbTextCompare) = 0" in learn
    # Only a human decision or an accepted LLM answer is learned; rule and
    # memory hits would just echo the workbook back into the file.
    assert 'UCase$(CellText(coding, i, "Method")) = "MANUAL"' in learn
    assert 'UCase$(CellText(coding, i, "Method")) = "LLM"' in learn


# --- The file must open in Excel (found 2026-12-04 by opening the build in Excel 16) -------
# openpyxl writes whatever it is given; Excel then refuses the whole workbook
# (Workbooks.Open fails, no repair offered). Both checks below caught a real build.

_BUILTIN_SAFE_FORMAT = re.compile(r'^[#0,.;%()\[\]\-_ /:"A-Za-z@*?]*$')


def test_stored_formulas_never_use_the_this_row_shorthand(tmp_path):
    """`[@Col]` is display syntax; a stored formula must say `tbl[[#This Row],[Col]]`."""
    path = builder.build_workbook(tmp_path / "w.xlsx", client=CLIENT, period=PERIOD)
    with zipfile.ZipFile(path) as zf:
        sheets = [n for n in zf.namelist() if n.startswith("xl/worksheets/sheet")]
        offenders = [(n, f) for n in sheets
                     for f in re.findall(r"<f>([^<]*)</f>", zf.read(n).decode("utf-8"))
                     if "[@" in f]
    assert not offenders, offenders[:3]


def test_this_row_rewrite_fires_on_both_shorthand_forms():
    """The rewrite must still catch both forms (a guard that cannot fire proves nothing)."""
    out = builder._file_formula('=IF([@[GST Treatment]]="x",[@Amount],0)', "tblCoding")
    assert out == '=IF(tblCoding[[#This Row],[GST Treatment]]="x",tblCoding[[#This Row],[Amount]],0)'


def test_number_formats_are_formats_not_help_text(tmp_path):
    """A sentence passed where a number format belongs makes Excel reject the file."""
    path = builder.build_workbook(tmp_path / "w.xlsx", client=CLIENT, period=PERIOD)
    with zipfile.ZipFile(path) as zf:
        styles = zf.read("xl/styles.xml").decode("utf-8")
    codes = re.findall(r'formatCode="([^"]*)"', styles)
    bad = [c for c in codes if ". " in c or len(c) > 40]
    assert not bad, bad
# --- Eat old workpapers: heading resolution and the mapping list -----------

def test_history_sheet_carries_the_mapping_contract(workbook):
    """The mapping list is the one place the accountant is asked, so its
    columns, dropdown and helper list are part of the contract."""
    assert builder.HISTORY in workbook.sheetnames
    assert workbook.sheetnames.index(builder.HISTORY) == workbook.sheetnames.index(builder.MEMORY) + 1

    ws = workbook[builder.HISTORY]
    history = ws.tables["tblHistory"]
    assert [c.name for c in history.tableColumns] == [
        "File", "Sheet", "Row", "Layout", "Payee", "Heading", "Code", "Status", "Reason",
    ]
    mapping = ws.tables["tblHeaderMap"]
    assert [c.name for c in mapping.tableColumns] == [
        "Heading", "Rows", "Samples", "Code", "Status", "New Type", "New GST",
    ]

    # The hidden list is what makes "Add as new account" reachable from the
    # same dropdown as a chart code: the macro takes the leading token.
    choices = [ws.cell(row=r, column=11).value for r in range(5, 45)]
    choices = [c for c in choices if c]
    assert "IGNORE" in choices
    assert "NEW - Add as new account" in choices
    assert any(c.startswith("310 Accounting fees") for c in choices)
    assert ws.column_dimensions["K"].hidden

    formulas = [str(dv.formula1).lstrip("=") for dv in ws.data_validations.dataValidation]
    assert "$K$5:$K$400" in formulas, formulas
    assert '"Vertical,Horizontal,Skip"' in formulas
    mapping_statuses = next(f for f in formulas if "Auto (chart)" in f)
    assert "Choose" in mapping_statuses and "New account" in mapping_statuses


def test_setup_offers_a_header_map_beside_the_memory(workbook):
    assert "Cfg_HeaderMapPath" in workbook.defined_names
    assert _named_cell(workbook, "Cfg_HeaderMapPath").value == "GST_HeaderMap.csv"
    cell = _named_cell(workbook, "Cfg_HeaderMapPath")
    assert workbook[builder.SETUP].cell(row=cell.row, column=cell.column - 1).value == "Header map file"


def test_history_module_resolves_headings_without_guessing():
    """One normal form, one exact match, one remembered file - never a guess."""
    source = (kit.VBA_DIR / "modGSTW_History.bas").read_text(encoding="utf-8")

    assert "Option Explicit" in source
    assert "Public Function NormHeading" in source
    assert "Public Function ResolveHeading" in source
    # Resolution compares the normalised heading with the chart, then the map.
    assert 'NormHeading(CellText(coa, i, "Code")) = norm' in source
    assert 'NormHeading(CellText(coa, i, "Account")) = norm' in source
    assert "headerMap.Exists(norm)" in source
    assert 'ResolveHeading = "IGNORE"' not in source  # IGNORE comes from the map value

    # Read-only source files, always closed without saving.
    assert "ReadOnly:=True" in source
    assert "SaveChanges:=False" in source
    # The run cannot call the model and cannot need a key.
    assert "Cfg_LLMKey" not in source


def test_header_map_file_contract_matches_what_is_read_back():
    source = (kit.VBA_DIR / "modGSTW_History.bas").read_text(encoding="utf-8")

    header_call = re.search(r'CsvLine\(Array\("Heading".*?\)\)', source, re.S)
    assert header_call, "the header map writer has no header row"
    assert set(re.findall(r'"([^"]+)"', header_call.group(0))) == {"Heading", "Code", "Set By", "Set At"}
    assert 'DEFAULT_MAP_FILE As String = "GST_HeaderMap.csv"' in source
    assert 'CfgText("Cfg_HeaderMapPath")' in source

    # Same folder rule as the memory file: a bare name sits beside the workbook.
    assert "ThisWorkbook.Path" in source
    assert "SaveHeaderMap" in source and "LoadHeaderMap" in source

    # The readers and writers are the memory file's, made public rather than copied.
    learn = (kit.VBA_DIR / "modGSTW_Learn.bas").read_text(encoding="utf-8")
    for name in ("WriteAllText", "CsvLine", "ParseCsvLine", "ReadAllText"):
        assert f"Public Function {name}" in learn, name


def test_add_as_new_account_extends_the_chart_from_a_heading():
    """V4.1/V4.2: the client's old heading becomes the client's account."""
    source = (kit.VBA_DIR / "modGSTW_History.bas").read_text(encoding="utf-8")

    assert 'CODE_NEW As String = "NEW"' in source
    assert 'NEW_CAPTION As String = "NEW - Add as new account"' in source
    assert "Private Function AddAsNewAccount" in source

    # Next free expense code, 300-499 in tens.
    assert "For candidate = 300 To 499 Step 10" in source
    # The heading as written is the Account; the table is resized, not left behind.
    assert "target.Offset(0, 1).Value = heading" in source
    assert "coa.Resize coa.Range.Resize(" in source
    # Active Y, and the Judgement column is not decided by this macro.
    assert 'target.Offset(0, 5).Value = "Y"' in source
    assert "Judgement" in source

    # The mapping answer that produced the row is written to the header map.
    assert "headerMap(norm) = code" in source


def test_history_buttons_and_step_zero_are_wired():
    ui = (kit.VBA_DIR / "modGSTW_UI.bas").read_text(encoding="utf-8")
    main = (kit.VBA_DIR / "modGSTW_Main.bas").read_text(encoding="utf-8")

    assert '"0   Eat old workpapers"' in ui
    assert ui.index('"0   Eat old workpapers"') < ui.index('"1   Import bank file"')
    assert '"GSTW_EatOldWorkpapers"' in ui
    assert "Public Sub GSTW_EatOldWorkpapers" in main
    assert '"Scan again", "ScanAgain"' in ui
    assert '"Finish", "FinishHistory"' in ui
    assert "Public Sub ScanAgain" in (kit.VBA_DIR / "modGSTW_History.bas").read_text(encoding="utf-8")
    assert "Public Sub FinishHistory" in (kit.VBA_DIR / "modGSTW_History.bas").read_text(encoding="utf-8")
    # The History buttons are drawn on their own sheet, not on Home.
    assert "Actions(SHEET_HISTORY)" in ui
