"""Excel+VBA GST workpaper kit (issue #1119).

The macros cannot be executed on Linux, so these tests pin the contract the
VBA depends on: sheets, tables, named cells, table-driven formulas, and a kit
that never ships an API key. Any drift here breaks the macros, not just a test.
"""

import csv
import datetime as dt
import importlib.util
import re
import zipfile
from pathlib import Path

import pytest
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, range_boundaries

from gst_workpaper import builder, kit

CLIENT = {"name": "Acme Ltd", "gst_number": "123-456-789"}
PERIOD = ("2025-04-01", "2025-06-30")


def _load_import_reference():
    path = Path(__file__).resolve().parent / "import_reference.py"
    spec = importlib.util.spec_from_file_location("import_reference", path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


import_reference = _load_import_reference()
FIXTURES = Path(__file__).resolve().parent / "fixtures"


@pytest.fixture
def workbook(tmp_path):
    path = builder.build_workbook(
        tmp_path / "workpaper.xlsx", client=CLIENT, period=PERIOD
    )
    return load_workbook(path)


def test_workbook_has_the_sheets_the_macros_expect(workbook):
    assert workbook.sheetnames == list(builder.SHEETS)
    assert workbook[builder.HOME]["B3"].value == "=Cfg_ClientName"


def test_home_sheet_carries_the_embedded_company_logo(workbook):
    """The logo is embedded art, not a link: the workbook opens offline."""
    home = workbook[builder.HOME]
    assert len(home._images) == 1
    assert home._images[0].anchor._from.col >= 5  # top right, clear of title
    texts = [str(cell.value) for row in home.iter_rows() for cell in row if cell.value]
    assert any("Mengma AI Labs" in text for text in texts)


def test_trademark_notice_locks_the_attribution():
    notice = (Path(builder.__file__).resolve().parent.parent / "NOTICE").read_text(encoding="utf-8")
    assert "Mengma AI Labs" in notice
    assert "trademark" in notice.lower()
    assert "logo.png" in notice


def test_guide_sheet_names_the_maker_and_the_trademark(workbook):
    guide = workbook[builder.GUIDE]
    texts = [str(cell.value) for row in guide.iter_rows() for cell in row if cell.value]
    assert any("Mengma AI Labs" in text for text in texts)
    assert any("trademark" in text.lower() for text in texts)


def test_home_logo_is_scaled_not_full_size():
    source = Path(builder.__file__).read_text(encoding="utf-8")
    assert "_brand(ws" in source and "BRAND_LOGO" in source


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


def _list_validations(ws, formula1):
    """The list dropdowns on a sheet whose source is exactly this formula."""
    return [dv for dv in ws.data_validations.dataValidation
            if dv.type == "list" and (dv.formula1 or "") == formula1]


def _single_range_bounds(dv):
    """Bounds of a dropdown that must apply to exactly one rectangular range."""
    text = str(dv.sqref)
    assert "," not in text, f"dropdown covers more than one range: {text}"
    return range_boundaries(text)


def _table_header_row(table):
    match = re.match(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", table.ref)
    assert match, table.ref
    return int(match.group(2))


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
    assert box_formula("Box15") == "=GST101_Box10-GST101_Box14"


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


def _chart_rows(workbook):
    """Map each chart account name to its row values, keyed by header."""
    from openpyxl.utils import column_index_from_string

    ws = workbook[builder.COA]
    table = ws.tables["tblCOA"]
    match = re.match(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", table.ref)
    header_row = int(match.group(2))
    first = int(match.group(2)) + 1
    last = int(match.group(4))
    headers = {c.name: column_index_from_string(letter)
               for letter, c in zip(_column_letters(table), table.tableColumns)}
    rows = {}
    for r in range(first, last + 1):
        name = ws.cell(row=r, column=headers["Account"]).value
        if name:
            rows[name] = {
                column: ws.cell(row=r, column=index).value
                for column, index in headers.items()
            }
    return headers, rows


def test_coa_judgement_is_the_last_column_with_a_blank_or_y_dropdown(workbook):
    headers, _ = _chart_rows(workbook)
    assert tuple(headers) == tuple(builder.COA_COLS)
    assert builder.COA_COLS[-1] == "Judgement"
    assert workbook[builder.COA]["H3"].value == "Judgement"

    judgement_dv = [
        dv for dv in workbook[builder.COA].data_validations.dataValidation
        if dv.type == "list" and (dv.formula1 or "") == '"Y"'
    ]
    assert judgement_dv, "COA has no Y/blank dropdown for Judgement"
    assert judgement_dv[0].allow_blank is True


def test_coa_type_dropdown_offers_only_the_known_account_types(workbook):
    ws = workbook[builder.COA]
    formula = '"' + ",".join(builder.ACCOUNT_TYPES) + '"'
    matches = _list_validations(ws, formula)
    assert len(matches) == 1, "COA Type has no exact account-type dropdown"
    dv = matches[0]

    type_col = builder.COA_COLS.index("Type") + 1
    min_col, min_row, max_col, _max_row = _single_range_bounds(dv)
    assert (min_col, max_col) == (type_col, type_col), "Type dropdown is not on the Type column"
    assert min_row == 4  # first data row, directly under the header
    assert dv.allow_blank is True

    options = dv.formula1.strip('"').split(",")
    assert options == list(builder.ACCOUNT_TYPES)
    # Negative: a GST treatment is not a valid account type.
    assert "Standard 50%" not in options


def test_coa_gst_treatment_dropdown_offers_only_the_known_treatments(workbook):
    ws = workbook[builder.COA]
    formula = '"' + ",".join(builder.GST_TREATMENTS) + '"'
    matches = _list_validations(ws, formula)
    assert len(matches) == 1, "COA GST Treatment has no exact treatment dropdown"
    dv = matches[0]

    treatment_col = builder.COA_COLS.index("GST Treatment") + 1
    min_col, min_row, max_col, _max_row = _single_range_bounds(dv)
    assert (min_col, max_col) == (treatment_col, treatment_col), (
        "GST Treatment dropdown is not on the GST Treatment column")
    assert min_row == 4
    assert dv.allow_blank is True

    options = dv.formula1.strip('"').split(",")
    assert options == list(builder.GST_TREATMENTS)
    # Negative: an account type is not a valid GST treatment.
    assert "Income" not in options


def test_default_judgement_accounts(workbook):
    _, rows = _chart_rows(workbook)

    assert rows["Insurance"]["GST Treatment"] == "Standard"
    assert rows["Insurance"]["Judgement"] == "Y"

    life = rows["Life insurance"]
    assert life["Code"] == "375"
    assert life["GST Treatment"] == "Exempt"
    assert life["Judgement"] == "Y"

    for account in ("Entertainment", "Shareholder drawings", "Motor vehicle"):
        assert rows[account]["Judgement"] == "Y", account

    assert rows["Bank fees"]["Judgement"] in (None, "")
    assert rows["Sales"]["Judgement"] in (None, "")


def test_custom_chart_derives_judgement_for_default_accounts(tmp_path):
    chart = [
        ("360", "Entertainment", "Expense", "Standard 50%", "entertainment"),
        ("370", "Motor vehicle", "Expense", "Standard", "motor"),
        ("375", "Life insurance", "Expense", "Exempt", "life"),
        ("390", "Shareholder drawings", "Equity", "None", "drawings"),
        ("480", "Insurance", "Expense", "Standard", "insurance"),
        ("100", "Sales", "Income", "Standard", "sale"),
    ]
    wb = load_workbook(builder.build_workbook(
        tmp_path / "custom.xlsx", client=CLIENT, period=PERIOD, coa=chart))
    _, rows = _chart_rows(wb)

    for account in ("Entertainment", "Motor vehicle", "Life insurance",
                    "Shareholder drawings", "Insurance"):
        assert rows[account]["Judgement"] == "Y", account
    assert rows["Sales"]["Judgement"] in (None, "")


def test_custom_chart_explicit_judgement_wins_and_other_codes_stay_blank(tmp_path):
    chart = [
        ("360", "Entertainment", "Expense", "Standard 50%", "entertainment", "Y", "", ""),
        ("100", "Sales", "Income", "Standard", "sale"),
    ]
    wb = load_workbook(builder.build_workbook(
        tmp_path / "custom-negative.xlsx", client=CLIENT, period=PERIOD, coa=chart))
    _, rows = _chart_rows(wb)

    assert rows["Entertainment"]["Judgement"] in (None, "")
    assert rows["Sales"]["Judgement"] in (None, "")


def test_autocode_reviews_keyword_hits_on_judgement_accounts_only():
    source = (kit.VBA_DIR / "modGSTW_Rules.bas").read_text(encoding="utf-8")
    assert "Accountant decides: " in source
    assert '(business or private?)' in source
    assert 'If method = "Rule" Then' in source
    assert 'judgement.Exists(suggestion)' in source
    assert 'status = "Review"' in source
    assert 'CellText(coding, i, "Method")' in source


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
    assert ws.tables["tblCOA"].ref.endswith(":H4")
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


def test_memory_and_history_code_columns_are_text(workbook):
    """A code is an identifier: Memory[Code] and History[Code] must be text so
    a chart code such as 0100 is not coerced to the number 100."""
    for sheet_name, cols, header_row in (
        (builder.MEMORY, builder.MEMORY_COLS, 4),
        (builder.HISTORY, builder.HISTORY_COLS, 8),
    ):
        ws = workbook[sheet_name]
        code_col = cols.index("Code") + 1
        assert ws.cell(row=header_row + 1, column=code_col).number_format == "@", sheet_name
        assert ws.cell(row=header_row + 500, column=code_col).number_format == "@", sheet_name

    # HeaderMap[Code] already holds chart codes, so it stays text too.
    map_col = 12 + builder.HEADERMAP_COLS.index("Code")
    assert workbook[builder.HISTORY].cell(row=9, column=map_col).number_format == "@"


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


def test_memory_csv_round_trip_keeps_a_leading_zero_code():
    """The memory CSV helpers and the Excel write are text all the way through,
    so a chart code 0100 is loaded and written back as "0100", never 100."""
    values = ["PACIFIC ENERGY", "", "0100", "1", "2", "Reviewed",
              "2026-01-01", "Acme 2026-06-30", "sample memo"]
    line = import_reference.csv_line(values)
    fields = import_reference.parse_csv_line(line)
    assert fields[2] == "0100"
    assert import_reference.csv_line(fields) == line

    learn = (kit.VBA_DIR / "modGSTW_Learn.bas").read_text(encoding="utf-8")
    save = _vba_proc(learn, "Public Function SaveMemory(", "\nEnd Function")
    assert 'CellText(lo, i, "Code")' in save
    load = _vba_proc(learn, "Private Function LoadMemoryFrom(", "\nEnd Function")
    assert 'FieldAt(fields, map, "code")' in load
    assert '.Columns(ColIdx(lo, "Code")).NumberFormat = "@"' in load
    assert "Val(code)" not in load and "CDbl(code)" not in load


def test_learn_refactor_shares_its_body_and_keeps_history_honest():
    """RememberOne stays, RememberHistory is the one new public entry point,
    and the shared core never relabels a history row's provenance."""
    learn = (kit.VBA_DIR / "modGSTW_Learn.bas").read_text(encoding="utf-8")
    assert "Private Function RememberOne(" in learn
    assert "Public Function RememberHistory(ByVal payee As String, ByVal code As String, _" in learn
    assert "Private Function RememberCore(" in learn
    for name in ("WriteAllText", "CsvLine", "ParseCsvLine"):
        assert re.search(r"Public Function %s\(" % name, learn), name
    # History writes payee-level rows with today's trust and no conflict forget.
    history = re.search(r"Public Function RememberHistory\(.*?End Function", learn, re.S)
    assert history, "RememberHistory has no body"
    assert '"History: " & fileLabel, False, True, False' in history.group(0)
    # A Source = "History" guard must run before the refresh rewrites Workpaper.
    guard = 'If UCase$(CellText(lo, i, "Source")) <> "HISTORY" Then'
    assert guard in learn
    guard_at = learn.index(guard)
    workpaper_at = learn.index('SetCell lo, i, "Workpaper", job', guard_at)
    assert guard_at < workpaper_at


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
# --- V3: Unicode payees and prefix matching ---------------------------------

def test_normalise_memo_keeps_non_ascii_letters_and_folds_macrons():
    source = (kit.VBA_DIR / "modGSTW_Import.bas").read_text(encoding="utf-8")
    # Non-ASCII letters survive (CJK included), so a Chinese-only payee has a
    # non-empty signature; punctuation outside those blocks stays a separator.
    assert "AscW(ch) > 127" in source
    assert "IsLetterCode" in source
    assert "&H4E00 To &H9FFF" in source
    assert "&HAC00 To &HD7AF" in source
    # Macrons fold to their base letter, upper and lower case.
    assert 'Case &H100, &H101: folded = "A"' in source
    assert 'Case &H112, &H113: folded = "E"' in source
    assert 'Case &H12A, &H12B: folded = "I"' in source
    assert 'Case &H14C, &H14D: folded = "O"' in source
    assert 'Case &H16A, &H16B: folded = "U"' in source


# --- OCR HIGH #1: legacy fingerprints and memory keys -----------------------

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


def _normalise_memo_legacy(memo):
    """Python mirror of the frozen pre-V3 ASCII-only rule."""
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


def _normalise_memo(memo):
    """Python mirror of the current Unicode-aware, macron-folding rule."""
    folds = {
        0x100: "A", 0x101: "A", 0x112: "E", 0x113: "E",
        0x12A: "I", 0x12B: "I", 0x14C: "O", 0x14D: "O",
        0x16A: "U", 0x16B: "U",
    }
    memo = memo.strip()
    out = []
    last_space = False
    for ch in memo:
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


def _signature_from_normalised(normal):
    out = []
    for i, token in enumerate(normal.split(" ")):
        if token and i < 3:
            out.append(token)
    return " ".join(out)[:40]


def _signature(memo):
    return _signature_from_normalised(_normalise_memo(memo))


def _signature_legacy(memo):
    return _signature_from_normalised(_normalise_memo_legacy(memo))


def _signature_match_type(row_key, key, compact_sig):
    if row_key == key:
        return 1
    if (len(key) > len(row_key) and key[:len(row_key) + 1] == row_key + " "
            and len(row_key.split()) >= 2):
        return 2
    compact_key = row_key.replace(" ", "")
    if len(compact_key) >= 6 and compact_sig.startswith(compact_key):
        return 3
    return 0


def _fingerprint_key(d, memo, amount, balance, normalise):
    return f"{d}|{normalise(memo)}|{amount:.2f}|{balance:.2f}"


def _legacy_duplicate(stored, base, legacy_base, occurrence):
    """The lookup the VBA now performs: current hash, or the legacy hash."""
    return (
        f"{base}#{occurrence}" in stored
        or legacy_base in stored
        or f"{legacy_base}#{occurrence}" in stored
    )


def test_legacy_normaliser_is_frozen_and_ascii_only():
    source = (kit.VBA_DIR / "modGSTW_Import.bas").read_text(encoding="utf-8")
    legacy = _vba_proc(source, "Public Function NormaliseMemoLegacy(", "\nEnd Function")
    assert 'memo = UCase$(Trim$(memo))' in legacy
    assert '(ch >= "A" And ch <= "Z") Or (ch >= "0" And ch <= "9")' in legacy
    assert "IsLetterCode" not in legacy
    # The current normaliser is still Unicode-aware (V3 must not be undone).
    assert "AscW(ch) > 127" in source
    assert "IsLetterCode" in source


def test_ascii_memo_has_the_same_legacy_and_current_fingerprint():
    memo = "CAFE 123 PONSONBY"
    assert _normalise_memo(memo) == _normalise_memo_legacy(memo)
    assert _fingerprint_key("20250408", memo, -4.5, 0, _normalise_memo) == \
        _fingerprint_key("20250408", memo, -4.5, 0, _normalise_memo_legacy)


def test_legacy_fingerprint_is_recognised_on_reimport():
    source = (kit.VBA_DIR / "modGSTW_Import.bas").read_text(encoding="utf-8")
    assert "Private Function FingerprintOfLegacy" in source
    assert "legacyBase = FingerprintOfLegacy(parsedDate, memo, amount, balance)" in source
    assert "legacyStored.Exists(legacyBase)" in source
    assert 'legacyStored.Exists(legacyBase & "#" & CStr(occurrence))' in source
    # New rows keep the current fingerprint format.
    assert 'fingerprint = base & "#" & CStr(occurrence)' in source

    memo = "M\u0101ori Caf\u00e9 \u4e2d\u6587"
    current_base = _fingerprint_key("20250408", memo, -12.0, 100.0, _normalise_memo)
    legacy_base = _fingerprint_key("20250408", memo, -12.0, 100.0, _normalise_memo_legacy)
    assert current_base != legacy_base, "the bug needs a memo the two rules normalise differently"

    # The old workbook stored the legacy hash; re-importing the same line must
    # be seen as a duplicate, not accepted as a second row.
    stored = {f"{legacy_base}#1"}
    assert f"{current_base}#1" not in stored  # the old lookup would miss it
    assert _legacy_duplicate(stored, current_base, legacy_base, 1)

    # Simulate the re-import: the legacy-stored workbook accepts zero rows.
    seen = set(stored)
    accepted = 0
    if not _legacy_duplicate(seen, current_base, legacy_base, 1):
        accepted += 1
        seen.add(f"{current_base}#1")
    assert accepted == 0

    # A second identical line in the same file still has its own occurrence.
    stored.add(f"{legacy_base}#2")
    assert _legacy_duplicate(stored, current_base, legacy_base, 2)


def test_legacy_memory_key_still_matches_learned_code():
    learn = (kit.VBA_DIR / "modGSTW_Learn.bas").read_text(encoding="utf-8")
    rules = (kit.VBA_DIR / "modGSTW_Rules.bas").read_text(encoding="utf-8")
    assert 'Optional ByVal legacySignature As String = ""' in learn
    assert "legacyKey = UCase$(Trim$(legacySignature))" in learn
    assert "SignatureMatchType(rowKey, legacyKey, legacyCompact)" in learn
    assert "legacySignature = MemoSignatureLegacy(memo)" in rules
    assert "LearnedCode(signature, amount, confidence, reason, legacySignature)" in rules

    memo = "M\u0101ori Caf\u00e9"
    current = _signature(memo)
    legacy = _signature_legacy(memo)
    assert current != legacy, "the bug needs a payee the two rules signature differently"

    # The stored row carries the legacy key; the lookup now falls back to it.
    assert _signature_match_type(legacy, current, current.replace(" ", "")) == 0
    assert _signature_match_type(legacy, legacy, legacy.replace(" ", "")) == 1


def test_learned_code_has_word_and_compact_prefix_passes():
    learn = (kit.VBA_DIR / "modGSTW_Learn.bas").read_text(encoding="utf-8")
    assert "matches(i) = matchType" in learn
    assert 'Left$(key, Len(rowKey) + 1) = rowKey & " "' in learn
    assert "WordCount(rowKey) >= 2" in learn
    assert 'Replace(rowKey, " ", "")' in learn
    assert "Len(compactKey) >= 6" in learn
    assert "Left$(compactSig, Len(compactKey)) = compactKey" in learn
    # Only the longest prefix's rows are kept, and the reason names the key.
    assert "Len(compactKey) > bestLen" in learn
    assert "\" (matched '\" & bestKey & \"')\"" in learn


def test_conflict_reason_names_both_codes_with_use_counts():
    learn = (kit.VBA_DIR / "modGSTW_Learn.bas").read_text(encoding="utf-8")
    # R5.4: prefilled is the code used more often, and both codes are named.
    assert "For Each entry In usesTotal.Keys" in learn
    assert 'reason = "Choose: "' in learn
    assert 'ChrW$(&HD7) & ") or "' in learn
    assert "ChrW$(&HD7)" in learn
    assert "ChartAccountName(" in learn
    assert "T_COA" in learn


# --- V1: a person's answer is final -----------------------------------------

def test_change_handler_marks_a_person_code_final_and_writes_text():
    cls = (kit.VBA_DIR / "ThisWorkbook.cls").read_text(encoding="utf-8")
    table = (kit.VBA_DIR / "modGSTW_Table.bas").read_text(encoding="utf-8")

    assert "Private Sub Workbook_SheetChange(" in cls
    assert "SHEET_CODING" in cls
    assert "Tbl(T_CODING)" in cls
    assert 'ColIdx(coding, "Code")' in cls
    assert '"Manual"' in cls
    assert '"Reviewed By"' in cls
    assert '"Reviewed At"' in cls
    assert 'codeCell.NumberFormat = "@"' in cls
    assert "Application.EnableEvents = False" in cls
    assert "Application.EnableEvents = True" in cls
    assert "On Error GoTo CleanFail" in cls and "Resume CleanExit" in cls
    # The table constant really is tblCoding.
    assert 'Public Const T_CODING As String = "tblCoding"' in table


def test_auto_and_llm_coders_never_recode_a_manual_or_reviewed_row():
    manual = re.compile(r'UCase\$\(CellText\([^)]*"Method"[^)]*\)\)\s*<>\s*"MANUAL"')
    reviewed = re.compile(r'Len\(CellText\([^)]*"Reviewed By"[^)]*\)\)\s*=\s*0')

    rules = (kit.VBA_DIR / "modGSTW_Rules.bas").read_text(encoding="utf-8")
    llm = (kit.VBA_DIR / "modGSTW_LLM.bas").read_text(encoding="utf-8")
    for source in (rules, llm):
        assert manual.search(source), "Method Manual is not protected"
        assert reviewed.search(source), "Reviewed By is not protected"


def test_change_handler_failure_is_audited_and_restores_events():
    """A failed marking must leave evidence, not vanish: capture the error
    before anything clears it, restore events, and write an ERROR audit row.
    A change event must never raise a modal box (it can recurse or block)."""
    cls = (kit.VBA_DIR / "ThisWorkbook.cls").read_text(encoding="utf-8")
    proc = _vba_proc(cls, "Private Sub Workbook_SheetChange(", "\nEnd Sub")

    fail = proc[proc.index("CleanFail:"):]
    number_at = fail.index("errNumber = Err.Number")
    detail_at = fail.index("errDetail = Err.Description")
    events_at = fail.index("Application.EnableEvents = True")
    audit_at = fail.index('AuditLog "ERROR Change handler"')
    assert number_at < detail_at < events_at < audit_at
    assert 'CStr(errNumber) & ": " & errDetail' in fail
    assert "MsgBox" not in fail


def test_change_handler_preserves_typed_code_before_marking_a_row():
    """The person's code becomes text before any marking write, so a later
    failure cannot leave it open to numeric coercion; Reviewed By uses the same
    identity as MarkReviewed and the audit log."""
    cls = (kit.VBA_DIR / "ThisWorkbook.cls").read_text(encoding="utf-8")
    proc = _vba_proc(cls, "Private Sub Workbook_SheetChange(", "\nEnd Sub")

    text_at = proc.index('codeCell.NumberFormat = "@"')
    coerce_at = proc.index("If IsNumeric(codeCell.Value) Then codeCell.Value = CStr(codeCell.Value)")
    method_at = proc.index('data.Cells(rowIndex, methodCol).Value = "Manual"')
    assert text_at < coerce_at < method_at
    assert "Application.UserName" not in proc
    assert 'data.Cells(rowIndex, reviewedByCol).Value = CurrentUser()' in proc


def test_macro_written_codes_are_stored_as_text():
    table = (kit.VBA_DIR / "modGSTW_Table.bas").read_text(encoding="utf-8")
    rules = (kit.VBA_DIR / "modGSTW_Rules.bas").read_text(encoding="utf-8")
    llm = (kit.VBA_DIR / "modGSTW_LLM.bas").read_text(encoding="utf-8")

    assert "Public Sub SetCodeText(" in table
    assert "SetCodeText coding, i, suggestion" in rules
    assert "SetCodeText coding, CLng(member), codes(a)" in llm  # every row of the payee group


def test_memory_and_history_code_writes_go_through_setcodetext():
    """Memory, History and HeaderMap codes are identifiers too: their writes
    must use SetCodeText (or format the column as text first), never SetCell."""
    table = (kit.VBA_DIR / "modGSTW_Table.bas").read_text(encoding="utf-8")
    learn = (kit.VBA_DIR / "modGSTW_Learn.bas").read_text(encoding="utf-8")
    history = (kit.VBA_DIR / "modGSTW_History.bas").read_text(encoding="utf-8")

    assert "Public Sub SetCodeText(" in table

    load = _vba_proc(learn, "Private Function LoadMemoryFrom(", "\nEnd Function")
    assert '.Columns(ColIdx(lo, "Code")).NumberFormat = "@"' in load

    core = _vba_proc(learn, "Private Function RememberCore(", "\nEnd Function")
    assert "SetCodeText lo, i, code" in core
    assert "SetCodeText lo, idx, code" in core
    assert 'SetCell lo, i, "Code", code' not in core
    assert 'SetCell lo, idx, "Code", code' not in core

    resolve = _vba_proc(history, "Private Sub ResolveHistory(", "\nEnd Sub")
    # Block write: the Code column is made text before the codes land in it.
    assert resolve.index('.Columns(codeCol).NumberFormat = "@"') < resolve.index(".Columns(codeCol).Value = codes")
    assert 'SetCell history, i, "Code"' not in resolve

    write = _vba_proc(history, "Private Sub WriteHistoryRow(", "\nEnd Sub")
    assert "SetCodeText HistoryTable(), lr.Index, code" in write

    apply = _vba_proc(history, "Private Function ApplyMappingList()", "\nEnd Function")
    assert "SetCodeText mapTable, i, ChoiceText(code)" in apply
    assert 'SetCell mapTable, i, "Code"' not in apply


def test_coding_code_column_is_text_with_a_chart_dropdown(workbook):
    ws = workbook[builder.CODING]
    code_col = builder.CODING_COLS.index("Code") + 1
    header_row = 4
    assert ws.cell(row=header_row + 1, column=code_col).number_format == "@"
    assert ws.cell(row=5000, column=code_col).number_format == "@"

    code_dv = [
        dv for dv in ws.data_validations.dataValidation
        if dv.type == "list" and "tblCOA[Code]" in (dv.formula1 or "")
    ]
    assert code_dv, "Coding[Code] has no dropdown over tblCOA[Code]"
    dv = code_dv[0]
    assert dv.formula1 == 'INDIRECT("tblCOA[Code]")'
    assert dv.allow_blank is True
    # A warning, never a stop: a person's typed code is still accepted (V1).
    assert dv.showErrorMessage is True
    assert dv.errorStyle == "warning"
    assert str(dv.sqref) == f"E{header_row + 1}:E5000"


# --- V2: identical bank lines are kept, a re-import is still refused --------

def test_bank_import_counts_identical_lines_within_the_file():
    source = (kit.VBA_DIR / "modGSTW_Import.bas").read_text(encoding="utf-8")

    # A dictionary counts how often each base fingerprint has appeared so far.
    assert 'Set occurrences = CreateObject("Scripting.Dictionary")' in source
    assert "occurrences.Exists(base)" in source
    assert "occurrences(base) = occurrence" in source

    # The stored fingerprint carries the occurrence: base & "#" & occurrence.
    assert 'fingerprint = base & "#" & CStr(occurrence)' in source
    assert "base = FingerprintOf(parsedDate, memo, amount, balance)" in source

    # Rows written before the suffix existed are read as occurrence 1, so an
    # old file that is re-imported still adds no rows.
    assert 'If InStr(fp, "#") = 0 Then fp = fp & "#1"' in source


def _demo_bank_rows(tmp_path):
    script = Path(__file__).resolve().parents[1] / "scripts" / "make_demo_data.py"
    spec = importlib.util.spec_from_file_location("make_demo_data", script)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    path = tmp_path / "sample-bank-2025q2.csv"
    module.write_bank(path)
    with path.open(newline="", encoding="utf-8") as handle:
        return list(csv.DictReader(handle))


def test_demo_bank_keeps_two_identical_coffees_on_eight_april(tmp_path):
    coffees = [
        row for row in _demo_bank_rows(tmp_path)
        if row["Date"] == "08/04/2025"
        and row["Description"] == "COFFEE CULTURE PONSONBY"
    ]
    assert len(coffees) == 2

    # V2.1's "identical line": same date, memo and amount.
    assert {
        (row["Date"], row["Description"], row["Amount"]) for row in coffees
    } == {("08/04/2025", "COFFEE CULTURE PONSONBY", "-4.50")}

    # This export carries a balance column, so the running balance differs and
    # the old fingerprint did not actually collapse these two. The occurrence
    # counter is what protects the no-balance export where both balances are 0.
    assert len({row["Balance"] for row in coffees}) == 2


def _bank_fixture_rows(name):
    with (FIXTURES / name).open(newline="", encoding="utf-8") as handle:
        return [
            import_reference.BankRow(
                dt.datetime.strptime(row["Date"], "%d/%m/%Y"),
                row["Description"],
                float(row["Amount"]),
                float(row.get("Balance") or 0),
            )
            for row in csv.DictReader(handle)
        ]


def test_no_balance_import_keeps_both_identical_lines_then_reimport_adds_none():
    rows = _bank_fixture_rows("sample-bank-no-balance.csv")
    assert len(rows) == 2

    # Without a balance column both lines have balance 0, so they share a base
    # fingerprint. The occurrence counter must keep them both and number them.
    base = import_reference.base_fingerprint(
        rows[0].date, rows[0].memo, rows[0].amount, 0)
    first = import_reference.import_rows(rows)
    assert len(first.accepted) == 2
    assert [row.fingerprint for row in first.accepted] == [
        import_reference.stored_key(base, 1),
        import_reference.stored_key(base, 2),
    ]

    # Re-importing the same export must add zero rows.
    second = import_reference.import_rows(
        rows, [row.fingerprint for row in first.accepted])
    assert second.accepted == ()
    assert second.duplicates == 2


def test_blank_balance_column_is_imported_like_a_missing_one():
    blank = _bank_fixture_rows("sample-bank-blank-balance.csv")
    absent = _bank_fixture_rows("sample-bank-no-balance.csv")
    assert all(row.balance == 0 for row in blank)

    first = import_reference.import_rows(blank)
    assert [row.fingerprint for row in first.accepted] == [
        row.fingerprint for row in import_reference.import_rows(absent).accepted
    ]

    second = import_reference.import_rows(
        blank, [row.fingerprint for row in first.accepted])
    assert second.accepted == ()
    assert second.duplicates == 2


def test_vba_occurrence_logic_matches_the_reference_model():
    source = (kit.VBA_DIR / "modGSTW_Import.bas").read_text(encoding="utf-8")
    separator = import_reference.OCCURRENCE_SEPARATOR
    legacy_occurrence = import_reference.LEGACY_KEY_OCCURRENCE

    # The model and the macro must agree on the stored form and the legacy read.
    assert import_reference.stored_key("BASE", 2) == "BASE#2"
    assert import_reference.stored_occurrence("BASE") == "BASE#1"
    assert ('fingerprint = base & "%s" & CStr(occurrence)' % separator) in source
    assert ('If InStr(fp, "%s") = 0 Then fp = fp & "%s%s"'
            % (separator, separator, legacy_occurrence)) in source

    # The per-file occurrence counter and base fingerprint shape stay tied too.
    assert 'Set occurrences = CreateObject("Scripting.Dictionary")' in source
    assert "occurrences.Exists(base)" in source
    assert "occurrence = occurrences(base) + 1" in source
    assert "occurrences(base) = occurrence" in source
    assert 'Format$(d, "yyyymmdd") & "|" & NormaliseMemo(memo) & "|" & _' in source
    assert 'Format$(amount, "0.00") & "|" & Format$(balance, "0.00")' in source


# --- Eat old workpapers: the History sheet shell ---------------------------

def test_history_sheet_sits_right_after_memory(workbook):
    assert builder.HISTORY in workbook.sheetnames
    names = workbook.sheetnames
    assert names.index(builder.HISTORY) == names.index(builder.MEMORY) + 1


def test_history_tables_carry_their_contract_columns(workbook):
    ws = workbook[builder.HISTORY]
    history = ws.tables[builder.T_HISTORY]
    header_map = ws.tables[builder.T_HEADERMAP]

    assert [c.name for c in history.tableColumns] == list(builder.HISTORY_COLS)
    assert [c.name for c in header_map.tableColumns] == list(builder.HEADERMAP_COLS)
    assert builder.HISTORY_COLS == (
        "File", "Sheet", "Row", "Layout", "Payee", "Heading", "Code", "Status", "Reason",
        "File Hash",
    )
    assert builder.HEADERMAP_COLS == (
        "Heading", "Rows", "Samples", "Code", "Status", "New Type", "New GST",
    )


def test_history_dropdowns_and_green_code_input(workbook):
    ws = workbook[builder.HISTORY]
    validations = ws.data_validations.dataValidation

    layout_dv = [
        dv for dv in validations
        if dv.type == "list" and "Vertical,Horizontal,Skip" in (dv.formula1 or "")
    ]
    assert layout_dv, "History[Layout] has no Vertical/Horizontal/Skip dropdown"

    code_dv = [
        dv for dv in validations
        if dv.type == "list" and (dv.formula1 or "") == builder.HEADER_MAP_CODES
    ]
    assert code_dv, "HeaderMap[Code] has no chart-plus-IGNORE dropdown"

    # The helper the dropdown reads starts with IGNORE, then the chart codes.
    assert ws["Z2"].value == "IGNORE"
    helper = [ws.cell(row=r, column=26).value for r in range(2, 40)]
    assert builder.DEFAULT_COA[0][0] in helper
    assert builder.HEADER_MAP_CODES in workbook.defined_names

    # Green input fill on Code only, not on the other mapping columns.
    map_start = 12
    code_col = map_start + builder.HEADERMAP_COLS.index("Code")
    heading_col = map_start + builder.HEADERMAP_COLS.index("Heading")
    code_cell = ws.cell(row=9, column=code_col)
    heading_cell = ws.cell(row=9, column=heading_col)
    assert code_cell.fill.fgColor.rgb == builder.ACCENT_FILL.fgColor.rgb
    assert heading_cell.fill.fgColor.rgb != builder.ACCENT_FILL.fgColor.rgb


def test_history_layout_dropdown_is_limited_to_the_layout_column(workbook):
    ws = workbook[builder.HISTORY]
    matches = _list_validations(ws, '"Vertical,Horizontal,Skip"')
    assert len(matches) == 1, "History Layout dropdown missing or duplicated"
    dv = matches[0]

    header_row = _table_header_row(ws.tables[builder.T_HISTORY])
    layout_col = builder.HISTORY_COLS.index("Layout") + 1
    code_col = builder.HISTORY_COLS.index("Code") + 1
    min_col, min_row, max_col, max_row = _single_range_bounds(dv)
    assert (min_col, max_col) == (layout_col, layout_col), (
        "Layout dropdown is not on the Layout column")
    assert min_row == header_row + 1
    assert max_row >= header_row + 1
    assert dv.allow_blank is True

    # Negative: an unknown layout is not offered, and the dropdown does not
    # cover the Code column where the chart/IGNORE list belongs.
    assert dv.formula1.strip('"').split(",") == ["Vertical", "Horizontal", "Skip"]
    assert "Sideways" not in dv.formula1
    assert (min_col, max_col) != (code_col, code_col)


def test_history_new_type_and_gst_dropdowns_offer_exact_lists(workbook):
    ws = workbook[builder.HISTORY]
    map_start = 12
    type_col = map_start + builder.HEADERMAP_COLS.index("New Type")
    gst_col = map_start + builder.HEADERMAP_COLS.index("New GST")
    header_row = _table_header_row(ws.tables[builder.T_HEADERMAP])

    type_matches = _list_validations(
        ws, '"' + ",".join(builder.ACCOUNT_TYPES) + '"')
    assert len(type_matches) == 1, "HeaderMap New Type has no exact dropdown"
    type_dv = type_matches[0]
    min_col, min_row, max_col, _max_row = _single_range_bounds(type_dv)
    assert (min_col, max_col) == (type_col, type_col), (
        "New Type dropdown is not on the New Type column")
    assert min_row == header_row + 1
    assert type_dv.allow_blank is True
    assert type_dv.formula1.strip('"').split(",") == list(builder.ACCOUNT_TYPES)
    # Negative: a GST treatment is not a valid New Type.
    assert "Standard 50%" not in type_dv.formula1

    gst_matches = _list_validations(
        ws, '"' + ",".join(builder.GST_TREATMENTS) + '"')
    assert len(gst_matches) == 1, "HeaderMap New GST has no exact dropdown"
    gst_dv = gst_matches[0]
    min_col, min_row, max_col, _max_row = _single_range_bounds(gst_dv)
    assert (min_col, max_col) == (gst_col, gst_col), (
        "New GST dropdown is not on the New GST column")
    assert min_row == header_row + 1
    assert gst_dv.allow_blank is True
    assert gst_dv.formula1.strip('"').split(",") == list(builder.GST_TREATMENTS)
    # Negative: an account type is not a valid New GST, and the two lists are
    # not swapped between the columns.
    assert "Income" not in gst_dv.formula1
    assert type_col != gst_col


def test_history_code_helper_offers_labels_ignore_and_new_account(workbook):
    ws = workbook[builder.HISTORY]
    ref = workbook.defined_names[builder.HEADER_MAP_CODES].attr_text
    sheet, cells = ref.split("!")
    assert sheet.strip("'") == builder.HISTORY

    from openpyxl.utils.cell import range_boundaries

    min_col, min_row, _max_col, max_row = range_boundaries(cells.replace("$", ""))
    values = [ws.cell(row=r, column=min_col).value for r in range(min_row, max_row + 1)]

    assert "IGNORE" in values
    assert any(v and str(v).startswith("NEW") and "Add as new account" in str(v)
               for v in values)
    first_code, first_account = builder.DEFAULT_COA[0][:2]
    assert any(v and str(v).startswith(f"{first_code} ") and first_account in str(v)
               for v in values)

    # The mapping list carries the two dropdowns Add as new account uses.
    validations = ws.data_validations.dataValidation
    assert any(dv.type == "list" and "Expense" in (dv.formula1 or "")
               for dv in validations), "New Type has no account-type dropdown"
    assert any(dv.type == "list" and "Standard" in (dv.formula1 or "")
               for dv in validations), "New GST has no GST-treatment dropdown"


def test_history_header_map_and_new_account_contract():
    text = (kit.VBA_DIR / "modGSTW_History.bas").read_text(encoding="utf-8")
    assert 'Private Const HEADERMAP_HEADER As String = "Heading,Code,Set By,Set At"' in text
    assert 'Private Const NEW_ACCOUNT_LABEL As String = "NEW - Add as new account"' in text
    assert "Public Function NormHeading(" in text
    assert "Public Function ResolveHeading(" in text
    assert "Public Sub LoadHeaderMap(" in text
    assert "Public Function SaveHeaderMap(" in text
    assert "Public Function HeaderMapPath(" in text
    assert 'CfgText("Cfg_HeaderMapPath")' in text
    # Add as new account appends to tblCOA in the Type's code range.
    assert "T_COA" in text
    assert "coa.Resize" in text
    assert "EXPENSE_MIN As Long = 300" in text
    assert "EXPENSE_MAX As Long = 499" in text
    assert "Step 10" in text
    assert "Public Sub FinishHistory(" in text
    assert text.isascii()


def test_setup_has_the_header_map_file_setting(workbook):
    assert "Cfg_HeaderMapPath" in workbook.defined_names
    cell = _named_cell(workbook, "Cfg_HeaderMapPath")
    assert cell.value == "GST_HeaderMap.csv"

    setup = workbook[builder.SETUP]
    assert setup.cell(row=cell.row, column=cell.column - 1).value == "Header map file"
    memory = _named_cell(workbook, "Cfg_MemoryPath")
    assert cell.row == memory.row + 1


def test_setup_date_order_dropdown_offers_only_dmy_mdy_auto(workbook):
    setup = workbook[builder.SETUP]
    matches = _list_validations(setup, '"DMY,MDY,Auto"')
    assert len(matches) == 1, "Setup Date order has no DMY/MDY/Auto dropdown"
    dv = matches[0]

    target = _named_cell(workbook, "Cfg_DateOrder")
    assert target.value == "DMY"
    assert _single_range_bounds(dv) == (
        target.column, target.row, target.column, target.row), (
        "Date order dropdown is not on the Cfg_DateOrder cell")
    assert dv.allow_blank is False

    # Negative: a date order outside the three supported values is refused.
    assert dv.formula1.strip('"').split(",") == ["DMY", "MDY", "Auto"]
    assert "YMD" not in dv.formula1


def test_setup_learn_automatically_dropdown_offers_y_or_n_only(workbook):
    setup = workbook[builder.SETUP]
    matches = _list_validations(setup, '"Y,N"')
    assert len(matches) == 1, "Setup Learn automatically has no Y/N dropdown"
    dv = matches[0]

    target = _named_cell(workbook, "Cfg_LearnAuto")
    assert target.value == "Y"
    assert _single_range_bounds(dv) == (
        target.column, target.row, target.column, target.row), (
        "Learn automatically dropdown is not on the Cfg_LearnAuto cell")
    assert dv.allow_blank is False

    # Negative: anything other than Y or N is refused (and blank is refused).
    assert dv.formula1.strip('"').split(",") == ["Y", "N"]
    assert "Maybe" not in dv.formula1


def test_home_has_eat_old_workpapers_above_step_one():
    ui = (kit.VBA_DIR / "modGSTW_UI.bas").read_text(encoding="utf-8")
    assert "0   Eat old workpapers" in ui
    assert '"GSTW_EatOldWorkpapers"' in ui
    assert ui.index("0   Eat old workpapers") < ui.index("1   Import bank file")
    assert "Actions(ws)" in ui
    assert "GSTW_HistoryScanAgain" in ui and "GSTW_HistoryFinish" in ui
    assert "If i >= 4 Then" not in ui


def test_history_module_exists_with_option_explicit():
    path = kit.VBA_DIR / "modGSTW_History.bas"
    assert path.exists()
    text = path.read_text(encoding="utf-8")
    assert 'Attribute VB_Name = "modGSTW_History"' in text
    assert "Option Explicit" in text
    assert text.isascii(), "VBA sources must stay pure ASCII"
    for macro in ("GSTW_EatOldWorkpapers", "GSTW_HistoryScanAgain", "GSTW_HistoryFinish"):
        assert f"Public Sub {macro}(" in text
    # Finish is built now: the old placeholder popup must be gone, and Finish
    # must really apply the answers instead of only saying it cannot.
    assert 'MsgBox "Eat old workpapers is not built yet."' not in text
    assert 'MsgBox "Finish not built yet."' not in text
    assert "ApplyMappingList" in text


def test_finish_learns_history_rows_into_memory_once_per_file():
    """R5/R7: Finish writes payee-level rules, audits each file, and a second
    Finish cannot double the counts."""
    text = (kit.VBA_DIR / "modGSTW_History.bas").read_text(encoding="utf-8")

    # R5.1: payee-level rule, learned from that file, merged into the CSV first.
    assert "RememberHistory(payee, code, fileLabel)" in text
    assert "EnsureMemoryLoaded True" in text
    assert "SaveMemory()" in text

    # R5.5: the audit row is the record of a learned file, so a re-run skips it.
    assert "Private Function HistoryAlreadyImported(" in text
    assert 'CellText(audit, i, "Action") = "History file"' in text
    assert 'If Not CBool(stat("imported")) Then' in text

    # R5.7: one audit row per file, and the file name comes first so the next
    # run can match it.
    assert 'AuditLog "History file", CStr(key) & " | "' in text
    assert "ConflictCount(stat)" in text
    assert "SkipText(stat)" in text

    # R7.1: the one summary names the layout split and the conflicts.
    assert 'vertical, " & horizontal & " horizontal).' in text
    assert "payee(s) coded two ways" in text
    assert "Headings answered on the mapping list: " in text


def _vba_proc(text, marker, ender):
    start = text.index(marker)
    return text[start:text.index(ender, start)]


def test_finish_twice_leaves_memory_and_audit_unchanged():
    """R5.5: a second Finish on the same file must neither touch Memory nor
    add another audit row, and a mapping failure must stop Finish instead of
    looking like 'everything is mapped'."""
    text = (kit.VBA_DIR / "modGSTW_History.bas").read_text(encoding="utf-8")

    # Re-learned rows are the only ones counted: the increment sits inside
    # the guard that skips files the audit row already marks as imported.
    learn = _vba_proc(text, "Private Function LearnHistory(", "\nEnd Function")
    guard = learn.index('If Not CBool(stat("imported")) Then')
    block = learn[guard:learn.index("\n                End If", guard)]
    assert "RememberHistory(payee, code, fileLabel)" in block
    assert 'stat("learned") = CLng(stat("learned")) + 1' in block

    # The audit row is the import marker, so only newly learned files get one.
    audit = _vba_proc(text, "Private Sub AuditHistory(", "\nEnd Sub")
    assert audit.index('If Not CBool(stat("imported")) Then') < \
        audit.index('AuditLog "History file"')

    # A mapping error reaches FinishHistory instead of returning 0: the
    # message is kept, events and the re-entry guard are restored first.
    apply = _vba_proc(text, "Private Function ApplyMappingList()", "\nEnd Function")
    assert apply.index("failMessage = ") < apply.index("Err.Clear")
    assert apply.index("Application.EnableEvents = prevEvents") < \
        apply.index('Err.Raise vbObjectError + 7001, "ApplyMappingList", failMessage')
    assert apply.index("inMappingApply = False") < \
        apply.index('Err.Raise vbObjectError + 7001, "ApplyMappingList", failMessage')


def _vba_logical_lines(source):
    """Join VBA line continuations so one call is one line to scan."""
    flat = re.sub(r"[ \t]_[ \t]*\r?\n[ \t]*", " ", source)
    return flat.splitlines()


def test_report_error_has_three_part_user_text():
    ui = (kit.VBA_DIR / "modGSTW_UI.bas").read_text(encoding="utf-8")
    report = _vba_proc(ui, "Public Sub ReportError(", "\nEnd Sub")
    note = _vba_proc(ui, "Private Function DataNoteFor(", "\nEnd Function")

    # What happened / what it means / what to do next, in that order.
    assert "The workbook stopped at: " in report
    assert "DataNoteFor(step)" in report
    assert "Fix the problem above, then run the step again." in report
    assert report.index("The workbook stopped at: ") < \
        report.index("DataNoteFor(step)")
    assert report.index("DataNoteFor(step)") < \
        report.index("Fix the problem above")
    assert report.count("vbCrLf & vbCrLf") >= 2

    # The old blanket claim was false once Memory had been saved; the data
    # state now depends on the step that failed.
    assert "Nothing was posted and the bank data is unchanged." not in ui
    assert 'InStr(1, step, "Finish", vbTextCompare) > 0' in note
    assert "Memory may already hold newly learned rows" in note
    assert "Some rows may have been written; check the Audit sheet." in note
    # Per step: re-running is safe for coding and build, Import names the check to read.
    assert "It is safe to run the step again." in note
    assert "Bank total agrees with the coding total" in note
    assert note.index("Memory may already hold newly learned rows") < \
        note.index("Some rows may have been written")


def test_user_visible_vba_text_never_names_internal_helpers():
    forbidden = ("ApplyMappingList:", "RequireTbl:", "RequireCol:", "modGSTW_")
    for path in sorted(kit.VBA_DIR.glob("*.bas")):
        for line in _vba_logical_lines(path.read_text(encoding="utf-8")):
            if not re.search(r"\b(MsgBox|ShowSummary|ReportError)\b", line):
                continue
            for token in forbidden:
                assert token not in line, (
                    f"{path.name}: user-visible text leaks {token!r}: {line.strip()}"
                )


def test_finish_error_popup_is_plain_but_audit_keeps_the_source():
    text = (kit.VBA_DIR / "modGSTW_History.bas").read_text(encoding="utf-8")
    apply = _vba_proc(text, "Private Function ApplyMappingList()", "\nEnd Function")
    assert 'failMessage = "ApplyMappingList: "' not in apply
    finish = _vba_proc(text, "Public Sub FinishHistory(", "\nEnd Sub")
    assert "Err.Source" in finish

    ui = (kit.VBA_DIR / "modGSTW_UI.bas").read_text(encoding="utf-8")
    report = _vba_proc(ui, "Public Sub ReportError(", "\nEnd Sub")
    assert "shown = PlainMessage(message)" in report
    assert 'AuditLog "ERROR " & step, logged' in report


def test_mapping_error_stops_finish_instead_of_reporting_zero_remaining():
    """Deleting tblHeaderMap makes ApplyMappingList's RequireTbl raise. That
    error must reach FinishHistory's Fail handler so the user sees a stop, and
    it must never fall out as '0 headings remaining' or a silent success."""
    text = (kit.VBA_DIR / "modGSTW_History.bas").read_text(encoding="utf-8")
    apply = _vba_proc(text, "Private Function ApplyMappingList()", "\nEnd Function")
    finish = _vba_proc(text, "Public Sub FinishHistory(", "\nEnd Sub")

    # The only value ApplyMappingList returns is the real remaining count;
    # there is no `ApplyMappingList = 0` escape on the error path.
    assert "ApplyMappingList = 0" not in apply
    assert re.findall(r"^\s*ApplyMappingList = .*$", apply, re.MULTILINE) == [
        '    ApplyMappingList = CountStatus("Needs mapping")'
    ]

    # The mapping error is raised only after the re-entry guard and events
    # are restored, so Finish can be run again after the error.
    raise_line = 'Err.Raise vbObjectError + 7001, "ApplyMappingList", failMessage'
    assert apply.index("failMessage = Err.Description") < apply.index("Err.Clear")
    assert apply.index("Application.EnableEvents = prevEvents") < apply.index(raise_line)
    assert apply.index("inMappingApply = False") < apply.index(raise_line)

    # FinishHistory arms its handler before it can call ApplyMappingList, and
    # the Fail handler reports the stop (one ERROR Finish audit row).
    assert "On Error GoTo Fail" in finish
    call = finish.index("remaining = ApplyMappingList()")
    assert finish.index("On Error GoTo Fail") < call
    fail = finish[finish.index("\nFail:"):]
    assert "ReportError" in fail

    # The error fires before Memory is loaded, learned or saved, so a failed
    # mapping leaves Memory untouched (0 new rows).
    for memory_step in ("EnsureMemoryLoaded", "LearnHistory(", "SaveMemory"):
        assert call < finish.index(memory_step), memory_step


def test_mapping_failure_with_empty_description_still_reraises():
    """Err.Raise with an empty description must not look like success: a
    separate failure flag arms the re-raise and the message falls back to a
    non-empty one, so Finish cannot go on as though every heading mapped."""
    text = (kit.VBA_DIR / "modGSTW_History.bas").read_text(encoding="utf-8")
    apply = _vba_proc(text, "Private Function ApplyMappingList()", "\nEnd Function")
    fail = apply[apply.index("\nFail:"):]
    done = apply[apply.index("\nDone:"):]
    raise_line = 'Err.Raise vbObjectError + 7001, "ApplyMappingList", failMessage'

    assert "Dim failed As Boolean" in apply

    # Failure is recorded before Err.Clear, and never inferred from the text.
    assert "failed = True" in fail
    assert fail.index("failed = True") < fail.index("Err.Clear")
    assert "Len(failMessage) > 0" not in apply
    assert "If failed Then" in done
    assert done.index("If failed Then") < done.index(raise_line)

    # An empty description gets a guaranteed non-empty fallback before the
    # error state is cleared, so the caller never sees an empty message.
    assert "If Len(failMessage) = 0 Then" in fail
    assert '"Mapping failed (error " & Err.Number' in fail
    assert fail.index('"Mapping failed (error " & Err.Number') < \
        fail.index("Err.Clear")


def test_finish_and_scan_stop_on_old_template_with_accountant_words():
    """Old-template workbooks (no History tables) stop Finish and Scan before
    LoadHeaderMap with the same plain, three-part accountant message - never
    the technical RequireTbl text."""
    text = (kit.VBA_DIR / "modGSTW_History.bas").read_text(encoding="utf-8")
    check = "If Tbl(T_HISTORY) Is Nothing Or Tbl(T_HEADERMAP) Is Nothing Then"

    finish = _vba_proc(text, "Public Sub FinishHistory(", "\nEnd Sub")
    assert check in finish
    assert finish.index(check) < finish.index("LoadHeaderMap")
    assert finish.index(check) < finish.index("ApplyMappingList")
    assert "WarnOldTemplate" in finish

    scan = _vba_proc(text, "Private Sub RunScan(", "\nEnd Sub")
    assert check in scan
    assert "WarnOldTemplate" in scan
    # The guard must run before the RequireTbl calls that would otherwise
    # raise the technical missing-table error.
    assert scan.index(check) < scan.index("RequireTbl")

    words = _vba_proc(text, "Private Sub WarnOldTemplate()", "\nEnd Sub")
    assert "older template" in words
    assert "Download the current template" in words
    assert "Eat old workpapers" in words
    for leak in ("RequireTbl", "tblHeaderMap"):
        assert leak not in words


def test_user_error_text_no_longer_says_fix_the_message():
    for path in sorted(kit.VBA_DIR.glob("*.bas")):
        assert "Fix the message" not in path.read_text(encoding="utf-8")


def test_guide_starts_with_the_old_workpapers_note(workbook):
    guide = workbook[builder.GUIDE]
    values = [guide.cell(row=r, column=2).value for r in range(1, 12)]
    assert "Start here with old workpapers" in values
    note_row = values.index("Start here with old workpapers") + 1
    body = guide.cell(row=note_row + 1, column=2).value
    assert body.count("\n") == 2, "the note must be three lines"
