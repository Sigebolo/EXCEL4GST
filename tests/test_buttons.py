"""Contract tests for the Home and History buttons.

The buttons are drawn by ``modGSTW_UI`` when the workbook opens, so they cannot
be clicked on Linux. These tests pin the two things a click depends on: the
caption -> macro table the drawing code reads, and the macro it points at. The
negative tests prove the wiring refuses the failure modes that look fine in a
screenshot: a button aimed at a missing/private macro, an action that runs a
step it must not run, or a step that runs before its confirmation.
"""

import re
import zipfile

import pytest
from openpyxl import load_workbook

from gst_workpaper import builder, kit

VBA = kit.VBA_DIR
UI = VBA / "modGSTW_UI.bas"
MAIN = VBA / "modGSTW_Main.bas"
HISTORY = VBA / "modGSTW_History.bas"
RULES = VBA / "modGSTW_Rules.bas"
THIS_WORKBOOK = VBA / "ThisWorkbook.cls"

HOME_ACTIONS = [
    ("0   Eat old workpapers", "GSTW_EatOldWorkpapers"),
    ("1   Import bank file", "GSTW_ImportBankFile"),
    ("2   Auto-code with rules", "GSTW_AutoCode"),
    ("3   Code the rest with the LLM", "GSTW_LLMCode"),
    ("4   Build workpaper and checks", "GSTW_BuildWorkpaper"),
    ("Run steps 2-4", "GSTW_RunAll"),
    ("Mark selected rows as reviewed", "GSTW_MarkReviewed"),
    ("Learn from this workpaper", "GSTW_LearnNow"),
    ("Clear the API key from this workbook", "GSTW_ClearKey"),
    ("Recalculate", "GSTW_Recalc"),
]
HISTORY_ACTIONS = [
    ("Scan again", "GSTW_HistoryScanAgain"),
    ("Finish", "GSTW_HistoryFinish"),
]

BUTTONS = [
    ("btn-home-eat", "home", *HOME_ACTIONS[0]),
    ("btn-home-import", "home", *HOME_ACTIONS[1]),
    ("btn-home-autocode", "home", *HOME_ACTIONS[2]),
    ("btn-home-llm", "home", *HOME_ACTIONS[3]),
    ("btn-home-build", "home", *HOME_ACTIONS[4]),
    ("btn-home-runall", "home", *HOME_ACTIONS[5]),
    ("btn-home-markreviewed", "home", *HOME_ACTIONS[6]),
    ("btn-home-learn", "home", *HOME_ACTIONS[7]),
    ("btn-home-clearkey", "home", *HOME_ACTIONS[8]),
    ("btn-home-recalc", "home", *HOME_ACTIONS[9]),
    ("btn-history-scan", "history", *HISTORY_ACTIONS[0]),
    ("btn-history-finish", "history", *HISTORY_ACTIONS[1]),
]
BUTTON_IDS = [row[0] for row in BUTTONS]

ACTION_PAIR = re.compile(r'Array\("([^"]+)",\s*"([^"]+)"\)')
PUBLIC_PROC = re.compile(r"^Public (?:Sub|Function)\s+(\w+)\s*\(", re.MULTILINE)
PRIVATE_PROC = re.compile(r"^Private (?:Sub|Function)\s+(\w+)\s*\(", re.MULTILINE)


@pytest.fixture
def workbook(tmp_path):
    path = builder.build_workbook(tmp_path / "workpaper.xlsx")
    return load_workbook(path)


def _source(path):
    return path.read_text(encoding="utf-8")


def _proc(text, marker, ender):
    start = text.index(marker)
    return text[start:text.index(ender, start)]


def _action_sets(ui=None):
    """Return (home, history) as ordered (caption, macro) pairs."""
    ui = _source(UI) if ui is None else ui
    block = _proc(ui, "Private Function Actions(", "\nEnd Function")
    history_start = block.index("Case SHEET_HISTORY")
    history_end = block.index("End Select", history_start)
    history = ACTION_PAIR.findall(block[history_start:history_end])
    home = ACTION_PAIR.findall(block[history_end:])
    return home, history


def _public_procs():
    found = {}
    for path in sorted(VBA.glob("*.bas")):
        for name in PUBLIC_PROC.findall(_source(path)):
            found.setdefault(name, []).append(path.name)
    return found


def _private_procs():
    found = {}
    for path in sorted(VBA.glob("*.bas")):
        for name in PRIVATE_PROC.findall(_source(path)):
            found.setdefault(name, []).append(path.name)
    return found


def _validate_buttons(home, history, public_procs, private_procs):
    """The shared reference check: a broken table must raise, not pass."""
    assert home == HOME_ACTIONS
    assert history == HISTORY_ACTIONS

    pairs = home + history
    captions = [caption for caption, _ in pairs]
    macros = [macro for _, macro in pairs]
    assert len(set(captions)) == len(captions), "two buttons share a caption"
    assert len(set(macros)) == len(macros), "two buttons share a macro"

    for caption, macro in pairs:
        assert macro in public_procs, f"{macro} is not a Public Sub/Function"
        assert len(public_procs[macro]) == 1, f"{macro} is defined more than once"
        assert macro not in private_procs, f"{macro} is Private and cannot be clicked"
        assert "_" not in caption, f"button caption leaks a code name: {caption!r}"
        assert "GSTW_" not in caption and "modGSTW" not in caption


@pytest.mark.parametrize("button_id,sheet,caption,macro", BUTTONS, ids=BUTTON_IDS)
def test_button_positive_is_wired_to_a_public_macro(button_id, sheet, caption, macro):
    home, history = _action_sets()
    pairs = home if sheet == "home" else history
    expected = HOME_ACTIONS if sheet == "home" else HISTORY_ACTIONS

    assert (caption, macro) in pairs
    assert pairs.index((caption, macro)) == expected.index((caption, macro))

    public = _public_procs()
    assert macro in public, f"{button_id} points at a macro that does not exist"
    assert len(public[macro]) == 1


@pytest.mark.parametrize("button_id,sheet,caption,macro", BUTTONS, ids=BUTTON_IDS)
def test_button_negative_cannot_wire_to_a_private_or_missing_macro(
    button_id, sheet, caption, macro
):
    """A private/missing target is the click that does nothing: refuse it."""
    public = _public_procs()
    private = _private_procs()

    assert macro in public
    assert macro not in private, f"{button_id} targets a Private routine"
    assert len(public[macro]) == 1
    assert not re.search(rf"\b{re.escape(macro)}\b", caption)


def test_button_sets_are_complete_unique_and_ordered():
    home, history = _action_sets()
    _validate_buttons(home, history, _public_procs(), _private_procs())


def test_button_contract_checker_rejects_a_missing_macro():
    """The negative check has teeth: a broken table must fail it."""
    broken = list(HOME_ACTIONS)
    broken[9] = ("Recalculate", "GSTW_DoesNotExist")
    with pytest.raises(AssertionError):
        _validate_buttons(broken, HISTORY_ACTIONS, _public_procs(), _private_procs())


def test_button_contract_checker_rejects_a_duplicate_action():
    broken = list(HOME_ACTIONS)
    broken[9] = broken[8]
    with pytest.raises(AssertionError):
        _validate_buttons(broken, HISTORY_ACTIONS, _public_procs(), _private_procs())


def test_ensure_buttons_draws_every_action_once_with_its_macro():
    ensure = _proc(_source(UI), "Public Sub EnsureButtons(", "\nEnd Sub")

    assert "rowsWithButtons = Array(12, 14, 16, 18, 20, 22, 24, 26, 28, 30)" in ensure
    assert "rowsWithButtons = Array(4, 6)" in ensure
    assert "spec = Actions(ws)" in ensure
    assert "shp.OnAction = CStr(spec(i)(1))" in ensure
    assert ensure.count(".OnAction") == 1

    # Only our own shapes are removed; a user drawing is left alone.
    assert "If Left$(ws.Shapes(i).Name, Len(SHAPE_PREFIX)) = SHAPE_PREFIX Then" in ensure

    # Any other sheet is refused, not drawn on (negative).
    assert ensure.count("Case Else") >= 2
    assert ensure.count("Exit Sub") >= 2


def test_history_activation_redraws_the_history_buttons_not_the_home_set():
    activate = _proc(_source(HISTORY), "Private Sub ActivateHistory()", "\nEnd Sub")
    calls = re.findall(r"EnsureButtons[^\n]*", activate)
    assert calls == ["EnsureButtons SHEET_HISTORY"]


def test_workbook_open_draws_buttons_but_never_runs_a_step():
    open_proc = _proc(_source(THIS_WORKBOOK), "Private Sub Workbook_Open()", "\nEnd Sub")

    assert "EnsureButtons" in open_proc
    assert "EnsureButtons SHEET_HISTORY" in open_proc
    assert "Recalculate" in open_proc
    assert "RefreshStatus" in open_proc

    for forbidden in (
        "GSTW_EatOldWorkpapers",
        "GSTW_ImportBankFile",
        "GSTW_AutoCode",
        "GSTW_LLMCode",
        "GSTW_BuildWorkpaper",
        "GSTW_RunAll",
        "GSTW_MarkReviewed",
        "GSTW_LearnNow",
        "GSTW_ClearKey",
    ):
        assert forbidden not in open_proc, f"opening the workbook ran {forbidden}"


def test_import_button_cancels_without_importing():
    proc = _proc(_source(MAIN), "Public Sub GSTW_ImportBankFile()", "\nEnd Sub")

    call = "result = ImportBankFile("
    assert "GetOpenFilename" in proc
    assert call in proc
    assert proc.index("GetOpenFilename") < proc.index(call)
    cancel = proc[proc.index("GetOpenFilename"):proc.index(call)]
    assert "If VarType(picked) = vbBoolean Then Exit Sub" in cancel
    assert "If Len(CStr(picked)) = 0 Then Exit Sub" in cancel


def test_auto_code_button_uses_rules_only():
    proc = _proc(_source(MAIN), "Public Sub GSTW_AutoCode()", "\nEnd Sub")

    assert "AutoCode()" in proc
    # Rules must never spend money on the paid model.
    assert "CodeWithLLM" not in proc
    assert "Confirm" not in proc


def test_llm_button_confirms_before_sending_and_skips_an_empty_queue():
    proc = _proc(_source(MAIN), "Public Sub GSTW_LLMCode()", "\nEnd Sub")

    assert "If pending = 0 Then" in proc
    assert "Nothing was sent." in proc
    assert "If Not Confirm(" in proc
    assert proc.index("If pending = 0 Then") < proc.index("If Not Confirm(")
    assert proc.index("If Not Confirm(") < proc.index("CodeWithLLM()")

    between = proc[proc.index("If Not Confirm("):proc.index("CodeWithLLM()")]
    assert "Exit Sub" in between


def test_build_button_only_builds_and_checks():
    proc = _proc(_source(MAIN), "Public Sub GSTW_BuildWorkpaper()", "\nEnd Sub")

    assert "BuildWorkpaper()" in proc
    assert "CheckSummary()" in proc
    for forbidden in ("ImportBankFile", "AutoCode", "CodeWithLLM"):
        assert forbidden not in proc


def test_run_all_button_runs_steps_two_to_four_in_order():
    proc = _proc(_source(MAIN), "Public Sub GSTW_RunAll()", "\nEnd Sub")

    assert "ImportBankFile" not in proc
    assert proc.index("AutoCode()") < proc.index("CodeWithLLM()")
    assert proc.index("CodeWithLLM()") < proc.index("BuildWorkpaper()")

    # The paid model only runs after the key check and a yes.
    key_check = proc.index('If Len(CfgText("Cfg_LLMKey")) > 0 Then')
    confirm = proc.index("If Confirm(")
    llm = proc.index("CodeWithLLM()")
    assert key_check < confirm < llm
    assert "No API key in Setup" in proc


def test_mark_reviewed_button_refuses_when_coding_is_not_the_selection():
    proc = _proc(_source(RULES), "Public Function MarkSelectedReviewed()", "\nEnd Function")

    guard = "If ActiveSheet.Name <> coding.Parent.Name Then"
    assert guard in proc
    assert proc.index(guard) < proc.index('MsgBox "Select the row(s)')
    assert proc.index('MsgBox "Select the row(s)') < proc.index('SetCell coding, i, "Status"')

    # A row with no code is not marked reviewed.
    assert 'If Len(CellText(coding, i, "Code")) > 0 Then' in proc
    assert proc.index('If Len(CellText(coding, i, "Code")) > 0 Then') < \
        proc.index('SetCell coding, i, "Status"')


def test_learn_button_learns_from_the_current_memory_without_reloading():
    proc = _proc(_source(MAIN), "Public Sub GSTW_LearnNow()", "\nEnd Sub")

    assert "LearnFromWorkpaper()" in proc
    assert "LearnFromWorkpaper(True)" not in proc


def test_clear_key_button_requires_confirmation_before_clearing():
    proc = _proc(_source(MAIN), "Public Sub GSTW_ClearKey()", "\nEnd Sub")

    assert "If Not Confirm(" in proc
    clear = 'CfgSet "Cfg_LLMKey", ""'
    assert clear in proc
    assert proc.index("If Not Confirm(") < proc.index(clear)
    between = proc[proc.index("If Not Confirm("):proc.index(clear)]
    assert "Exit Sub" in between
    assert 'AuditLog "Key"' in proc


def test_recalculate_button_only_recalculates():
    proc = _proc(_source(MAIN), "Public Sub GSTW_Recalc()", "\nEnd Sub")

    assert "Recalculate" in proc
    for forbidden in (
        "ImportBankFile",
        "AutoCode",
        "CodeWithLLM",
        "BuildWorkpaper",
        "LearnFromWorkpaper",
    ):
        assert forbidden not in proc


def test_eat_old_workpapers_cancels_without_scanning():
    proc = _proc(_source(HISTORY), "Public Sub EatOldWorkpapers()", "\nEnd Sub")

    assert "folder = PickSources()" in proc
    assert "If Len(folder) = 0 Then Exit Sub" in proc
    assert proc.index("If Len(folder) = 0 Then Exit Sub") < proc.index("RunScan folder")


def test_history_buttons_delegate_to_scan_and_finish():
    history = _source(HISTORY)

    eat = _proc(history, "Public Sub GSTW_EatOldWorkpapers()", "\nEnd Sub")
    scan = _proc(history, "Public Sub GSTW_HistoryScanAgain()", "\nEnd Sub")
    finish = _proc(history, "Public Sub GSTW_HistoryFinish()", "\nEnd Sub")

    assert "EatOldWorkpapers" in eat
    assert "ScanAgain" in scan
    assert "FinishHistory" in finish


def test_home_note_matches_the_run_all_button_label(workbook):
    note = workbook[builder.HOME]["B11"].value
    assert "Run steps 2-4" in note
    assert "1-4" not in note


def test_no_ribbon_xml_is_shipped_so_the_drawn_buttons_are_the_only_ui(tmp_path):
    path = builder.build_workbook(tmp_path / "workpaper.xlsx")
    with zipfile.ZipFile(path) as archive:
        names = [name.lower() for name in archive.namelist()]
    assert not any("customui" in name or "ribbon" in name for name in names)

    for path in sorted(VBA.glob("*.bas")):
        text = _source(path)
        assert "customUI" not in text
        assert "onLoad" not in text
