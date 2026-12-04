"""Contract tests for the Home/History macro entry points and workbook events.

The macros cannot be run on Linux, so these tests pin the source contract the
clicks depend on. Every macro is a complete step: it calls the one routine it
names, it does not run a step that needs a click of its own, and its cancel /
empty / failure paths stop without touching the workpaper.

The negative tests are the important half: a wrapper that silently falls
through, a zero-row import that still codes and builds, an empty LLM queue that
still asks for money, a save that cancels, or a mapping edit that re-enters
itself would all look fine in a screenshot.
"""

import re

import pytest

from gst_workpaper import kit

VBA = kit.VBA_DIR
MAIN = VBA / "modGSTW_Main.bas"
HISTORY = VBA / "modGSTW_History.bas"
THIS_WORKBOOK = VBA / "ThisWorkbook.cls"

# (source file, Public Sub name, the one call the wrapper must make)
BUTTON_MACROS = [
    (MAIN, "GSTW_ImportBankFile", "ImportBankFile(CStr(picked))"),
    (MAIN, "GSTW_AutoCode", "AutoCode()"),
    (MAIN, "GSTW_LLMCode", "CodeWithLLM()"),
    (MAIN, "GSTW_BuildWorkpaper", "BuildWorkpaper()"),
    (MAIN, "GSTW_RunAll", "AutoCode()"),
    (MAIN, "GSTW_MarkReviewed", "MarkSelectedReviewed()"),
    (MAIN, "GSTW_LearnNow", "LearnFromWorkpaper()"),
    (MAIN, "GSTW_ClearKey", 'CfgSet "Cfg_LLMKey", ""'),
    (MAIN, "GSTW_Recalc", "Recalculate"),
    (HISTORY, "GSTW_EatOldWorkpapers", "EatOldWorkpapers"),
    (HISTORY, "GSTW_HistoryScanAgain", "ScanAgain"),
    (HISTORY, "GSTW_HistoryFinish", "FinishHistory"),
]


def _source(path):
    return path.read_text(encoding="utf-8")


def _proc(text, marker, ender="\nEnd Sub"):
    start = text.index(marker)
    return text[start:text.index(ender, start)]


def _if_block(text, condition):
    """The body of the first ``If <condition> ... End If`` block."""
    start = text.index(condition)
    match = re.search(r"\n[ \t]*End If", text[start:])
    assert match, f"no End If after {condition!r}"
    return text[start:start + match.start()]


@pytest.mark.parametrize(
    "path,macro,step_call", BUTTON_MACROS, ids=[row[1] for row in BUTTON_MACROS]
)
def test_each_button_macro_is_public_and_calls_its_own_step(path, macro, step_call):
    proc = _proc(_source(path), f"Public Sub {macro}()")

    assert step_call in proc
    # Every MAIN click is bracketed by an error handler, except ClearKey,
    # which confirms before it touches anything (its handler starts after the
    # prompt). The History wrappers delegate to a routine that has the handler.
    assert "On Error GoTo Fail" in proc or macro == "GSTW_ClearKey" or path == HISTORY
    assert "Private Sub" not in proc


def test_eat_old_workpapers_macro_delegates_and_stops_on_cancel_or_failure():
    wrapper = _proc(_source(HISTORY), "Public Sub GSTW_EatOldWorkpapers()")
    assert re.search(r"^\s+EatOldWorkpapers\s*$", wrapper, re.MULTILINE)
    for forbidden in ("RunScan", "FinishHistory", "ImportBankFile", "AutoCode"):
        assert forbidden not in wrapper

    eat = _proc(_source(HISTORY), "Public Sub EatOldWorkpapers()")
    cancel = "If Len(folder) = 0 Then Exit Sub"
    assert cancel in eat
    assert eat.index(cancel) < eat.index("RunScan folder")

    fail = eat[eat.index("\nFail:"):]
    assert fail.index("RestoreApp") < fail.index('ReportError "Eat old workpapers"')


def test_scan_again_macro_asks_for_a_folder_instead_of_scanning_an_empty_one():
    wrapper = _proc(_source(HISTORY), "Public Sub GSTW_HistoryScanAgain()")
    assert re.search(r"^\s+ScanAgain\s*$", wrapper, re.MULTILINE)

    scan = _proc(_source(HISTORY), "Public Sub ScanAgain()")
    assert "If Len(lastFolder) = 0 Then" in scan
    empty = _if_block(scan, "If Len(lastFolder) = 0 Then")
    assert "EatOldWorkpapers" in empty
    assert "RunScan" not in empty
    assert scan.index("If Len(lastFolder) = 0 Then") < scan.index("RunScan lastFolder")

    fail = scan[scan.index("\nFail:"):]
    assert fail.index("RestoreApp") < fail.index('ReportError "Scan again"')


def test_history_finish_macro_finishes_and_never_scans_or_imports():
    wrapper = _proc(_source(HISTORY), "Public Sub GSTW_HistoryFinish()")
    assert re.search(r"^\s+FinishHistory\s*$", wrapper, re.MULTILINE)
    for forbidden in (
        "RunScan",
        "EatOldWorkpapers",
        "ImportBankFile",
        "AutoCode",
        "CodeWithLLM",
    ):
        assert forbidden not in wrapper

    finish = _proc(_source(HISTORY), "Public Sub FinishHistory(")
    fail = finish[finish.index("\nFail:"):]
    assert 'ReportError "Finish the old workpapers"' in fail


def test_import_macro_codes_and_builds_only_after_rows_landed():
    proc = _proc(_source(MAIN), "Public Sub GSTW_ImportBankFile()")

    assert "result = ImportBankFile(CStr(picked))" in proc
    landed = _if_block(proc, "If LastImportCount > 0 Then")
    assert "AutoCode()" in landed
    assert "BuildWorkpaper()" in landed
    assert proc.index("If LastImportCount > 0 Then") < proc.index("AutoCode()")

    # Import is not the paid step: the model only runs from its own button.
    assert "CodeWithLLM" not in proc
    assert "Confirm" not in proc


def test_import_macro_cancel_and_zero_rows_leave_the_workpaper_alone():
    proc = _proc(_source(MAIN), "Public Sub GSTW_ImportBankFile()")

    cancel = "If Len(CStr(picked)) = 0 Then Exit Sub"
    assert "If VarType(picked) = vbBoolean Then Exit Sub" in proc
    assert proc.index("GetOpenFilename") < proc.index(cancel) < proc.index("BusyBegin")

    # Code and build sit inside the row guard, so an empty file cannot start
    # them; it only reports the import result.
    landed = _if_block(proc, "If LastImportCount > 0 Then")
    outside = proc.replace(landed, "")
    assert "AutoCode()" not in outside
    assert "BuildWorkpaper()" not in outside

    fail = proc[proc.index("\nFail:"):]
    assert fail.index("BusyEnd") < fail.index('ReportError "Import bank file"')


def test_auto_code_macro_runs_rules_only():
    proc = _proc(_source(MAIN), "Public Sub GSTW_AutoCode()")

    assert "result = AutoCode()" in proc
    assert 'ShowSummary "Auto-code"' in proc
    assert "RefreshStatus" in proc
    for forbidden in ("CodeWithLLM", "ImportBankFile", "BuildWorkpaper", "Confirm"):
        assert forbidden not in proc

    fail = proc[proc.index("\nFail:"):]
    assert fail.index("BusyEnd") < fail.index('ReportError "Auto-code with rules"')


def test_llm_macro_sends_nothing_when_empty_and_asks_before_paying():
    proc = _proc(_source(MAIN), "Public Sub GSTW_LLMCode()")

    empty = _if_block(proc, "If pending = 0 Then")
    assert "Nothing was sent." in empty
    assert "Exit Sub" in empty

    assert proc.index("If pending = 0 Then") < proc.index("If Not Confirm(")
    refusal = _if_block(proc, "If Not Confirm(")
    assert "Exit Sub" in refusal
    assert proc.index("If Not Confirm(") < proc.index("result = CodeWithLLM()")
    assert "ImportBankFile" not in proc
    assert "BuildWorkpaper" not in proc


def test_build_macro_builds_and_checks_only():
    proc = _proc(_source(MAIN), "Public Sub GSTW_BuildWorkpaper()")

    assert "result = BuildWorkpaper()" in proc
    assert "checks = CheckSummary()" in proc
    assert 'ShowSummary "Workpaper"' in proc
    for forbidden in (
        "ImportBankFile",
        "AutoCode",
        "CodeWithLLM",
        "LearnFromWorkpaper",
    ):
        assert forbidden not in proc


def test_run_all_macro_never_imports_and_asks_before_the_paid_model():
    proc = _proc(_source(MAIN), "Public Sub GSTW_RunAll()")

    assert "ImportBankFile" not in proc
    assert proc.index("result = AutoCode()") < proc.index("CodeWithLLM()")
    assert proc.index("CodeWithLLM()") < proc.index("BuildWorkpaper()")

    key_check = proc.index('If Len(CfgText("Cfg_LLMKey")) > 0 Then')
    confirm = proc.index("If Confirm(")
    llm = proc.index("CodeWithLLM()")
    assert key_check < confirm < llm
    assert "No API key in Setup" in proc


def test_mark_reviewed_macro_reports_only_when_rows_changed():
    proc = _proc(_source(MAIN), "Public Sub GSTW_MarkReviewed()")

    assert "result = MarkSelectedReviewed()" in proc
    changed = _if_block(proc, "If Len(result) > 0 Then")
    assert 'ShowSummary "Review"' in changed
    assert "RefreshStatus" in changed

    # A wrong-sheet selection returns an empty result: no success popup.
    outside = proc.replace(changed, "")
    assert "ShowSummary" not in outside

    fail = proc[proc.index("\nFail:"):]
    assert 'ReportError "Mark reviewed"' in fail


def test_learn_now_macro_uses_memory_as_it_stands():
    proc = _proc(_source(MAIN), "Public Sub GSTW_LearnNow()")

    assert "result = LearnFromWorkpaper()" in proc
    # reload=True would resurrect a row the accountant deleted from Memory.
    assert "LearnFromWorkpaper(True)" not in proc
    assert 'ShowSummary "Learn"' in proc
    assert proc.index("BusyBegin") < proc.index("LearnFromWorkpaper()")
    assert proc.index("LearnFromWorkpaper()") < proc.index("BusyEnd")

    fail = proc[proc.index("\nFail:"):]
    assert fail.index("BusyEnd") < fail.index('ReportError "Learn from this workpaper"')


def test_clear_key_macro_confirms_before_clearing_and_audits():
    proc = _proc(_source(MAIN), "Public Sub GSTW_ClearKey()")

    clear = 'CfgSet "Cfg_LLMKey", ""'
    assert "If Not Confirm(" in proc
    refusal = _if_block(proc, "If Not Confirm(")
    assert "Exit Sub" in refusal
    assert proc.index("If Not Confirm(") < proc.index(clear)
    assert 'AuditLog "Key"' in proc
    assert 'ShowSummary "Clear API key"' in proc
    assert "RefreshStatus" in proc


def test_recalc_macro_only_recalculates():
    proc = _proc(_source(MAIN), "Public Sub GSTW_Recalc()")

    assert "Recalculate" in proc
    for forbidden in (
        "ImportBankFile",
        "AutoCode",
        "CodeWithLLM",
        "BuildWorkpaper",
        "LearnFromWorkpaper",
    ):
        assert forbidden not in proc

    fail = proc[proc.index("\nFail:"):]
    assert fail.index("BusyEnd") < fail.index('ReportError "Recalculate"')


def test_workbook_open_draws_both_button_sets_and_runs_no_step():
    proc = _proc(_source(THIS_WORKBOOK), "Private Sub Workbook_Open()")

    assert proc.count("EnsureButtons") == 2
    assert "EnsureButtons SHEET_HISTORY" in proc
    assert "Recalculate" in proc
    assert "RefreshStatus" in proc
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
        assert forbidden not in proc, f"opening the workbook ran {forbidden}"


def test_workbook_before_save_only_refreshes_status_and_never_cancels():
    proc = _proc(_source(THIS_WORKBOOK), "Private Sub Workbook_BeforeSave(")

    assert "RefreshStatus" in proc
    assert "On Error Resume Next" in proc
    assert "On Error GoTo 0" in proc
    # A status refresh must not veto the save or start any workbook step.
    assert "Cancel = True" not in proc
    for forbidden in (
        "ImportBankFile",
        "AutoCode",
        "CodeWithLLM",
        "BuildWorkpaper",
        "LearnFromWorkpaper",
        "MsgBox",
        "GSTW_",
        "ThisWorkbook.Save",
        "ActiveWorkbook.Save",
    ):
        assert forbidden not in proc


def test_history_sheet_change_reentry_guard_prevents_recursion():
    history = _source(HISTORY)
    handler = _proc(history, "Public Sub HistorySheetChange(")
    apply = _proc(history, "Private Function ApplyMappingList()", "\nEnd Function")

    # Positive: only a Code-column edit on the header map triggers a pass.
    assert "Set mapTable = Tbl(T_HEADERMAP)" in handler
    assert 'codeColumn = ColIdx(mapTable, "Code")' in handler
    assert "Application.Intersect(Target, mapTable.DataBodyRange.Columns(codeColumn))" in handler
    assert handler.index("If hit Is Nothing Then Exit Sub") < handler.index("ApplyMappingList")
    assert handler.count("ApplyMappingList") == 1
    assert "MsgBox" not in handler

    # Negative: the pass refuses to re-enter itself and turns our own writes
    # away from Workbook_SheetChange before the first table write.
    assert apply.index("If inMappingApply Then Exit Function") < \
        apply.index("inMappingApply = True")
    assert apply.index("Application.EnableEvents = False") < \
        apply.index("Set mapTable = RequireTbl(T_HEADERMAP)")

    # Both the guard and events are restored on the way out, even on failure.
    done = apply[apply.index("\nDone:"):]
    assert done.index("Application.EnableEvents = prevEvents") < \
        done.index("inMappingApply = False")
    assert done.index("inMappingApply = False") < done.index("If failed Then")
    assert "Err.Clear" in handler[handler.index("\nFail:"):]
