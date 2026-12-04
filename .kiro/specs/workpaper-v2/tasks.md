# Tasks: Workpaper v2

Deadline order for Kiroween (2026-12-05 11:00 NZT). Each task ends green on
`python -m pytest -q` and `python scripts/kiro_guard.py` (the Stop hooks enforce both).

## Now
- [ ] 0. **Verify first, in Excel** (10 minutes): type `400` into a Coding Code cell written by
      a macro; does Account fill? Run Auto-code after typing a code; does it survive? Import a
      CSV with two identical coffee lines and no balance column; are both kept? Record the
      three answers in `docs/WINDOWS_RUN_SHEET.md`. They decide whether V1.4 / V1.1 / V2 are
      fixes or no-ops. _(design §2 items 1–3)_
- [x] 1. V1: Change handler on Coding (in `ThisWorkbook.cls` → `Workbook_SheetChange`,
      filtered to `tblCoding[Code]`), skip rule in `AutoCode`/`CodeWithLLM`, Code dropdown in
      `builder._coding_sheet`, text write for codes. Contract tests. _(V1.1–V1.4)_ (cc19cb0)
- [x] 2. V2: fingerprint + occurrence counter in `ImportBankFile`. Test with the run-sheet
      fixture. _(V2.1, V2.2)_ (20eaa03)
- [x] 3. V3: Unicode-aware `NormaliseMemo`; prefix passes in `LearnedCode`; conflict Reason
      lists both codes with use counts (`Choose: A (10×) or B (1×)`). _(V3.1–V3.3, R5.4)_ (85244a0)
- [x] 3b. V10: `Judgement` column in `tblCOA` (builder `COA_COLS` + contract test), keyword hits
      on Judgement accounts go to Review, Insurance = Standard + Judgement, add Life insurance
      (Exempt). _(V10)_ (21eb708)
- [ ] 4. Eat old workpapers — `../historical-workpaper-import/tasks.md` 1–8, with the
      "Add as new account" choice. _(R1–R7, V4)_
- [ ] 4b. **Headless mode (V11)** so real Excel can be driven end to end by
      `scripts/excel_e2e.py` (COM). Without it, the first time the macros truly run is on camera.
- [ ] 4c. Real-Excel end-to-end run (`scripts/excel_e2e.py`, Kiro): compile → eat old
      workpapers → import → auto-code → build → assert; one planted failure must turn it red.
- [x] 5. Demo video shot 2a and README Quick start "Start with your old workpapers". (README)

## V11 Headless mode (requirement)
- V11.1 `modGSTW_UI` SHALL expose `Public GSTW_Headless As Boolean`. While it is True, every
  `MsgBox`, `InputBox`, `ShowSummary`, `ReportError` and file picker SHALL NOT show UI: the
  message is written to `tblAudit` (Action `Headless`) and the caller receives it as the
  function result. A modal box blocks COM forever, so no module may call `MsgBox`/`InputBox`
  directly; a contract test SHALL fail on any direct call outside `modGSTW_UI`.
- V11.2 Path-taking twins, each returning its summary text, or `"ERROR: <step>: <detail>"`
  instead of raising:
  `GSTW_ImportBankFileFrom(path)`, `GSTW_EatOldWorkpapersFrom(paths)` (`|`-separated files or
  one folder), `GSTW_FinishHistoryNow()`, `GSTW_AutoCodeNow()`, `GSTW_BuildWorkpaperNow()`.
  The button macros only pick the file, then call the twin, so the two paths cannot diverge.
- V11.3 Answers to the one-time mapping list are given by writing `tblHeaderMap[Code]` (and
  `New Type`/`New GST`) cells, exactly what a person does, then `GSTW_FinishHistoryNow()`.

## Next (after the deadline)
- [ ] 6. V5 client folder. - [ ] 7. V6 one memory engine. - [ ] 8. V7 bank memo + period
      check. - [ ] 9. V8 speed. - [ ] 10. V9 add-in. - [ ] 11. `../send-and-file/`.
