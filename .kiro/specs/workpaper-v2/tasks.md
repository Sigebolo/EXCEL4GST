# Tasks: Workpaper v2

Deadline order for Kiroween (2026-12-05 11:00 NZT). Each task ends green on
`python -m pytest -q` and `python scripts/kiro_guard.py` (the Stop hooks enforce both).

## Now
- [ ] 0. **Verify first, in Excel** (10 minutes): type `400` into a Coding Code cell written by
      a macro; does Account fill? Run Auto-code after typing a code; does it survive? Import a
      CSV with two identical coffee lines and no balance column; are both kept? Record the
      three answers in `docs/WINDOWS_RUN_SHEET.md`. They decide whether V1.4 / V1.1 / V2 are
      fixes or no-ops. _(design §2 items 1–3)_
- [ ] 1. V1: Change handler on Coding (in `ThisWorkbook.cls` → `Workbook_SheetChange`,
      filtered to `tblCoding[Code]`), skip rule in `AutoCode`/`CodeWithLLM`, Code dropdown in
      `builder._coding_sheet`, text write for codes. Contract tests. _(V1.1–V1.4)_
- [ ] 2. V2: fingerprint + occurrence counter in `ImportBankFile`. Test with the run-sheet
      fixture. _(V2.1, V2.2)_
- [ ] 3. V3: Unicode-aware `NormaliseMemo`; prefix passes in `LearnedCode`; conflict Reason
      lists both codes with use counts (`Choose: A (10×) or B (1×)`). _(V3.1–V3.3, R5.4)_
- [ ] 3b. V10: `Judgement` column in `tblCOA` (builder `COA_COLS` + contract test), keyword hits
      on Judgement accounts go to Review, Insurance = Standard + Judgement, add Life insurance
      (Exempt). _(V10)_
- [ ] 4. Eat old workpapers — `../historical-workpaper-import/tasks.md` 1–8, with the
      "Add as new account" choice. _(R1–R7, V4)_
- [ ] 5. Demo video shot 2a and README Quick start "Start with your old workpapers".

## Next (after the deadline)
- [ ] 6. V5 client folder. - [ ] 7. V6 one memory engine. - [ ] 8. V7 bank memo + period
      check. - [ ] 9. V8 speed. - [ ] 10. V9 add-in. - [ ] 11. `../send-and-file/`.
