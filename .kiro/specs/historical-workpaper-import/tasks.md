# Tasks: Eat old workpapers

Requirements: `requirements.md`. Design: `design.md`. Order matters; each task ends green on
`python -m pytest -q` and `python scripts/kiro_guard.py`.

- [x] 1. Workbook shell — `builder.py`: History sheet, `tblHistory`, `tblHeaderMap`,
      `Cfg_HeaderMapPath`, Home button `0. Eat old workpapers`, Guide note. Contract tests
      for each. _(R1.1, R2.6, R4.2, R7.2)_ (67ae520)
- [x] 2. Learn refactor — extract `RememberCore`; keep `RememberOne` behaviour identical; add
      `RememberHistory`; make `WriteAllText`/`CsvLine`/`ParseCsvLine` public. Test that
      `RememberOne` and `RememberHistory` both exist and History passes `forgetConflicts`
      False. _(R5.1, R5.3, R5.4, R5.6)_ (8ccb890)
- [x] 3. Prefix lookup in `LearnedCode` (second pass, longest whole-word prefix, ≥2 words or
      ≥6 letters, exact wins). _(R6.2)_ (85244a0)
- [x] 4. `modGSTW_History.bas` scan: picker, read-only open/close, header row, layout
      detection, vertical and horizontal readers, skip reasons, split rows. _(R1.2–R1.4,
      R2, R3)_ (a8af018)
- [x] 5. Heading resolution + header map load/save + mapping list. _(R4)_ (d20c2d2)
- [x] 6. Finish: idempotent per file, memory write, save memory + header map, Audit per file,
      summary message. _(R5, R7)_ (6e852f2/53de012)
- [x] 7. Synthetic fixtures (`tests/fixtures_history.py`) and contract tests from the design. (5db25af)
- [ ] 8. Windows run sheet section + run it in Excel on both fixtures and on a copy of the
      #1119 workpaper; paste the summary message and a screenshot of History into the
      issue. _(Acceptance)_
- [x] 9. README: "Start with your old workpapers" in Quick start; demo video shot 2a. (README)
