# Tasks: File identity for "Eat old workpapers"

Requirements: `requirements.md`. Design: `design.md`. Each task ends green on
`python -m pytest -q` and `python scripts/kiro_guard.py`. No client file is
committed. Phase 2 starts only after round 2 of PR #10 is committed (round 2
adds `ITEM_DATE` at buffer index 9; the hash becomes buffer index 10 or
whatever is next).

- [x] 1. Reference model: `file_identity` (`zlib.crc32` + length, token format)
      and `import_verdict` (identity / changed / same-name / name-only / none,
      in the precedence order identity > changed > name-only > same-name,
      case-insensitive paths) in `tests/history_reference.py`, with contract
      tests for known CRC-32
      test vectors, token format, verdict classification and the
      260-character-path Detail keeping its token. _(R11.1, R11.3–R11.6)_
- [x] 2. Reference scan wiring: `scan_workbook` computes and carries the
      token and full path; fixture tests for the I2 shape (two folders, same
      name, different content — both learned, `Uses` grows), the same-path
      re-saved case (changed since import: not re-learned, visible line), the
      copy-under-a-new-name case (already imported by identity) and the legacy
      name-only case with its summary line. _(R11.2–R11.6, R11.10; Acceptance)_
- [x] 3. Builder: `HISTORY_COLS` gains `File Hash`; table range `A8:J9`; the
      mapping list `map_start` moves 11 → 12 in `builder.py` and twice in
      `tests/test_contract.py`; hidden helper columns Z/AA unchanged; builder
      tests updated. _(R11.2)_
- [x] 4. VBA: `FileIdentity` (table-driven CRC-32 on a `Long`, chunked `Get`
      into a Byte array, before `Workbooks.Open`), token in the buffered rows
      (`ITEM_HASH`, index 10+), `FlushHistoryRows` writes the table columns by
      name or by count, `HistoryAlreadyImported` → `ImportVerdict` parsing
      token-and-path Audit rows, `AuditHistory` writes the new Detail format,
      `FinishText` adds the changed / same-name / name-only lines, graceful
      fallback when the column or the bytes are missing. _(R11.1–R11.10)_
- [x] 5. Excel parity (opt-in, `GSTW_EXCEL_PARITY=1`): extend
      `tests/test_excel_parity.py` with the two-folder same-name case —
      History rows equal the reference model, Finish verdicts agree, a second
      Finish does not double `Uses`; the VBA and Python tokens are equal for
      the same fixture file; `FileIdentity` is timed on a ~5 MB synthetic
      file and the time is reported (target under 2 s). _(R11.11; Acceptance)_
