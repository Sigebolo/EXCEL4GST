# Tasks: Harden the "Eat old workpapers" scan

Requirements: `requirements.md`. Design: `design.md`. Each task ends green on
`python -m pytest -q` and `python scripts/kiro_guard.py`. No client file is committed.

- [x] 1. Reference model: account-column rules, forced-layout header, date keys,
      nothing-to-learn collapse, `drop_copies`, `layout_overrides`, `learn_uses`. _(R8–R10)_
- [x] 2. Shape-replica fixtures and tests: bank paste, statement paste, title-row sheet,
      vertical and horizontal copies, month tab, `Payee coding`, split-heavy sheet,
      undated full/partial copies, overrides, `Uses` with and without copies. _(Acceptance)_
- [x] 3. VBA: `IsAccountHeading` in `NumericColumnsBelow` and `ReadHorizontal`, bank-side
      words in `IsBookkeepingHeading`, `FirstPayeeRow`, override read first in
      `ScanSheet`, `ACCOUNTANT_SKIP` Row-0 line, `CollapseIfNothingToLearn`. _(R8, R10.1–R10.2)_
- [x] 4. VBA: date key in the buffered rows, `DropCopies` per file in `ScanFile`,
      `FlushHistoryRows` writes nine columns only, Row-0 rules in `LayoutOverrides`,
      `LeftOutText` in the Finish summary. _(R9, R10.3–R10.4)_
- [x] 5. Excel parity run on the fixtures (local, temp folder): History rows equal the
      reference model, overrides, sticky Skip, `Uses` of a copied sheet. _(Acceptance)_
- [x] 6. Trial run on local copies of the three trial files in Excel (temp copies, deleted
      afterwards; originals byte-identical): VBA and reference agree on every sheet verdict and
      candidate row. Known gap: the blank-payee count differs by one on two sheets because
      openpyxl's `max_row` and VBA's `LastValueRow` disagree on trailing formatted rows
      (pre-existing, not part of R8–R10). _(Acceptance)_
- [x] 7. User guide: three lines in `gst_workpaper/README.md` — what is left out
      automatically, that copies are learned once, how to override on the History sheet.
