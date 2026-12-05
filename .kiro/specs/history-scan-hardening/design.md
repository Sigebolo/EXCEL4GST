# Design: Harden the "Eat old workpapers" scan

Requirements: `requirements.md` (R8–R10). Review that led here: `redesign-review.md`.
Parent design: `../historical-workpaper-import/design.md`.

## Shape

Everything lives in `modGSTW_History.bas`, mirrored by `tests/history_reference.py`.
No workbook-shell change and no new table column.

```text
ScanFile (per file)
  fileStart = PendingCount + 1
  for each sheet → ScanSheet
        forced = OverrideFor(...)                          (R10.1, read first)
        DetectLayout  (account columns only, R8.1–R8.3)
        headerRow = 0 and forced V/H → FirstPayeeRow       (R10.1)
        forced Skip → Row-0 ACCOUNTANT_SKIP                (R10.2)
        ReadVertical / ReadHorizontal (rows carry a date key)
        not forced → CollapseIfNothingToLearn              (R8.4)
  DropCopies fileStart                                     (R9)
```

## Decisions

- **Content, not names.** Every junk sheet in the trial is rejected by R8.1–R8.3 or by
  R9. A name list added false positives (`Payee coding`, month tabs `202103`) and missed
  typos, so there is none.
- **Copies, not folds.** Folding repeats inside a sheet changed only the History row count;
  replaying them as `Uses` kept the doubling the trial complained about. A copy is a
  transaction repeated on another tab; it is dropped. Repeats inside a sheet are evidence
  and stay as rows.
- **Identity with occurrence numbers**, the same scheme `Fingerprint` uses for bank-import
  duplicates: the n-th `SPARK|450` on a tab is a copy only when the higher-ranked tab has
  n of them. Dates join the identity when both tabs have a `Date` column, so a month tab
  with the same payees is not a copy.
- **Ranking by candidate count** makes the fuller tab the original whatever the tab order.
- **History is the only state.** The date key rides in the buffered row array (index 9,
  `ITEM_DATE`) and `FlushHistoryRows` writes only the nine table columns. Finish counts
  left-out sheets from the Row-0 reasons (`LeftOutText`), so save / close / reopen between
  Scan and Finish gives the same result.
- **Overrides on Row-0 lines.** Scan-written Row-0 lines always say `Skip`, so a Row-0
  `Vertical`/`Horizontal` can only be the accountant's. The accountant's own Skip is a Row-0
  line with reason `ACCOUNTANT_SKIP`, read back as `Skip` until its Layout is changed.

## Helpers (VBA ⇄ Python)

| VBA | Python |
|---|---|
| `IsAccountHeading` | `is_account_heading` |
| `FirstPayeeRow` | `first_payee_row` |
| `DateKey`, `RowDateKey` | `date_key`, `_dates` |
| `CollapseIfNothingToLearn` | `_collapse_if_nothing_to_learn` |
| `CopyBase`, `DropCopies` | `_copy_base`, `drop_copies` |
| `LayoutOverrides` | `layout_overrides` |
| `LeftOutText` | (summary text; contract-tested) |

## Testing

- Reference-model tests on shape replicas (`tests/test_history.py`), including `Uses`
  (`learn_uses`) with and without the copy tabs.
- Vocabulary parity: the VBA bookkeeping list equals the reference list.
- Excel parity (local, needs Excel): build the xlsm in a temp folder, swap `MsgBox` for a
  logger in the temp copy of the modules, run `RunScan` on the fixtures, compare
  `tblHistory` with the reference model row for row; then Row-0 overrides, a third scan
  (accountant Skip sticks), and a Finish that checks `Uses` for a copied sheet.
