# Redesign review: history scan hardening (R8–R10)

Date: 2026-12-05. Scope: the uncommitted R8–R10 implementation on `hoppi/t4-finish`
(`modGSTW_History.bas`, `tests/history_reference.py`, `tests/test_history.py`,
`tests/fixtures_history.py`) and the spec in this folder.
Trial files are called Trial A (V8 macro workpaper with `Raw`, `Coding&Sorting`,
`Coding&Sorting (2)`, `paste-Sorted`), Trial B (V8 with an account-numbered paste tab)
and Trial C (non-V8 lineage). Real names stay out of the repo.

## Verdict

The as-built code removes junk rows from the History sheet but does not fix the problem
the trial exposed: a copied sheet still doubles `Uses`. It also adds three failure modes:
name rules that drop real coding tabs, an override that cannot undo a triage, and fold
state that lives only in VBA memory between Scan and Finish.

Recommendation: stop at task 5, do not run task 6 against this build, revise R8–R10 as
below, then re-implement. The redesign needs less code than the current build (no
keyword list, no fold dictionary, no rollback, no replay loop).

## Findings (verified by reading the code; F1–F4 also reproduced in Excel by the earlier agent)

| # | Sev | Finding | Where |
|---|---|---|---|
| F1 | P0 | **Copies still double `Uses`.** R9.2 replays every folded duplicate through `RememberHistory`, so `paste-Sorted` adds the same evidence as before; only the History row count shrinks. A file with a copy tab outweighs a file without one when R5.4 picks the default code in a conflict. | `LearnHistory` replay loop; spec R9.2 |
| F2 | P0 | **Name triage drops real coding tabs.** `PAYE` is matched anywhere, so `Payee coding` / `Payees` are skipped. Digits-only names are skipped, so month tabs `2021`, `202103` are skipped. `SUMMARY`, `INVOICE` match anywhere too. Typos (`Creditotrs`) and non-English names slip through. On the trial corpus every name-triaged sheet is also caught by content rules (see R8′), so the name list adds false positives and no unique catches. | `TriageByName`, `TriageWordHit` |
| F3 | P0 | **Override cannot undo a triage (R8.4 not delivered).** Two independent blockers: `LayoutOverrides` ignores every row with `Status = Skipped`, which is the only row a triaged sheet has; and `ScanSheet` runs `TriageByName` before `OverrideFor`. A third: after a forced `Horizontal`, the tripwire still fires because it does not check whether the layout was forced. | `LayoutOverrides`, `ScanSheet` |
| F4 | P1 | **Tripwire rollback leaks.** `DropSheetRows` only removes fold keys first seen on the tripped sheet. Duplicates that the tripped sheet folded into an *earlier* sheet's key stay in `dupCounts` and `foldedByFile`, so a discarded sheet still adds `Uses`. Folded rows also exit `WriteHistoryRow` before `sheetDataRows` counts them, so the trip ratio is computed on a different population than in the reference model. | `WriteHistoryRow`, `DropSheetRows` |
| F5 | P1 | **Fold state is volatile.** `dupCounts`, `foldedByFile`, `triagedList` are module variables set in `RunScan`. Finish is a separate button. Scan today, save, reopen, map headings, Finish tomorrow: `FoldedFor` returns 0, `Uses` differ from a same-session Finish, and the triage/fold summary lines vanish. Any VBA reset (unhandled error, code edit) does the same. R9.4 "reproducible" fails. | module state; `FinishHistory` |
| F6 | P1 | **Reference model and VBA disagree, and tests only check the reference.** Fold key: `norm_heading(payee)` in Python vs `MemoSignature(payee)` (3-word cap) in VBA; on Trial A that is 167 vs 90 kept rows. Tripwire: before folding in Python, after folding in VBA. Python has no `Uses`, so F1 is invisible to the suite. Python has no override path, so F3 is invisible too. Contract tests are grep-level. | `history_reference.py` |
| F7 | P1 | **The tripwire treats a symptom and can wipe a real sheet.** In both trial pastes the "split" rows come from an unheaded or bank-side numeric column next to `PAID`, i.e. a detection fault. A genuine horizontal workpaper with many mixed allocations would lose all of its good candidates. | `ScanSheet` tripwire |
| F8 | P2 | **Within-sheet folding breaks the per-row audit trail (R7.2)** without changing `Uses`, and makes the summary report replays as "already known" rules on an empty memory. Nobody asked for within-sheet folding. | R9.1 |
| F9 | P2 | **Acceptance table is wrong for the as-built rules.** Trial A cannot have 285 candidate rows if R9.1 folds within a sheet; `paste-Sorted` cannot fold 285 when one row is a skip; the Trial B paste tab is caught by the name rule, not the tripwire; Trial C does not "Skip everywhere" (a GST-from-IRD tab yields Split rows). Numbers were typed by hand. | `requirements.md` Acceptance |
| F10 | P2 | **Client data in a committed spec.** `requirements.md` names three clients and a bank account fragment. The repo rule is that client data never enters the repo. | `requirements.md` |

## Redesign principles

1. **Judge a sheet by its content, never by its tab name.** Names vary by accountant,
   language and typo; content shapes repeat.
2. **A repeat within a sheet is evidence; a copy on another sheet is not.** Twelve monthly
   `SPARK` rows on one coding tab are twelve uses. The same twelve rows pasted to
   `paste-Sorted` are zero extra uses.
3. **The History table is the only state between Scan and Finish.** Whatever Finish learns
   or reports must be readable from History rows, so save/close/reopen changes nothing.
4. **The accountant's override beats every automatic verdict except "this row is a copy".**
5. **One code path, mirrored by one reference model, checked by a real-Excel parity test.**

## Proposed R8′–R10′ (replaces R8–R10)

### R8′ Detection: read workpaper tables, not bank pastes

- R8′.1 Bank-side headings (`PAID`, `RECEIVED`, `DEBIT`, `CREDIT`, `WITHDRAWAL(S)`,
  `DEPOSIT(S)`, `MONEY IN`, `MONEY OUT`, `BALANCE`) join the existing bookkeeping-heading
  list. They are never account columns.
- R8′.2 A column with a blank heading is never an account column.
- R8′.3 `Horizontal` requires at least two *named*, non-bookkeeping columns with numbers
  below the header row. This also removes the VBA/Python date divergence (VBA sees dates as
  numbers, openpyxl does not), because `Date` is bookkeeping.
- R8′.4 A sheet that yields zero `Ready`/`Needs mapping` rows writes one Row-0 `Skipped` row
  with counts (`no learnable rows: 38 split, 2 total`) instead of listing every Split row.
  Sheets with at least one candidate list their Split rows as today (R3.6). This replaces
  the 50 %/20-row tripwire; nothing with a candidate is ever discarded.
- No name rules. The earlier agent's simulation of R8′.1–R8′.4 on the three trial files
  rejected `Raw`, the account-numbered paste, `Coding&Sorting (2)` (via R9′), the
  GST-from-IRD tab and the PAYE tab, and reproduced Trial A `Coding&Sorting` at
  80 Ready / 204 Needs mapping and Trial B at 16 / 37. Task 1 re-runs this as a test.

### R9′ Copies: same transaction on another sheet counts once

- R9′.1 After all sheets of one file are read (rows are already buffered), each candidate
  row gets an identity: `norm(payee) | norm(heading-or-code) | date` plus an occurrence
  number within its sheet, the same scheme `Fingerprint` already uses for bank-import
  duplicates. The date comes from a recognised `Date` column; when either sheet has none,
  the identity is payee + heading + occurrence (multiset containment).
- R9′.2 Sheets are ranked by candidate count, then tab order. A row whose identity already
  exists on a higher-ranked sheet is a copy: it is not written and adds no `Uses`.
  Layout is not part of the identity, so a horizontal re-cut of a vertical sheet is caught.
- R9′.3 A sheet whose candidates are all copies writes one Row-0 `Skipped` row:
  `copy of Coding&Sorting (284 rows)`. A partial copy writes its non-copy rows plus one
  Row-0 note `N rows already on <sheet>`.
- R9′.4 No folding within a sheet. Every non-copy row keeps its own History row (R7.2),
  and `Uses` is simply the count of learned History rows (R5.3 unchanged).
- R9′.5 Copy detection is per file. Across files R5.3/R5.5 apply as today.

### R10′ Overrides and reporting

- R10′.1 A Row-0 `Skipped` row whose Layout the accountant changed from `Skip` to
  `Vertical`/`Horizontal` is an override. `LayoutOverrides` reads it; `ScanSheet` applies
  overrides before R8′.4. A forced layout bypasses R8′.4 but not R9′ (a copy stays a copy).
  A sheet with no header row in the first 30 rows cannot be forced; its reason says so.
- R10′.2 The Finish summary and per-file Audit rows are built from Row-0 History rows only
  (skip reasons, copy counts). No module-level state is read at Finish.
- R10′.3 The mapping list contains only headings from written candidate rows (follows from
  R8′ and R9′; no extra filter needed).

## What gets deleted from the current build

`TriageByName`, `TriageWordHit`, `IsCopyTab`, `TriageReason`, `FoldKey`, `FoldedFor`,
`DropSheetRows`, the replay loop in `LearnHistory`, and the module variables `seenKeys`,
`dupCounts`, `foldedByFile`, `triagedList`, `sheetKeys`, `sheetDataRows`, `sheetSplitRows`.
Added: bank-side words in the bookkeeping list, the named-column rule in
`NumericColumnsBelow`, a per-file copy pass over `pendingRows`, a Date column lookup in the
two readers, the Row-0 override rule in `LayoutOverrides`, and Finish text read from History.

## Tests that would have caught F1–F6

1. **Reference model owns `Uses`.** Add `learn(history_rows)` to `history_reference.py`
   returning `{(payee, code): uses}`; assert the Trial-A-shaped fixture gives the same
   `Uses` with and without its `paste-Sorted` copy.
2. **Shape-replica fixtures (synthetic, committed):** V8 bank paste with title block and
   `PAID`; account-numbered paste with an unheaded numeric column; horizontal re-cut copy;
   vertical exact copy; month tabs `202103`/`202104` with different dates and the same
   payees (must not be copies); `Payee coding` tab; a real horizontal sheet with 60 % split
   rows (must keep its candidates); title-row sheet (`Name:` + client name).
3. **Excel parity test (opt-in, skipped without Excel):** build the xlsm into a temp folder,
   swap `MsgBox` for a logger in the temp copy of the modules, `Application.Run "RunScan"`
   on the fixtures, read `tblHistory`/`tblMemory`, compare with the reference model. The
   earlier agent showed `Application.Run` reaches the compiled module on this machine.
   Include: scan, set a Row-0 Layout, scan again (F3); scan, save, close, reopen, Finish (F5).
4. **Local corpus harness (script in repo, output never committed):** runs the reference
   model over a folder the user points at and prints per-sheet verdict counts only.
   Acceptance numbers come from its output, not from hand typing (F9).

## Adjacent issues (separate spec, not R8–R10)

- File identity is the file name only. Two different clients' `GST WORK SHEET.xlsm` in
  different folders: the second is skipped as "already imported" on a later run.
- Ledger exports (e.g. account-transaction reports with a `Transaction` text column and
  `Account Name`) are rich coded history but have no recognised payee heading, so they are
  skipped. Worth its own spec.
- Digits-only sheet names are coerced to numbers when written to the History `Sheet`
  column; write label columns as text.
- `LayoutOverrides` treats every read sheet's detected layout as an override on the next
  scan, so improved detection does not apply to sheets already on History until it is
  cleared. Document or limit to accountant-changed rows.

## Open decisions for the owner

1. Drop name rules entirely (recommended), or keep them only as wording in skip reasons?
2. When neither sheet has a Date column, accept multiset containment as copy evidence
   (recommended), or only flag the sheet and let the accountant decide?
3. Strip client names and the account fragment from `requirements.md` before commit?
