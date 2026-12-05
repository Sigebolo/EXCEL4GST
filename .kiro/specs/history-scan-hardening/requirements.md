# Requirements: Harden the "Eat old workpapers" scan

Status: approved by the owner 2026-12-05 (redesign; supersedes the first draft, see
`redesign-review.md`). Owner: Sigebolo.
Parent spec: `../historical-workpaper-import/requirements.md` (R1–R7, built and shipped).
This spec adds R8–R10 and amends R2.6 (overrides). R1–R7 are otherwise unchanged.

## Why

A real-client trial (Dec 2026, three workpapers read on a local machine, never committed)
showed the scan finds the coding table in V8 macro workpapers, but also ate what it should
not have:

| Trial sheet shape | What the scan did | What it should do |
|---|---|---|
| bank paste (`Date`, `Particulars`, `PAID`, `GST`, a client-name label) | Horizontal, hundreds of rows under heading `PAID` | no workpaper table |
| horizontal re-cut of the coding table, `(2)` tab | Horizontal, every row a Split row | copy of the coding table |
| sorted paste of the coding table | the same rows again, `Uses` doubled | copy of the coding table |
| account-numbered statement paste with an unheaded number column | Horizontal, every row a Split row | no workpaper table |

**Design goal: robust.** The scan ingests coding decisions and nothing else, judged by the
content of a sheet, never by its tab name. A sheet that teaches nothing costs one History
row. A transaction copied to another tab is learned once. Everything Finish needs is on
the History sheet, so save, close and reopen between Scan and Finish change nothing.
Every automatic decision stays overridable, except "this row is a copy".

## Glossary (adds to the parent spec)

- **Account column**: a column of a horizontal sheet that can hold a coded amount: it has a
  non-blank heading that is not a bookkeeping heading.
- **Candidate row**: a History row with Status `Ready`, `Needs mapping` or `Ignored`.
- **Copy**: a candidate row whose identity (R9.1) already appears on a higher-ranked sheet
  of the same file.
- **Row-0 line**: the single History row (Row = 0) that stands for a whole sheet the scan
  left out, with the reason.

## Requirements (EARS)

### R8 Detection: read workpaper tables, not bank pastes

- R8.1 Bank-side headings `PAID`, `RECEIVED`, `DEBIT(S)`, `CREDIT(S)`, `WITHDRAWAL(S)`,
  `DEPOSIT(S)`, `MONEY IN`, `MONEY OUT` SHALL be bookkeeping headings (with `DATE`, `GST`,
  `BALANCE`, … from R2.5). They are never account columns.
- R8.2 A column with a blank heading SHALL NOT be an account column.
- R8.3 A header row SHALL be read as Horizontal only WHEN at least two account columns hold
  a number in the 25 rows below it.
- R8.4 WHEN a sheet yields no candidate row and more than one History row, THEN its rows
  SHALL be replaced by one Row-0 line `no learnable rows: N split, M skipped`
  (Layout `Skip`). A sheet with at least one candidate keeps every row, Split rows
  included (R3.6). A forced layout (R10.1) is never collapsed.
- R8.5 The tab name SHALL NOT decide anything.

### R9 Copies: the same transaction on another tab counts once

- R9.1 A candidate row's identity is its normalised payee plus its code (or its normalised
  heading while it has no code), plus its date WHEN both compared sheets have a `Date`
  column. Layout is not part of the identity, so a horizontal re-cut of a vertical table
  is recognised.
- R9.2 Within one file, sheets SHALL rank by candidate count, then tab order. A row that is
  the n-th occurrence of its identity on its sheet SHALL be a copy WHEN a higher-ranked
  sheet holds at least n rows of that identity.
- R9.3 A copy SHALL NOT be written to History and SHALL NOT add `Uses`.
- R9.4 WHEN every candidate of a sheet is a copy, THEN the sheet SHALL be one Row-0 line
  `copy of <sheet> (N rows)`. WHEN only some are, its other rows stay and one Row-0 line
  `N row(s) already on <sheet>` is added.
- R9.5 Repeats within one sheet SHALL NOT be folded: each is a History row and a use
  (R5.3, R7.2 unchanged).
- R9.6 Copy detection is per file. Across files R5.3 and R5.5 apply as today.

### R10 Overrides and reporting

- R10.1 (amends R2.6) The accountant's Layout on a Row-0 line, changed from `Skip` to
  `Vertical` or `Horizontal`, SHALL be an override on the next scan. WHEN detection found
  no header row, a forced layout reads from the first row with a payee heading; WHEN there
  is none, the Row-0 line says the Layout cannot be forced. A forced layout does not
  bypass R9.
- R10.2 An accountant's `Skip` SHALL be written as a Row-0 line `skipped by the accountant`
  and SHALL stay in force on later scans until the accountant changes that Layout.
- R10.3 The Finish summary SHALL add `Left out: C copy sheet(s), E sheet(s) with nothing to
  learn, T sheet(s) with no workpaper table.`, computed from History rows only. The
  per-file Audit row keeps listing skip reasons (R5.7).
- R10.4 No scan-time state other than the History table SHALL be read by Finish.

## Acceptance

Synthetic shape replicas (`tests/fixtures_history.py`, committed) carry the contract:

| Fixture sheet | Result |
|---|---|
| `Raw` bank paste, `1234-5678` statement paste, `GST From IRD` title-row sheet | one Row-0 `no workpaper table found` each; no `PAID` heading anywhere |
| `Coding&Sorting` | Vertical, 6 candidates, `SPARK` three times |
| `paste-Sorted` | `copy of Coding&Sorting (6 rows)` |
| `Coding&Sorting (2)` horizontal re-cut | `copy of Coding&Sorting (4 rows)` |
| `202104` month tab, `Payee coding` tab | read normally |
| split-heavy horizontal sheet | candidates kept, Split rows listed |
| undated copy / partial copy | `copy of Coding (2 rows)` / `2 row(s) already on Coding` |
| Row-0 override on `Raw` | read as Horizontal; on `paste-Sorted` still a copy |

Excel parity: the real macros on the same fixtures produce the same History rows as the
reference model, and a copied sheet adds no `Uses`.

On the three trial files (local copies, counts only, never committed) the reference model
gives: Trial A coding table Vertical 80 Ready / 204 Needs mapping, both copy tabs
recognised, bank paste skipped; Trial B 16 Ready / 37 Needs mapping, paste tab skipped,
copy recognised; Trial C no candidates, no crash.

Source files byte-identical afterwards (R1.3). `python -m pytest -q` green.

## Out of scope

- Fuzzy payee matching: identities are exact on the normalised text.
- Ledger exports without a recognised payee heading (e.g. account-transaction reports):
  a separate spec.
- File identity beyond the file name (same name in two client folders): a separate spec.
