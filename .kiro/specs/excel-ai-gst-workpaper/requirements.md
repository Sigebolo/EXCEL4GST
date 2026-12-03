# Requirements — Excel AI GST Workpaper

## Background

The owner sent a GST workpaper (`GST_WORK_SHEET_20240331_MACRO_V12.xlsm`)
and a timing log on 2026-11-28 for analysis. The analysis found the formula
layer usable and the VBA basically unusable. This spec is the repair plan.
Tracking issue: Sigebolo/SmartAbacus-AI-Accounting#1119.

## User stories

1. As an NZ accountant, I open the workbook and run the macro without a
   Run-time error, so I can build a GST workpaper from a bank statement.
2. As the owner, I keep the original workbook untouched; the repaired copy
   is a separate file, so no working file is ever risked.
3. As an accountant, the summary ties to the actual data: no hard-coded
   row counts, so a 2,178-row statement is fully included.
4. As the owner, I can time a full run end-to-end as evidence the repair
   works (baseline: 69.6 minutes of manual work).

## Functional requirements

### FR1 — No dangling sheet references

- Module7 and Module9 must not reference sheets that do not exist
  ("GST", "Autofill"). Either point them at the real sheets or delete
  them (Auto-Summary already summarises by formula).

### FR2 — No duplicated modules

- Module4 and Module6 are verbatim duplicates. Keep one, delete the other.

### FR3 — Correct SUMIF range

- The bank CSV `SUMIF` must use the correct syntax (the `"<> ISBLANK"`
  form is wrong) and its range must cover the actual data (observed: range
  ended at row 1895, data ran to row 2178).

### FR4 — Dynamic summary ranges

- The hard-coded summary ranges (3968 / 1968 / 2148) must be computed
  from the actual row count.

### FR5 — Defensive VBA

- Every module carries `Option Explicit` and error handling that reports
  which step failed.

### FR6 — Recording helper robustness

- The recording program checks disk space before writing and raises an
  interrupt alarm (the 2026-11-28 recording stopped at 466 seconds because
  the D drive filled up).

## Non-functional requirements

### NFR1 — Original file untouched

- The repair is saved as a separate copy. The original file is never
  modified.

### NFR2 — Public-repo safety

- No passwords, API keys, tokens, or real client data anywhere in the repo.
- No Abacus product code anywhere in the repo.

### NFR3 — Kiroween compliance

- `/.kiro` at the repo root, never in `.gitignore`.
- Public repo with a detectable open-source license.
- All submission materials in English.

## Acceptance criteria

- [ ] Workbook opens and every user-facing macro runs to completion with
      no Run-time error.
- [ ] No duplicated modules remain.
- [ ] A 2,178-row statement is fully included in the summary (no rows cut
      off by a short range).
- [ ] A full timed re-run is recorded as evidence.
- [ ] Repaired copy ships as a GitHub Release asset; original file untouched.
