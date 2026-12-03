# Tech Steering — EXCEL4GST

## Stack

- **Excel workbook (.xlsm)** — the product surface. Macros are VBA.
- **VBA** — the macro language. `Option Explicit` and error handling are
  mandatory in every module we touch.
- **CSV bank statements** — BNZ / ANZ / ASB formats; the workbook ingests
  them and codes each row.
- **Kiro** — the agentic IDE used to develop this project (spec-driven
  development; see `.kiro/specs/`).

## VBA rules (learned from the 2026-11-28 analysis)

1. Never reference a sheet by a name that does not exist. Module7/Module9
   referenced "GST" and "Autofill" sheets that are not in the workbook —
   that is a Run-time error 9 on first run. Fix the name or delete the
   module; do not leave a dangling reference.
2. No duplicated modules. Module4 and Module6 were verbatim duplicates;
   keep one, delete the other.
3. Never hard-code a data range. The bank CSV `SUMIF` used a range ending
   at row 1895 while the data ran to row 2178, and summary ranges were
   hard-coded to 3968 / 1968 / 2148. Compute ranges from the actual row
   count.
4. `Option Explicit` at the top of every module; add error handling so a
   failure reports which step failed instead of crashing Excel.
5. The recording helper must check disk space before writing and raise an
   alarm on interrupt (the 2026-11-28 recording stopped at 466 seconds
   because the D drive filled up).

## Repo rules (Kiroween + owner)

- `/.kiro` lives at the repo root and is **never** added to `.gitignore`.
  Kiroween disqualifies submissions that hide it.
- `.gitignore` must exclude credentials (`.env`, keys, tokens), real client
  data, and local build artefacts — but never `.kiro`.
- Large binaries do not belong in git history. The 6 MB original workbook
  is attached to the tracking issue, not committed here. A repaired copy
  ships as a GitHub Release asset.
- All submission materials are in English.

## What Kiro is used for here

- Spec-driven development: requirements → design → tasks live in
  `.kiro/specs/excel-ai-gst-workpaper/` before any code is written.
- Steering docs (this directory) keep the agent inside the owner's rules:
  public repo, Excel-only, no secrets, no Abacus code, original file
  untouched.
- Hooks automate the guardrails (see `.kiro/hooks/`): a pre-commit check
  that blocks secrets and Abacus paths, and a check that `/.kiro` is not
  ignored.
