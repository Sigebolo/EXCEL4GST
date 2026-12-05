# EXCEL4GST — Excel AI GST Software

Excel can handle your bank statement to GST workpaper.

EXCEL4GST takes a New Zealand bank statement (CSV) and turns it into a GST workpaper inside
Excel — rows coded, GST split out, and a summary that ties back to the bank. It is built for
NZ accountants and small businesses who do GST by hand in Excel.

**Kiroween 2026 entry — category: Resurrection.** The GST workpaper is dead technology: a
macro-driven Excel workbook whose VBA barely runs. We bring it back to life with today's AI —
an agent reads the statement, codes each row, and writes the workpaper, while Excel stays the
surface the accountant already trusts.

## The problem

A month of bank rows is about 20 minutes for a skilled hand. The real pain is the few rows
that need judgement, the receipts that never arrive — and a macro that breaks the moment a
sheet name is wrong. The workbook analysed on 2026-11-28 had exactly that: Module7/Module9
referenced sheets ("GST", "Autofill") that do not exist (Run-time error 9 on first run),
Module4 and Module6 were verbatim duplicates, a bank CSV `SUMIF` used the wrong syntax with a
range ending at row 1895 while the data ran to row 2178, and summary ranges were hard-coded
to 3968 / 1968 / 2148.

## What this repo contains

- `gst_workpaper/` — the software: a Python generator for the workbook shell, the VBA
  modules, a one-click PowerShell installer, and the user guide.
- `tests/` — contract tests that pin what the macros rely on.
- `docs/WINDOWS_RUN_SHEET.md` — the Excel acceptance test.
- `/.kiro/` — steering and specs. Kiroween requires it; it is never git-ignored.
- `LICENSE` — open source.

The original workbook (`GST_WORK_SHEET_20240331_MACRO_V12.xlsm`, 6 MB) is **not** committed
here. It is attached to the tracking issue (Sigebolo/SmartAbacus-AI-Accounting#1119) and is
never modified. The rebuild replaces it rather than patching it in place: the old modules
referenced sheets that no longer exist, so a repair would preserve the same fragility.

## How it works

```
bank CSV ──► Import ──► Coding ──► Workpaper ──► GST101 ──► Checks
                        ▲
             Rules (payee memory, keywords) then LLM (uncoded only)
```

1. Export the statement as CSV (BNZ / ANZ / ASB) and open the generated workbook.
2. **Import** normalises dates and amounts, refuses duplicate lines by fingerprint, then runs
   the rules and rebuilds the workpaper in the same click.
3. **Rules** code what they can prove: this workbook's payee memory, then codes learned from
   earlier workpapers, then whole-word chart keywords and a debit/credit guard. Low
   confidence becomes **Review**, never Coded.
4. **Learning** writes every reviewed, hand-typed or accepted LLM code to a small memory file
   beside the workbook, so the next period codes the same supplier without a model call.
5. **LLM** codes only the leftovers, in batches, with the top candidate accounts attached. A
   code that is not in the chart is discarded; the model never decides GST treatment.
6. **GST101** boxes are formulas over the coding table, and eleven checks must pass before
   filing — including opening balance plus movement equals the printed closing balance.

## Quick start

Requires Windows with Excel for the macros to run; the generator runs anywhere.

```powershell
git clone https://github.com/Sigebolo/EXCEL4GST.git
cd EXCEL4GST
python -m pip install -r requirements.txt
python -m gst_workpaper.kit --out dist --client "Acme Ltd" --start 2025-04-01 --end 2025-06-30
```

Unzip the kit and install the macros:

```powershell
powershell -ExecutionPolicy Bypass -File .\Install-GST-Workpaper.ps1 -EnableTrustAccess
```

Open the `.xlsm`, **Enable Content**, fill **Setup** (client, GST number, period, opening
balance, API key), then on **Home**: `1 Import bank file` → `3 LLM code` (asks before
spending) → `4 Build workpaper`. Read **Checks**.

### Start with your old workpapers

If the client has older GST workpapers, put them in one folder and, after filling **Setup**,
run **Home > 0. Eat old workpapers** before the first import. It finds horizontal or vertical
layouts, asks once for any heading the chart does not know, and saves the learned payees to
the memory file — so the new statement codes them with `Method = Learned`, no model call.

The full user guide is [`gst_workpaper/README.md`](gst_workpaper/README.md).

## How Kiro was used

Kiro (Kiro CLI) was used for the specs, steering and hooks, including the repo guard; the same
`.kiro/` files load in the Kiro IDE. Everything below is in `/.kiro`, which is never
git-ignored.

- **Spec-driven development** — each feature has `requirements.md` (EARS statements with IDs)
  → `design.md` (which module, which existing function is reused) → `tasks.md` (each task
  names the requirement IDs it closes):
  - `.kiro/specs/excel-ai-gst-workpaper/` — the failure analysis of the 2024 workbook, used as
    the repair specification;
  - `.kiro/specs/gst-workpaper-vba/` — the rebuild: workbook shell, rules, LLM bridge, learning;
  - `.kiro/specs/historical-workpaper-import/` — "Eat old workpapers": read years of
    hand-coded horizontal or vertical workpapers into memory in one click;
  - `.kiro/specs/send-and-file/` — email the workpaper for review, open myIR to file.
- **Steering** — `.kiro/steering/` keeps the agent inside the owner's rules on every turn:
  public repo, Excel-only, no credentials, no product code, the original file is never touched,
  and the GST101 box contract (tables, `Cfg_*` names, Box formulas) that the macros depend on.
- **Agent hooks** (`.kiro/hooks/`, v1 format):
  - `Stop` hooks run `scripts/kiro_guard.py` and the contract tests, so the agent cannot end a
    turn with a leaked token, a client CSV, product source paths or a red contract. The guard
    has `--selftest`, which plants one violation per rule and proves each one still fires; on
    its first run it caught product paths left in two docs, which were fixed.
  - `PostFileSave` on any VBA/Python file re-runs the contract tests; a second `PostFileSave`
    hook asks the agent to review the edited VBA module against the steering rules (no
    hard-coded sheet names or ranges, `Option Explicit`, key only in `Cfg_LLMKey`).
  - `PostFileSave` on a `requirements.md` makes the agent bring `design.md` and `tasks.md` back
    in line before any code changes (specs before code).
  - `PostFileCreate` scans every new file before it can be staged.
- **Why this matters for a VBA project** — the macros cannot run on the build host, so the
  contract the VBA addresses (sheet, table, column and name strings) is pinned by tests, and
  the hooks make those tests and the guard run without anyone remembering to.

## Repository layout

```
gst_workpaper/
  builder.py              workbook shell: sheets, tables, named cells, formulas
  kit.py                  packaging; compiles a real .xlsm when Excel is present
  vba/                    macros as reviewable text, one module per responsibility
  Install-GST-Workpaper.ps1
  README.md               user + developer guide
tests/test_contract.py    pins the contract the VBA depends on
docs/WINDOWS_RUN_SHEET.md end-to-end acceptance on Excel
.kiro/                    steering and specs for the build
```

## Design rules

- The VBA never hard-codes a sheet index, sheet name string, sum range or last row. It
  resolves tables (`tblTx`, `tblCoding`, `tblCOA`, …) and config cells (`Cfg_*`) by name.
  Those were the failure modes of the old file, and they are what the tests guard.
- The chart of accounts decides GST treatment; the model only proposes a code.
- The API key lives in `Setup` only, is sent over HTTPS only, and **Clear API key** removes
  it before the file leaves the machine. Downloads contain no key.

## Pre-existing code disclosure

The original workbook (`GST_WORK_SHEET_20240331_MACRO_V12.xlsm`, March 2024) is pre-existing
work by the owner. It is the input to this project, not code written during the Kiroween
submission period, and it is never modified. No code from it was copied: its failure list was
used as the specification, which is why the tests check for those exact failure modes. Nothing
from the commercial accounting platform is included.

## Rules for this repo (standing, from the owner)

- Public repo. Only Excel workpaper-related development goes here.
- Never upload a password or any credential.
- Never upload Abacus product code.
- The original workbook is never modified in place.

## Tests

```bash
python -m pytest -q
```

The VBA cannot run on Linux (the VBA project is a binary OLE part), so the tests pin the
workbook contract the macros rely on: sheets, tables, defined names, table-driven box
formulas, an empty key, the kit contents, `Option Explicit`, text stored as text (no formula
injection), every column and `Cfg_*` name the macros address by header text, and the
learning contract — the Memory table, its CSV header, and the rule that a learned code is
its own Method rather than a rule hit.

## Acceptance on Windows

[`docs/WINDOWS_RUN_SHEET.md`](docs/WINDOWS_RUN_SHEET.md) is the end-to-end test: real CSV,
expected counts, LLM positive and negative paths, box hand-checks, the eleven checks,
reopen-without-repair, and a 10k-row volume run. Demo video (under 3 minutes, public on
YouTube) to follow.

## Limitations

- Macro execution needs Windows + Excel. On other systems the download is a kit, not a
  compiled `.xlsm`.
- Bank import is CSV/TSV; export `.xlsx` statements to CSV first.
- One bank account per workbook.

## License

Apache License 2.0 — see [LICENSE](LICENSE).

## Trademark

The "Mengma AI Labs" name and the tianma logo are our trademarks — Apache-2.0
covers copyright, not trademark. Keep the attribution and logo in place, don't
present a fork as ours. See [NOTICE](NOTICE).

## Credits

Built by [Mengma AI Labs](https://www.mengmaailabs.com), Auckland. Released under the Apache-2.0 licence.
