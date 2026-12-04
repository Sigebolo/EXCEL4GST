# Devpost submission: paste-ready text (EXCEL4GST, Kiroween 2026)

Fill the form in this order. Fields marked **[owner]** need the owner's own account or details.

- **Project name:** EXCEL4GST
- **Tagline:** Your old GST workpapers teach the new one.
- **Category:** Resurrection
- **Bonus prizes:** Best Startup Project **[owner: only if you can give a founder LinkedIn and company website]**. Social Blitz and Bonus Blog only if those posts go up before the deadline.
- **Video URL:** **[owner]** the YouTube link (Public)
- **Repository URL:** https://github.com/Sigebolo/EXCEL4GST
- **Try it out / app URL:** https://github.com/Sigebolo/EXCEL4GST (Quick start in the README; Windows + Excel 2016 or later)
- **Testing instructions (private field for judges):** "Windows with Excel 2016+. `git clone`, `pip install -r requirements.txt`, `python -m gst_workpaper.kit --out dist --client "Demo Client Ltd" --start 2025-04-01 --end 2025-06-30`, then run `Install-GST-Workpaper.ps1 -EnableTrustAccess` from the kit zip, open the .xlsm and Enable Content. `python scripts/make_demo_data.py` writes a synthetic bank CSV to `dist/demo/`. Home → 1 Import bank file → pick `dist/demo/sample-bank-2025q2.csv` → 4 Build workpaper → read Checks. No API key is needed unless you try step 3 (LLM)."

## About the project (paste into the story field)

### Inspiration
Every GST return in New Zealand starts the same way: a bank statement and an empty column. Accountants code it by hand. The best of them learned to sort by memo so one supplier lands in one block, and the Excel experts built macro workpapers on top of that. Ours, from 2024, has a summary, a detail sheet, formulas and reconciliation. It also had macros that crash on a missing sheet name, and a total typed by hand that stops at row 1,895 on a statement that runs to row 2,178. The craft was alive; the technology under it was dead. We wanted to bring it back without asking accountants to leave Excel.

### What it does
- **Imports** a NZ bank CSV (BNZ, ANZ, ASB and generic layouts). It normalises dates and amounts and refuses duplicate lines by fingerprint.
- **Codes what it can prove** with rules: payee memory first, then chart keywords, with a debit/credit sign guard. Every row carries its Method, Confidence and Reason. Anything it cannot prove is left for the accountant and is never guessed.
- **AI only for the leftovers:** an optional LLM step sends just the uncoded rows, in batches, with the chart's candidate accounts. A code that is not in the chart is thrown away, and the model never decides GST treatment.
- **Remembers every decision:** reviewed and hand-typed codes go to a small memory file beside the workbook, so next period the same supplier codes itself with no model call.
- **Builds the workpaper:** GST101 boxes are formulas over the coding table, not typed totals. Eleven checks must pass before filing, including opening balance plus movement equals the bank's closing balance.

### How we built it with Kiro
We built it with **Kiro and other agents**. Kiro (CLI) owns the specs, steering, hooks, repo guard, design review and the real-Excel verification. Everything is in `/.kiro`:
- **Spec-driven development:** each feature is `requirements.md` (EARS statements with IDs), then `design.md` (which module, and which existing function is reused), then `tasks.md` (each task names the requirement IDs it closes). Specs cover the failure analysis of the 2024 workbook, the rebuild, "Eat old workpapers" (reading years of hand-coded workpapers into memory), and an open Pattern Pack format to move a client's coding knowledge between tools.
- **Steering** keeps every turn inside the owner's rules: public repo, Excel only, no credentials, no product code, the original workbook never touched. It also pins the contract the macros depend on: table names, `Cfg_*` cells, Box formulas.
- **Hooks (v1):** `Stop` hooks run the repo guard and the contract tests. `PostFileSave` re-runs the tests and asks the agent to review every edited VBA module against the steering rules. A spec-sync hook brings design and tasks back in line when requirements change. `PostFileCreate` scans every new file.
- **A guard that proves it can still fire:** `scripts/kiro_guard.py --selftest` plants one violation per rule and checks that each one is caught. On its first run it caught private product paths left in two public docs.
- **Validated view = shipped view:** VBA cannot run on the build host, so the contract tests read the workbook's XML. They were green. When Kiro opened the generated workbook in real Excel, Excel refused to open it at all. A help sentence had been written into a number-format slot, and the stored formulas used the `[@Col]` display shorthand. Both were fixed (commit `db157d5`), with tests that would catch them next time.

### Challenges we ran into
- Macros can't be executed or unit-tested on a Linux build host. We pin the workbook contract in tests and verify in real Excel on Windows.
- Every bank and every accountant lays out a statement differently. Import detects headers and columns and never guesses a missing one.
- Keeping the model honest: it only sees leftovers, only chart codes count, and GST treatment always comes from the chart.

### Accomplishments that we're proud of
- An accountant can audit every line: each code says where it came from.
- GST101 is traceable to the coding table cell by cell.
- The repo guards itself: no key, client file or private path can be committed without a hook catching it.

### What we learned
"The tests are green" is not "the file opens". The workbook a user gets has to be opened in the program the user runs.

### What's next
- **Eat old workpapers:** one button reads a folder of years of hand-coded workpapers, horizontal or vertical, and turns them into the client's chart and memory. The first new statement then codes itself.
- **Pattern Pack:** an open JSON format so that coding knowledge moves between workbooks and accounting platforms as evidence, not tool-specific keys.
- Email the workpaper for review with the API key verifiably removed, and open myIR to file.

### Built with
Kiro, Microsoft Excel, VBA, Python, openpyxl, PowerShell, pytest

## Pre-existing work disclosure (paste into the disclosure field)
The input workbook `GST_WORK_SHEET_20240331_MACRO_V12.xlsm` (March 2024) is the owner's pre-existing work. It is used only as the specification of what failed, and it is never modified. No code was copied from it. All code in the repository was written during the submission period. No code from any commercial accounting platform is included. Third-party libraries (openpyxl, pytest) are used under their open-source licences.
