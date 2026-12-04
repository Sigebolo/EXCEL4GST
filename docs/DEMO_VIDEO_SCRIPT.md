# Demo video script — EXCEL4GST (Kiroween 2026, Resurrection)

**Length: 2:50 (hard limit 3:00). Public on YouTube (not Unlisted). English narration.**
Judging weights this video for *Presentation* and is the main evidence for *Impact*,
*Implementation*, *Design* and *Idea*: every shot below earns one of those.

## Before you record (30 minutes, do not skip)

- **No client data on camera, ever.** The video is public. Use only the synthetic data:
  `python scripts/make_demo_data.py` → `dist/demo/` (bank CSV, two old workpapers, README).
  Do not open the real 2024 workbook or any client file in the recording.
- Build the kit on Windows 10/11 + Excel 2016+:
  `python -m gst_workpaper.kit --out dist --client "Demo Client Ltd" --gst "123-456-789" --start 2025-04-01 --end 2025-06-30`
  then `Install-GST-Workpaper.ps1 -EnableTrustAccess`. On Setup set **Opening bank balance =
  8450.00** (the generator prints the closing balance; Checks must reconcile to it).
- LLM key: put a real key in Setup for shot 5, and **blur it or keep the Setup sheet scrolled
  away from Cfg_LLMKey** in every shot. Press **Clear API key** before you save the file.
- Do a full dry run end to end, then reset (fresh kit, delete `GST_Memory.csv` and
  `GST_HeaderMap.csv` from the folder) and record.
- Screen: 1920×1080, 30 fps, Excel at 100% zoom (125% if the text is small), notifications
  off, a clean desktop. OBS or Win+G. Microphone, quiet room. **No music** (or royalty-free
  only, and quiet). No third-party logos except what is on screen in Excel and GitHub.
- Record each shot separately; cut them together. Add the on-screen captions in the edit.

## Shot list

| # | Time | On screen | Narration (read slowly) | Caption |
|---|---|---|---|---|
| 1 | 0:00–0:12 | A folder of old workpapers (the `dist/demo/old-workpapers` files renamed to look like years: FY2023, FY2024), then Excel with a VBA `Run-time error 9` box (record it once from the original *copy*, or show `Module7` code referencing the missing "GST" sheet) | "Every accountant has a drawer like this: years of GST workpapers, coded by hand. And the macros that were meant to help? One wrong sheet name and they stop." | *Dead technology: macro workpapers* |
| 2 | 0:12–0:27 | PowerShell: `git clone …`, `pip install`, the `kit` command; `dist\` fills with the workbook and the VBA kit; run the installer; open the .xlsm, **Enable Content**; Home sheet with the KPI cards | "We brought it back. One command builds the workbook from the repo — every sheet, table and GST101 formula — and one script installs the macros. Excel stays the tool the accountant already trusts." | *Rebuilt from specs, generated, not hand-made* |
| 3 | 0:27–1:02 | **The headline.** Home → **0. Eat old workpapers** → pick the `old-workpapers` folder → History sheet: two files, layouts detected *Horizontal* and *Vertical*; the mapping list shows **Bodycorp** and **Donation** → choose **Add as new account**; **Accounting fee** → pick 310; press **Finish** → summary box (rules learned, 1 conflict, rows skipped with reasons) → Memory sheet with `Source = History` rows | "Here's what's new. Point it at the old workpapers — any layout, accounts across the top or a code column. It finds the table by itself. A heading it doesn't know, it asks once — and the client's own account names become the client's chart. Years of coding, learned in one click. The old files are read-only; nothing in them changes." | *Your history is the setup* |
| 4 | 1:02–1:35 | Home → **1. Import bank file** → `sample-bank-2025q2.csv` → message: rows imported, 0 duplicates → Coding sheet: point at **BODY CORP ADMIN**, **CANCER SOCIETY OF NZ**, **SMITH & PARTNERS** with `Method = Learned` and Reason "Learned from historical workpaper …"; then **WYNN RESTAURANT** in **Review**: "Choose: Entertainment (2×) or Drawing (1×)" → pick Entertainment from the dropdown; then **AIA LIFE** coded Drawing and **AMI INSURANCE** coded Insurance | "Now a new quarter's statement. Every payee the history knew codes itself — no model call, and every row says where its answer came from. When the history disagrees with itself, it doesn't guess: it offers both and the accountant chooses. And judgement stays with the accountant: life cover the owner pays privately goes to drawings, because that's how this accountant decided it before." | *Learned, explained, never a silent guess* |
| 5 | 1:35–1:55 | Home → **3. LLM code** → the confirmation box (2 rows, cost guard) → the two unknown suppliers get `Method = LLM` with confidence; LLMLog row | "Only what's genuinely new goes to the model — two rows here, not two hundred — and only a code that exists in the chart is accepted. What the accountant keeps is remembered for next time." | *AI for the leftovers only* |
| 6 | 1:55–2:20 | Home → **4. Build workpaper** → Workpaper sheet; click a GST101 box to show it is a formula; Checks sheet: all PASS, highlight the reconciliation line (opening + movement = closing 12,687.30) | "Build. The GST101 boxes are formulas over the coding, not typed totals, and eleven checks must pass before anyone files — including the bank reconciliation." | *Every box traceable, every check green* |
| 7 | 2:20–2:42 | **Kiro.** The repo in Kiro: `.kiro/specs/historical-workpaper-import/requirements.md` (scroll the EARS requirements), then `design.md`, `tasks.md`; then `.kiro/hooks/guardrails.json`; then a live moment: paste a fake `ghp_…` token into a file and the guard hook blocks the agent with the reason | "Built with Kiro, spec first. Requirements, design and tasks for every feature live in the repo. Hooks keep the agent honest: it can't finish a turn with failing tests, a client file, or a leaked key — and the guard proves it can still catch one." | *Spec-driven · hooks · steering* |
| 8 | 2:42–2:50 | GitHub repo page `github.com/Sigebolo/EXCEL4GST` with the `.kiro` folder and Apache-2.0 visible | "EXCEL4GST. Your old workpapers aren't waste — they're how it learns. Built with Kiro for Kiroween 2026." | *github.com/Sigebolo/EXCEL4GST* |

## If something is not ready

- **Eat old workpapers not built in time:** drop shot 3, extend shot 4 to show `Method =
  Memory/Learned` from a second import of the same statement (learning across periods), and
  change the shot 8 line to "Your next workpaper learns from the last one." Do not show a
  feature that is not in the repo.
- **Running long:** cut shot 5 first, then shorten shot 2. Never cut shots 3, 4 or 6.
- **Import shows 0 rows:** wrong date order — Setup → Date order = DMY. **Buttons do nothing:**
  Enable Content, and the file must be `.xlsm`. **Excel offers to repair on reopen:** that is
  a failure; note the repair log in the issue, rebuild, re-shoot.

## Upload

- Title: `EXCEL4GST — your old GST workpapers teach the new one (Kiroween 2026)`
- Visibility: **Public**.
- Description, first line the repo URL, then: "An Excel GST workpaper for New Zealand
  accountants, resurrected with AI. Point it at years of hand-coded workpapers and it learns
  the client's chart and coding; the next bank statement codes itself, the model only sees
  what is new, and GST101 is formulas with eleven checks. Built with Kiro (specs, hooks,
  steering). Category: Resurrection. #KiroweenHackathon26"
- Paste the video URL into EXCEL4GST#1 and Sigebolo/SmartAbacus-AI-Accounting#1119.
