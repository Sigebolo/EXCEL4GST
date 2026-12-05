# GST Workpaper (Excel + VBA)

A GST workpaper that codes a bank statement, produces the GST101 boxes and a
reviewable workpaper, without anyone maintaining macros for each client. The
only thing to look after is the **LLM API key**.

This replaces the hand-built macro workbook (issue #1119). The old file is not
used or modified.

## Start here

1. Unzip the kit.
2. `powershell -ExecutionPolicy Bypass -File .\Install-GST-Workpaper.ps1 -EnableTrustAccess`
   (or pass `-ApiKey "sk-..."` to store the key in the same step).
3. Open the `.xlsm`, **Enable Content**, then open **Setup** and fill:
   client, GST number, period, and the **API key**.
4. On **Home**: `1 Import bank file` — it imports, codes with the rules and rebuilds the
   workpaper in one click — then `3 LLM code` for the leftovers, then `4 Build workpaper`.
5. Read **Checks**. Every blocking check must say PASS before you file.

If the download was a ready `.xlsm` (Windows server with Excel), step 2 is
already done.

## What each step does

| Step | What happens |
| --- | --- |
| 1 Import | Reads the CSV/TSV as the bank exported it. Sniffs the delimiter, finds the header row, normalises `16/05/2025`, `16-Mar-25`, `$1,234.56`, `(45.00)`, debit/credit pairs. Refuses a line it has already imported. Writes `Bank` and a matching `Coding` row, then runs the rules and rebuilds the workpaper. |
| 2 Auto-code | Codes a payee the way it was coded earlier in the same workbook, then the way earlier workpapers coded it (the memory file), then scores the chart keywords. A line out of the bank cannot be income; a line in cannot be a purchase, unless the memo says refund. Low confidence becomes **Review**, not **Coded**. |
| 3 LLM code | Sends only the uncoded rows, in batches, to the endpoint in Setup. The model may only return a code that exists in the chart; anything else is discarded. Replies are logged with model, tokens, latency and a hash. |
| 4 Build | Rebuilds the account summary from the tables and refreshes GST101. Sets the print area from the rows it wrote. Runs the checks summary and, if `Learn automatically` is Y, saves what the job taught to the memory file. |

## The one setting: the API key

- Stored in `Setup` and nowhere else. It is sent only to the endpoint in `Setup`,
  over HTTPS (the macros refuse a plain `http://` endpoint).
- **Clear API key** on Home removes it. Do that before the file leaves your machine.
- Any OpenAI-compatible `/chat/completions` endpoint works (OpenAI, Azure
  OpenAI-compatible deployments, DeepSeek, Gemini's compatibility endpoint, a
  local gateway). Model, batch size, cost cap and confidence floor are all on
  Setup.

## What makes it automatic

- Import is one click: normalise, dedupe, rule-code, rebuild. The paid LLM step is
  the only one that asks before spending.
- A payee coded in this workbook is coded the same way next time. The same payee
  and the same amount (a standing order, a subscription) score higher than the payee
  alone, so one-off purchases do not inherit a subscription's account.
- A payee coded in a *previous* workpaper is coded again from the memory file, before
  the chart and before the LLM. The second period sends fewer rows, and a supplier the
  client uses every month costs nothing after the first time.
- Keywords match whole words, and a longer keyword beats a shorter one: `z energy`
  is stronger than `z`, and `rates` no longer matches `corporate`.
- The rule engine gives each uncoded row its top three candidate accounts, and the
  model is told to prefer a candidate that fits. Fewer unknowns, less spend.
- The workpaper lists what is not ready, largest amount first, so review starts
  where the risk is.
- Low confidence never becomes Coded: it becomes Review, with the reason attached.

## Learning across workpapers

`Memory` is the list; the file named on **Setup > Memory file** (`GST_Memory.csv` beside the
workbook by default) is what carries it to the next job. The macros load that file before
auto-coding and rewrite it on every build, so the knowledge lives with the client's
workpapers rather than inside one workbook.

| What | Detail |
| --- | --- |
| Learned | a row marked reviewed; a code typed by hand; an LLM answer with confidence ≥ 0.9. |
| Not learned | rule hits, within-workbook memory hits and codes that were themselves learned — they would only echo the workbook back to itself. |
| Match | the payee signature is enough to code a row, but the same amount scores three times higher and lifts confidence. A row with a blank Amount applies to any amount. |
| Trust | a human entry outranks an LLM entry. A learned hit is `Method = Learned` with the count and date in Reason. |
| Disagreement | two different codes for one payee from different jobs does not pick a winner: the row comes back as **Review** naming both codes. Choosing one and marking it reviewed settles that payee and amount. |
| Correction | changing a code and rebuilding replaces that job's entry instead of creating a conflict. |
| Forget | delete the row on `Memory` (and save by running Learn or Build), or edit/delete the CSV. A `.bak` of the previous file is kept. |
| Privacy | the file holds payee text and codes only — no amounts beyond the transaction, no bank data, no API key. It stays on the machine. |

**Eat old workpapers** reads coding tables only. A bank paste, a statement paste or a tab
with nothing to learn becomes one History line that says why. A tab that repeats another
tab's transactions (a sorted paste, a re-cut summary) is a copy: it is learned once, never
twice. To overrule a line the scan left out, change its **Layout** on the History sheet
(`Vertical`, `Horizontal` or `Skip`) and press **Scan again**; a copy stays a copy.

A workpaper is "already imported" by its **content**, not its file name: the Audit row
keeps a CRC-32 + byte-length token (`id=crc32:…`) and the full path, so one template name
in two folders is learned twice, while a file re-saved at the same path is reported as
changed and skipped. To force a re-import (after editing a file, or to clear a legacy
name-only row), delete that file's `History file` row on the Audit sheet and scan again.

Set **Setup > Learn automatically** to `N` for a workbook that must not teach the shared
file (for example, a trial run). The file is UTF-8, one header row plus one row per
remembered code, and is safe to open in Excel for a look.

## GST treatment

The account decides GST; the model never types a rate.

| Treatment | GST | Where it lands |
| --- | --- | --- |
| Standard | 15/115 | Box 5/8 (income), Box 11/12 (purchases) |
| Standard 50% | half of 15/115 | entertainment; same boxes |
| Zero | none | Box 5 and Box 6 (zero-rated supplies) |
| Exempt | none | outside Box 5 and Box 11 |
| None | none | outside the return (wages, drawings, bank fees, balance sheet) |

Sign convention: money in is positive, money out is negative. GST follows the
sign, so Box 8 is positive output tax and Box 12 is positive input tax.
Amounts are rounded per line (2dp) before they are summed, which is how
invoices are rounded.

Box 9 (debit adjustments) and Box 13 (credit adjustments) are the only typed
figures on the return.

## Audit trail

`Audit` records every import, rule run, LLM run, review sign-off and key clear.
`LLMLog` records each request: id, model, rows, prompt/completion tokens,
latency, HTTP status and a hash of the response text. Hashes are SHA-256 where
.NET exposes it, otherwise a deterministic 32-bit hash; the prefix in the cell
says which.

## Limits (deliberate)

- One bank account per workbook. Use one workbook per account/period.
- Import expects a CSV/TSV export; `.xlsx` bank exports should be saved as CSV first.
- It does not file the return or talk to myIR.
- The workbook is the working paper, not a system of record: it never writes
  back to the accounting database.

## Rebuilding this kit (developers)

The workbook shell is generated with openpyxl; the macros live as `.bas` text.
A macro-enabled file cannot be compiled on Linux, so the packager serves a kit
(or a real `.xlsm` when Excel COM is available on the host).

```bash
python -m gst_workpaper.kit --out dist --client "Acme Ltd" --start 2025-04-01 --end 2025-06-30
python -m pytest tests/test_contract.py
```

Files:

```
gst_workpaper/
  builder.py                 workbook shell: sheets, tables, formulas, names
  kit.py                     download packaging (.xlsm or kit zip)
  Install-GST-Workpaper.ps1  imports the VBA, stores the key, saves .xlsm
  vba/modGSTW_Table.bas      tables, config, helpers
  vba/modGSTW_Import.bas     CSV import, date/amount parsing, dedupe
  vba/modGSTW_Rules.bas      payee memory, learned codes, keyword coding
  vba/modGSTW_LLM.bas        batching, HTTP, validation, logging
  vba/modGSTW_Learn.bas      cross-workpaper memory: load, match, learn, save
  vba/modGSTW_History.bas    old workpapers: scan, layouts, mapping, Finish
  vba/modGSTW_Return.bas     workpaper summary
  vba/modGSTW_Checks.bas     checks summary
  vba/modGSTW_Audit.bas      audit trail and hashing
  vba/modGSTW_UI.bas         Home buttons and status
  vba/modGSTW_Main.bas       button entry points
  vba/ThisWorkbook.cls       open/save hooks
```

The VBA never hard-codes a sheet index, a sum range or a table name. Tables are
`tblCOA`, `tblTx`, `tblCoding`, `tblChecks`; configuration cells are named
`Cfg_*`; the return cells are `Box5`…`Box15`.
