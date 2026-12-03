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
| 2 Auto-code | Codes a payee the way it was coded earlier in the same workbook, then scores the chart keywords. A line out of the bank cannot be income; a line in cannot be a purchase, unless the memo says refund. Low confidence becomes **Review**, not **Coded**. |
| 3 LLM code | Sends only the uncoded rows, in batches, to the endpoint in Setup. The model may only return a code that exists in the chart; anything else is discarded. Replies are logged with model, tokens, latency and a hash. |
| 4 Build | Rebuilds the account summary from the tables and refreshes GST101. Sets the print area from the rows it wrote. Runs the checks summary. |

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
- Keywords match whole words, and a longer keyword beats a shorter one: `z energy`
  is stronger than `z`, and `rates` no longer matches `corporate`.
- The rule engine gives each uncoded row its top three candidate accounts, and the
  model is told to prefer a candidate that fits. Fewer unknowns, less spend.
- The workpaper lists what is not ready, largest amount first, so review starts
  where the risk is.
- Low confidence never becomes Coded: it becomes Review, with the reason attached.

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
python -m aixero.gst_workpaper.kit --out dist --client "Acme Ltd" --start 2025-04-01 --end 2025-06-30
python -m pytest AI_CA_Web/backend/tests/test_gst_workpaper_vba.py
```

Files:

```
aixero/gst_workpaper/
  builder.py                 workbook shell: sheets, tables, formulas, names
  kit.py                     download packaging (.xlsm or kit zip)
  Install-GST-Workpaper.ps1  imports the VBA, stores the key, saves .xlsm
  vba/modGSTW_Table.bas      tables, config, helpers
  vba/modGSTW_Import.bas     CSV import, date/amount parsing, dedupe
  vba/modGSTW_Rules.bas      payee memory and keyword coding
  vba/modGSTW_LLM.bas        batching, HTTP, validation, logging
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
