# Windows run sheet — import a real bank statement, end to end

The macros cannot run on the Linux build host, so this sheet is the acceptance test that
closes the gap. Budget 45 minutes plus one statement. Do it on a copy: never the client's
only file, never the original `GST_WORK_SHEET_..._V12.xlsm`.

**Pass means:** no `Run-time error` anywhere, the counts match the CSV, the boxes tie to a
hand calculation, and every blocking check says PASS.

## 0. What you need

- Windows 10/11 with Excel 2016 or later (365 preferred). 32- or 64-bit both fine.
- PowerShell 5.1 (installed by default).
- Python 3.9+ to build the kit (or use a kit zip someone already built).
- One real bank CSV/TSV export, with the running balance column kept.
- A spare folder, e.g. `C:\GSTTest\`.

## 1. Build the kit

```powershell
git clone https://github.com/Sigebolo/EXCEL4GST.git C:\GSTTest\EXCEL4GST
cd C:\GSTTest\EXCEL4GST
python -m pip install -r requirements.txt
python -m gst_workpaper.kit --out dist --client "Test Client Ltd" `
    --gst "123-456-789" --start 2025-04-01 --end 2025-06-30
```

Expected: `dist\GST_Workpaper_Test_Client_Ltd_20250401_20250630_VBA-kit.zip`. If Windows has
Excel and the VBProject trust setting is on, a ready `.xlsm` is produced instead — then skip
step 2.

## 2. Install the macros

```powershell
Expand-Archive dist\*_VBA-kit.zip -DestinationPath C:\GSTTest\kit
cd C:\GSTTest\kit\GST_Workpaper_VBA
powershell -ExecutionPolicy Bypass -File .\Install-GST-Workpaper.ps1 -EnableTrustAccess
```

- `-EnableTrustAccess` changes "Trust access to the VBA project object model" for the current
  user only. It is required to import modules.
- If that setting is blocked by policy, the script prints the manual path
  (File > Options > Trust Center > Macro Settings).

Open the `.xlsm`, click **Enable Content** when prompted. The workbook was downloaded, so
Windows may show "Marked as coming from the internet": right-click the zip > Properties >
Unblock before extracting if the macros are disabled with no prompt.

## 3. Confirm the shell before importing

| Where | Expected |
| --- | --- |
| Home | Six KPI cards, buttons 1–4 present, status bar text when clicked |
| Setup | Client, GST number, period prefilled; **API key empty**; Opening bank balance present |
| Setup | `Cfg_ClientName` cell holds the client name, not the GST number |
| COA | 30 chart rows, treatments only Standard / Standard 50% / Zero / Exempt / None |
| Coding | One empty template row with formulas in Account, Type, Treatment, Taxable, GST, Net |
| Bank | Header row only (one blank body row is normal before the first import) |
| Memory | Header row and one blank row; Setup shows **Memory file** and **Learn automatically = Y** |

## 4. Import the statement

Set **Setup > Opening bank balance** to the balance printed on the day before the first
transaction, then Home > **1. Import bank file** and pick the CSV.

Record what the message box says:

- imported count = transaction lines in the CSV
- duplicate count = 0 on a first import
- skipped count = title/blank/summary lines (not transactions)

Then check the workbook, not just the message:

1. **No blank row above the first transaction** on Bank or Coding.
2. Bank and Coding have the same number of data rows, same Tx IDs in the same order.
3. Oldest and newest dates match the statement; the amount column is signed (money in
   positive, money out negative).
4. The last Bank balance equals the closing balance printed in the statement.
5. A footer/total line from the CSV is **not** in Bank, and a merchant containing the word
   "total" (e.g. `TOTALENERGIES`) **is**.
6. Import the same file again: duplicates = the whole file, rows added = 0.

## 5. Rules and review

Import already ran the rules. Check:

- every row has a Method (`Memory`, `Learned`, `Rule` or blank), Confidence and Reason;
- low-confidence rows are `Review`, never `Coded`;
- no row is `Coded` with an empty Code;
- code one row by hand, run **2. Auto-code** again, and confirm the manual choice survives.

## 5b. Learning across workpapers

This is the feature that makes the second period cheaper than the first.

1. Select a few coded rows on Coding, press **Mark selected rows as reviewed**, then
   Home > **4. Build workpaper**. Expect the build message to end with
   `Learning: N new, M refreshed` and `N code(s) saved to <folder>\GST_Memory.csv`.
2. Open **Memory**: one row per reviewed payee with Code, Uses, Trust, Source, Last Seen and
   this job's label. Open the CSV in Notepad: UTF-8, one comment line, one header row.
3. Second job: copy the kit to a new folder, **keeping `GST_Memory.csv` beside the new
   workbook**, import the same statement. Expect those rows to carry `Method = Learned`, and
   **3. LLM code** to report fewer uncoded rows (ideally none).
4. Disagreement: open `GST_Memory.csv`, duplicate a row and change the copy's Code to a
   different account that exists in the chart, save. Open a new job with that file beside it
   and import: expect **Review** with `Remembered codes disagree for this payee (A and B)` -
   never a silent pick. Choose one code, mark the row reviewed and build: the other row must
   disappear from Memory, and a fresh import must code cleanly.
5. Forget: delete that row on Memory, press **Learn from this workpaper**, and confirm the
   row is gone from the CSV and stays gone after the next import.
6. Opt out: set **Learn automatically = N**, code a new supplier, build. The CSV must not
   change, and no new row may appear on Memory.

## 6. LLM step

1. Enter the API key on Setup; confirm it appears nowhere else (search the sheet names).
2. Home > **3. LLM code**. Expect a confirmation naming the row count and cost guard
   (`Max LLM rows per run`) *before* any request.
3. Watch the status bar through the batches. On success, rows gain `Method = LLM` with a
   Confidence.
4. Open LLMLog: one row per request, with model, rows, prompt/completion tokens, latency,
   HTTP status and a response hash.
5. Negative test: replace the key with `sk-invalid` and run again. Expect a clear message
   (401/403), no partial coding, and no crash.
6. Home > **Clear API key**, save, then confirm `Cfg_LLMKey` is empty.

## 7. Workpaper and boxes

Home > **4. Build workpaper**. Then:

- Workpaper shows every account with rows, totals tie to the Coding sheet column sums.
- "Needs attention" lists uncoded/Review rows, largest absolute amount first.
- GST101 boxes are formulas (click one) and contain no typed totals except Box 9 and Box 13.
- Hand-check three rows: a standard sale (`amount × 15/115`), a 50% entertainment line
  (**half** of that), and a zero-rated or exempt line (no GST).
- Checks: 11 rows, all blocking ones PASS. The reconciliation row proves
  `Opening balance + sum of amounts = last printed balance`.

## 8. Reopen and repeat

Save, close, reopen, allow macros, press `Ctrl+Alt+F9` (full rebuild). Nothing should change:
same codes, same boxes, no "We found a problem with some content" repair prompt. A repair
prompt is a failure — capture the `repair` log Excel offers.

## 9. Volume run (the real acceptance)

Repeat with the 10,167-row statement from issue #1119 if available; otherwise concatenate
the sample CSV ten times with distinct balances.

- Import completes without freezing or a "not responding" window.
- Time it: import, rules, and workpaper rebuild separately.
- Confirm the table range grew to the last row and the boxes still tie.

## 10. Evidence to attach to the issue

| Check | Result | Evidence |
| --- | --- | --- |
| Import counts vs CSV lines | | screenshot of message + row count |
| No blank placeholder row | | screenshot of row 5 on Bank/Coding |
| Duplicate re-import refused | | second import message |
| Rules method/confidence/reason | | screenshot of a few rows |
| Learned on the second job | | Method = Learned + LLM row count |
| Conflict becomes Review | | reason text naming both codes |
| Forget and opt-out leave the file alone | | CSV before/after |
| LLM batch + LLMLog hash | | screenshot, redact key |
| Invalid key handled | | message text |
| Boxes tie to hand calc | | three rows + working |
| 11 checks PASS | | Checks screenshot |
| Reopen: no repair prompt | | reopen screenshot |
| 10k rows, timings | | seconds per step |

## Failure signatures

| Symptom | Likely cause |
| --- | --- |
| `Run-time error 9` | a sheet was renamed; the macros expect the generated names |
| `Run-time error 1004` on import | sheet protected, or merged cells where the table must grow |
| Import says 0 transactions | date/amount columns not recognised — capture the first two lines |
| Mojibake in memos | the CSV is not UTF-8; save as UTF-8 and re-import |
| Buttons do nothing | macros disabled (Enable Content), or the file is `.xlsx` not `.xlsm` |
| Repair prompt on open | table/header mismatch — report it, the tests should have caught it |

## Rollback

Keep the generated `.xlsx` and the original CSV. Nothing in this sheet modifies the original
V12 workbook; to abandon a run, delete the folder and rebuild the kit.
