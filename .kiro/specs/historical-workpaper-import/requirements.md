# Requirements: Eat old workpapers (historical coding import)

Status: spec approved for build, 2026-12-04. Owner: Sigebolo. Builder: Hoppi.
Source: Sigebolo/SmartAbacus-AI-Accounting#1119 (comments 7388460673 and 7395101653).

## Why

Every client already has years of hand-coded GST workpapers. Today the workbook learns only
from workpapers it produced itself, one period at a time, so every client starts from zero.
The coding decisions are already in those old files. This feature reads them once and turns
them into memory, so the first new statement codes the known payees with no model call.

**Design goal: foolproof.** One button, pick a folder, done. The accountant is asked
something only when the file genuinely cannot answer it (an account column whose name is not
in the chart), and each such question is asked once per client, ever.

## Glossary

- **Horizontal workpaper**: accounts are columns; each transaction is a row; the amount sits
  in the column of the account it was coded to.
- **Vertical workpaper**: one transaction per row with a Code (or Account) column.
- **Header map**: the remembered link from a column heading in an old workpaper to a chart
  code, e.g. `Bodycorp → 455`. Stored beside the memory file so every job for the client
  shares it.

## Requirements (EARS)

### R1 One button
- R1.1 The Home sheet SHALL show a button **"0. Eat old workpapers"** above step 1.
- R1.2 WHEN pressed, the workbook SHALL ask for a folder or one or more files
  (`.xlsx`, `.xlsm`, `.xls`, `.csv`) and process every sheet of every file without further
  questions about layout.
- R1.3 Every source file SHALL be opened read-only and closed without saving. The source
  file's bytes and modified time SHALL be unchanged after the run.
- R1.4 The run SHALL NOT call the LLM and SHALL NOT need an API key.

### R2 Find the layout by itself
- R2.1 For each sheet the workbook SHALL search the first 30 rows for a header row.
- R2.2 IF the header row has a code column (heading equal, ignoring case, spaces and
  punctuation, to one of `Code`, `Account`, `Account Code`, `A/C`, `GL`, `GL Code`, `科目`,
  `编码`) THEN the sheet SHALL be read as **vertical**.
- R2.3 ELSE IF the header row has a payee column and at least two other columns that hold
  numbers in the rows below THEN the sheet SHALL be read as **horizontal**.
- R2.4 ELSE the sheet SHALL be skipped with the reason "no workpaper table found".
- R2.5 The payee column is the first heading matching `Paid to`, `Payee`, `Description`,
  `Details`, `Particulars`, `Memo`, `Narrative`, `Other Party`, `Name`, `收款方`, `描述`.
- R2.6 The detected layout of each sheet SHALL be shown on the History sheet, and the
  accountant MAY change it (dropdown) and press **Scan again** before finishing.

### R3 Read the rows
- R3.1 Vertical: each row with a payee and a non-empty Code SHALL become one candidate
  `(payee, code)`.
- R3.2 Horizontal: each row with a payee and **exactly one** numeric value among the account
  columns SHALL become one candidate `(payee, column heading)`.
- R3.3 Columns whose heading is a bookkeeping column, not an account, SHALL be ignored:
  `Date`, `Ref`, `Reference`, `Amount`, `Total`, `Totals`, `Bank`, `Balance`, `GST`, `Net`,
  `Gross`, `Month`, `Notes`, `Comment`, `Type`, `Tran Type`.
- R3.4 Cell values SHALL be read with `Value2`, so a number shown as `#####` (narrow
  column) is still read as a number. A text value in an account column is skipped with the
  reason "amount is text".
- R3.5 Rows SHALL be skipped, with the reason counted, when: the payee is blank; any cell of
  the row reads `Total`, `Subtotal`, `Sub-total`, `Grand total`, `合计`, `小计`, `Balance b/f`
  or `Brought forward`; a vertical row has an empty Code.
- R3.6 A horizontal row with numbers in two or more account columns SHALL be listed as
  **"Split row"** and not learned.
- R3.7 Negative amounts (refunds, reversals) SHALL be learned like positive ones.

### R4 Map headings to the chart, asking at most once
- R4.1 A heading or Code value SHALL map to a chart code automatically only when it equals a
  `tblCOA` Code or Account name after ignoring case, spaces and punctuation, or when the
  header map already holds it. Nothing else is guessed.
- R4.2 Every heading that does not map SHALL appear once on the History sheet's mapping
  list with: the heading as written, how many rows use it, three sample payees, and a
  dropdown of chart accounts plus **Ignore this column**.
- R4.3 WHEN the accountant chooses a code or Ignore, that choice SHALL be saved to the header
  map file and used automatically for every later file and job of this client.
- R4.4 A vertical Code value that is not in the chart and not mapped SHALL be listed the same
  way; it SHALL NOT be dropped silently.

### R5 Finish writes memory
- R5.1 WHEN every heading in use is mapped or ignored, **Finish** SHALL write each candidate
  to Memory (`tblMemory` and the memory CSV) with `Source = History`, `Trust` equal to
  Reviewed, a blank `Amount` (a payee-level rule), and `Workpaper = History: <file name>`.
- R5.2 IF there are no unmapped headings THEN the first press SHALL finish in one click.
- R5.3 The same payee with the same code seen in several rows or files SHALL be one memory
  row whose `Uses` counts the occurrences.
- R5.4 The same payee with two different codes in the history SHALL be kept as two rows. On a
  new statement that payee SHALL land in **Review** with **both codes offered for selection**:
  `Code` prefilled with the code used more often, and the Reason reading
  `Choose: 455 Entertainment (10×) or 880 Drawing (1×)`. The accountant picks one (dropdown or
  typing); that pick is learned as Reviewed for this payee and amount. (Owner decision
  2026-12-04: never a silent pick.)
- R5.5 Re-running the import on the same file SHALL NOT double `Uses` or create duplicates.
- R5.6 Memory written by the history import SHALL NOT delete or overwrite a code a person
  reviewed in a workpaper (`Source = Reviewed/Manual`).
- R5.7 The run SHALL add one Audit row per file: file name, layout per sheet, rules learned,
  conflicts, rows skipped by reason.

### R6 New statements use it
- R6.1 WHEN a new bank statement is imported, a payee learned from history SHALL be coded by
  the existing lookup with `Method = Learned` and a Reason naming the historical file.
- R6.2 A historical payee written shorter than the bank memo SHALL still match: if no full
  signature matches, the lookup SHALL try memory keys that are a whole-word prefix of the new
  row's signature (at least 2 words or 6 letters), and use the longest one.
  Example: history `cancer society` matches bank `CANCER SOCIETY OF NZ DD 4471`.
- R6.3 No model call SHALL be made for a row coded from history.

### R7 Summary
- R7.1 After Finish the workbook SHALL show one message: files read, sheets per layout,
  rules learned, conflicts, rows skipped by reason, headings mapped by hand.
- R7.2 The History sheet SHALL keep the per-row result (file, sheet, row, layout, payee,
  heading or code, mapped code, status, reason) for audit.

## Acceptance

Using the historical horizontal workpaper from #1119 (comment 7388460673), after Eat old
workpapers and mapping any unknown headings once:

| Payee in the old workpaper | Learned as |
|---|---|
| Body Corp Admin | Bodycorp |
| cancer society / blind foundation / fred hollows | Donation |
| ANZ CASHBACK VISA / CHEQUE WITHDRAWAL | Drawing |
| FONG MEI CAFE / STAR VIETNAM FOOD / WYNN RESTAURANT | Entertainment |
| S.M. CHAN & partners | Accounting fee |
| TRANSACTION FEE | Bank Fees |

Then a new statement containing those payees codes them to the same accounts with
`Method = Learned`, makes no model call, and a payee with two codes in history is Review.
The same holds for a vertical workpaper with a Code column. The source files are unchanged.

## Out of scope

- Scanned or PDF workpapers.
- Guessing a heading's account by similarity (it is asked once instead).
- Learning GST treatment from old files: the chart decides GST.
