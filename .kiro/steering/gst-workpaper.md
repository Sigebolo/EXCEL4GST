# Steering: GST Workpaper (Excel + VBA)

Scope: `gst_workpaper/` (generator, VBA modules, installer) and `tests/test_contract.py`.

## What this area is

A downloadable Excel workpaper for NZ GST. The accountant imports a bank CSV, the workbook
codes it (memory and rules first, LLM for the tail) and produces GST101 plus a workpaper. The
only secret the user maintains is the LLM API key, on the Setup sheet.

## Contracts that must not drift

- Table names: `tblCOA`, `tblTx`, `tblCoding`, `tblChecks`, `tblMemory`, `tblLLMLog`,
  `tblAudit` (plus `tblHistory` and `tblHeaderMap` once the historical import lands).
- Named config cells: `Cfg_ClientName`, `Cfg_GSTNumber`, `Cfg_PeriodStart`, `Cfg_PeriodEnd`,
  `Cfg_GSTRate`, `Cfg_DateOrder`, `Cfg_LLMEndpoint`, `Cfg_LLMModel`, `Cfg_LLMKey`,
  `Cfg_LLMBatch`, `Cfg_MinConfidence`, `Cfg_MaxRows`, `Cfg_Temperature`, `Cfg_MemoryPath`.
- Return cells: `Box5`, `Box6`, `Box8`…`Box15` (no Box 7 in GST101).
- Coding columns: `Tx ID, Date, Memo, Amount, Code, Account, Type, GST Treatment, Taxable,
  GST, Net, Method, Confidence, Reason, Status, Reviewed By, Reviewed At`.
- Memory columns: `Key, Amount, Code, Uses, Trust, Source, Last Seen, Workpaper, Sample`.
- VBA resolves sheets through `RequireSheet`/`RequireTbl`; never add a hard-coded sheet
  index, sheet name string, sum range or "last row" constant.
- The VBA never writes the API key anywhere except `Cfg_LLMKey`; the endpoint must refuse
  plain `http://`. Any copy of the workbook that leaves the machine has the key cleared.

## GST rules encoded (NZ)

- Sign convention: money in positive, money out negative; GST follows the amount's sign.
- Standard = 15/115; Standard 50% = half of it (entertainment); Zero stays in Box 5 and Box 6
  with no GST; Exempt and None are outside Box 5/11.
- Box 5 = taxable + zero-rated income; Box 11 = taxable purchases/expenses including GST;
  Box 15 = Box 10 − Box 14; Box 9 and Box 13 are the only typed figures.
- Round per line to 2dp before summing.

## Working practice

- VBA lives as `.bas`/`.cls` text under `gst_workpaper/vba/`; keep `Option Explicit` and one
  responsibility per module.
- Workbook schema changes go through `builder.py` **and** the tests; the VBA depends on both.
- A preview or import feature calls the same function the live path uses (for example
  `MemoSignature`, `LearnedCode`); it never re-implements matching on the side.
- Tests: `python -m pytest -q`. Repo guard: `python scripts/kiro_guard.py`.
- Do not modify or redistribute the client's original `GST_WORK_SHEET_..._V12.xlsm`, and never
  commit a real client workpaper; test fixtures are generated synthetically at test time.
