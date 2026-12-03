# Steering: GST Workpaper (Excel + VBA)

Scope: `aixero/gst_workpaper/` and `AI_CA_Web/backend/app/api/endpoints/reports.py`
(`/reports/gst-workpaper/vba-workbook`).

## What this area is

A downloadable Excel workpaper for NZ GST. The accountant imports a bank CSV, the workbook
codes it (rules first, LLM for the tail) and produces GST101 plus a workpaper. The only
setting the user maintains is the LLM API key, on the Setup sheet.

## Contracts that must not drift

- Table names: `tblCOA`, `tblTx`, `tblCoding`, `tblChecks`, `tblLLMLog`, `tblAudit`.
- Named config cells: `Cfg_ClientName`, `Cfg_GSTNumber`, `Cfg_PeriodStart`, `Cfg_PeriodEnd`,
  `Cfg_GSTRate`, `Cfg_DateOrder`, `Cfg_LLMEndpoint`, `Cfg_LLMModel`, `Cfg_LLMKey`,
  `Cfg_LLMBatch`, `Cfg_MinConfidence`, `Cfg_MaxRows`, `Cfg_Temperature`.
- Return cells: `Box5`, `Box6`, `Box8`…`Box15` (no Box 7 in GST101).
- Coding columns: `Tx ID, Date, Memo, Amount, Code, Account, Type, GST Treatment, Taxable,
  GST, Net, Method, Confidence, Reason, Status, Reviewed By, Reviewed At`.
- VBA resolves sheets through `RequireSheet`/`RequireTbl`; never add a hard-coded sheet
  index, sheet name string, sum range or "last row" constant.
- The VBA never writes the API key anywhere except `Cfg_LLMKey`; the endpoint must refuse
  plain `http://`.

## GST rules encoded (NZ)

- Sign convention: money in positive, money out negative; GST follows the amount's sign.
- Standard = 15/115; Standard 50% = half of it (entertainment); Zero stays in Box 5 and Box 6
  with no GST; Exempt and None are outside Box 5/11.
- Box 5 = taxable + zero-rated income; Box 11 = taxable purchases/expenses including GST;
  Box 15 = Box 10 − Box 14; Box 9 and Box 13 are the only typed figures.
- Round per line to 2dp before summing.

## Working practice

- VBA lives as `.bas`/`.cls` text under `aixero/gst_workpaper/vba/`; keep `Option Explicit`
  and one responsibility per module.
- Workbook schema changes go through `builder.py` **and** the tests; the VBA depends on both.
- Tests: `pytest AI_CA_Web/backend/tests/test_gst_workpaper_vba.py`.
- Do not modify or redistribute the client's original `GST_WORK_SHEET_..._V12.xlsm`.
