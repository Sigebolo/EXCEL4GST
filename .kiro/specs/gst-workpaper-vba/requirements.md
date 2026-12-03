# Requirements: GST Workpaper VBA kit

Source: issue #1119 (client's broken `GST_WORK_SHEET_20240331_MACRO_V12.xlsm`), plus the
redesign brief: professional, automatic, and the only maintained setting is an LLM API key.

## R1 — Workbook is generated, not hand-built

- R1.1 The workbook shell is produced by code: sheets, tables, named cells, validation,
  formulas and print areas.
- R1.2 The macros resolve tables and config by name only. No sheet index, sheet-name string,
  fixed sum range or fixed last row may appear in VBA.
- R1.3 A downloaded workbook contains no API key.

## R2 — Import

- R2.1 Accept CSV/TSV as exported by NZ banks: sniff delimiter, find the header row within
  the first ten lines, fall back to positional columns.
- R2.2 Normalise dates (`16/05/2025`, `16-Mar-25`, `16-Mar`, ISO with time), respecting a
  DMY/MDY/Auto setting, and amounts (`$1,234.56`, `1,234.56-`, `(45.00)`, debit/credit pairs).
- R2.3 Skip non-transaction summary lines at whole-word boundaries (a fuel station named
  TOTALENERGIES is a transaction).
- R2.4 Refuse duplicate lines by deterministic fingerprint; report imported, duplicate and
  skipped counts.
- R2.5 Import then codes with rules and rebuilds the workpaper in the same action.

## R3 — Coding

- R3.1 Deterministic first: payee memory (payee+amount stronger than payee alone), then
  whole-word keyword scoring with specificity weighting and a debit/credit sign guard.
- R3.2 Every coded row records method, confidence and a human reason.
- R3.3 Confidence below the configured floor becomes `Review`, never `Coded`.
- R3.4 Manual coding survives re-runs; review sign-off records the user and timestamp.

## R4 — LLM

- R4.1 Only uncoded rows are sent, batched and capped by a cost guard.
- R4.2 HTTPS only; key read from `Cfg_LLMKey`.
- R4.3 The engine's top three candidate accounts accompany each row.
- R4.4 A returned code must exist in the active chart or it is discarded.
- R4.5 Retry on 429/5xx/network; one retry without `response_format` on HTTP 400.
- R4.6 Every request is logged with model, rows, tokens, latency, HTTP status and a response
  hash. The model never decides GST treatment.

## R5 — Return and workpaper

- R5.1 GST101 boxes are formulas over the coding table; only Box 9 and Box 13 are typed.
- R5.2 Workpaper summary is rebuilt from the tables, with a needs-attention block ordered by
  absolute amount.
- R5.3 Print areas follow the rows written.

## R6 — Checks and audit

- R6.1 Eleven checks, each a visible formula: completeness, duplicates, bank/coding agreement,
  code validity, treatment presence, box arithmetic, period setup, rate sanity, review queue,
  key availability, plus bank movement reconciling to the printed closing balance.
- R6.2 Audit trail records import, rule run, LLM run, review and key clear.

## R7 — Delivery

- R7.1 On a Windows host with Excel, the download is a macro-enabled `.xlsm` with the VBA
  already imported.
- R7.2 Otherwise, the download is a kit: workbook, VBA source, one-click PowerShell installer
  and README.
- R7.3 Available from the Reports UI for the client and period in view.
