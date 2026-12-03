# Design: GST Workpaper VBA kit

## Shape

```
aixero/gst_workpaper/
  builder.py        workbook shell (openpyxl) — the contract in code
  kit.py            packaging: .xlsm via Excel COM, else zip kit
  vba/              macros as text, one module per responsibility
  Install-*.ps1     imports the macros into the generated workbook
README.md           user + developer guide
```

## Data flow

```
bank CSV → Import → Bank.tblTx + Coding.tblCoding (Uncoded)
        → Rules (memory, keywords) → Coding.Code/Method/Confidence/Reason
        → LLM (uncoded only, batched) → Coding.Code (validated) or Review
        → Build → Workpaper summary + attention list
        → GST101 formulas (Box5…Box15) → Checks → Audit/LLMLog
```

## Workbook layers

- **Inputs** (green): Setup cells, COA rows, Coding.Code, GST101 Box 9/13.
- **Calculated**: Coding.Account/Type/Treatment/Taxable/GST/Net (VLOOKUP + arithmetic),
  GST101 boxes, Home KPIs, Checks.
- **Written by macros**: Bank rows, Coding rows, Workpaper summary, Audit/LLMLog.

## Decisions

1. **Chart decides GST, the model decides only the code.** This keeps a model error to a
   misclassification, never a wrong tax box. `Taxable` is derived from treatment; GST is
   `ROUND(amount - amount/(1+rate), 2)` (half for `Standard 50%`).
2. **Sign convention is the bank's.** Income positive, expense negative; `GST` inherits the
   sign, so output tax is positive and input tax is negative; boxes 8/12 take magnitudes with
   sign-aware SUMIFS.
3. **Box 11 counts taxable spend only** (Standard / Standard 50%), not wages or bank fees.
   Box 5 includes zero-rated income but excludes exempt income.
4. **Memory beats keywords beats the model.** Method is persisted per row so a reviewer can
   audit the provenance.
5. **VBA text, binary only on demand.** A `.xlsm` cannot be compiled on Linux; the kit keeps
   macros reviewable and lets a Windows host produce the binary on download or via the
   installer.
6. **Bulk table growth.** Import resizes the table once and writes columns as arrays; it
   never adds thousands of list rows one at a time.
7. **Blank placeholder rows** are cleared or reused; the importer treats a single blank row
   as appendable space so the first import does not sit under an empty line.

## Failure handling

- Import raises actionable errors (no date column, no amount column, empty file); the button
  reports the step and states that no data was changed.
- LLM stops after two failed batches and reports the provider message; a 401/403/404 message
  names the fix.
- Audit writes are best-effort (`On Error Resume Next`) so evidence logging never blocks a
  coding run.

## Testing

`AI_CA_Web/backend/tests/test_gst_workpaper_vba.py` pins the contract: sheets, tables, named
cells, table-driven formulas, empty key, kit contents, `Option Explicit`, sheet constants and
the absence of the old notebook's broken sheet references. VBA is reviewed statically because
it cannot execute on the build host.
