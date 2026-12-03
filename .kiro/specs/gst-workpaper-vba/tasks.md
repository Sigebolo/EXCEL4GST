# Tasks: GST Workpaper VBA kit

Status: built on 2026-12-03 (issue #1119). Keep this list current if the spec changes.

## Done

- [x] 1. Workbook shell: Home, Setup, COA, Bank, Coding, GST101, Workpaper, Checks, LLMLog,
      Audit, Guide; tables, named cells, validation, print areas.
- [x] 2. Chart-driven GST columns (`Account/Type/Treatment/Taxable/GST/Net`) and Box5…Box15
      formulas.
- [x] 3. Bank import: delimiter/header sniffing, date and amount parsing, whole-word summary
      filtering, fingerprint dedupe, bulk table write.
- [x] 4. Rule engine: payee memory (amount-aware), whole-word keyword scoring, sign guard,
      candidate shortlist, review state.
- [x] 5. LLM bridge: batching, candidate hints, HTTPS-only, validation, retries, token usage,
      response hash, LLMLog.
- [x] 6. Workpaper rebuild with needs-attention block ordered by exposure; checks summary.
- [x] 7. Audit trail, hashing, UI buttons, one-click import→rules→workpaper.
- [x] 8. Packaging: `.xlsm` when Excel COM exists, else a kit zip with the installer + README.
- [x] 9. Reports download endpoint and UI button.
- [x] 10. Tests pinning the workbook/VBA contract.

## Open

- [ ] 11. Run the kit in Excel on Windows: import a real ANZ CSV, code it, file-ready checks.
      (Cannot be executed on the Linux build host.)
- [ ] 12. Persist supplier memory across workbooks (currently per workbook).
- [ ] 13. Second bank account per workbook (out of scope deliberately).
- [ ] 14. Bank `.xlsx` import (currently CSV/TSV only; save as CSV first).
