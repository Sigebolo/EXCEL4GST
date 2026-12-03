# Workpaper v2: review of what exists, and what to redesign

Date: 2026-12-04. Method: every module was read end to end (builder, kit, installer, all VBA
modules, contract tests, run sheet) before designing anything new. Line references are to
`main` at f90a533. Items marked **[verify]** are read from code and must be confirmed in Excel.

## 1. What the product is today (one line per stage)

| Stage | Entry | Writes |
|---|---|---|
| Import | `GSTW_ImportBankFile` → `ImportBankFile` (Import:16), then AutoCode + Build | `tblTx`, `tblCoding` (Uncoded) |
| Auto-code | `AutoCode` (Rules:17): this-workbook memory → learned memory → chart keywords | Code, Method, Confidence, Reason, Status |
| LLM | `CodeWithLLM` (LLM:13), blank codes only, code must exist in chart | same + `tblLLMLog` |
| Review | type a Code, or select rows → `MarkSelectedReviewed` (Rules:339) | Status, Reviewed By/At |
| Build | `BuildWorkpaper` (Return:11) → `LearnFromWorkpaper` | Workpaper sheet, `tblMemory`, `GST_Memory.csv` |
| GST101 / Checks | formulas over `tblCoding` (builder 484–653) | — |

The core idea is right and is what makes this tool reach far more people than a SaaS ledger:
**Excel is already open on every NZ accountant's desk.** The weak points are all about what
happens on the second client, the second period and the tenth year of history.

## 2. Findings that matter to an accountant (ranked)

1. **A typed code can be overwritten.** A typed code leaves `Status = Uncoded`; `AutoCode`
   re-codes every Uncoded row (Rules:51), so the next import or Auto-code can replace the
   person's answer with a rule hit. A person who overwrites an LLM code keeps `Method = LLM`,
   so the correction is not learned as Manual (Learn:66). **[verify]**
2. **Code text vs number.** COA Code is text (`@`, builder:384); macros write `"400"` into a
   General cell, which Excel may store as the number 400, so the VLOOKUP for Account/Type/GST
   returns blank and "Every code exists" fails. **[verify — if true this breaks every box]**
3. **Identical same-day purchases are dropped.** The duplicate fingerprint is date + memo +
   amount + balance (Import:551); with no balance column two real $4.50 coffees on one day
   become one row. Silent data loss.
4. **The client's own chart has no way in.** `build_workbook(coa=…)` exists but `kit.py:61`
   never passes it and there is no import button. Old workpapers use the client's account
   names (Bodycorp, Donation, Drawing, Accounting fee, CHEQUE); with the default 31-account
   chart most of them have no account to map to.
5. **Non-ASCII payees cannot be learned.** `NormaliseMemo` (Import:559) keeps only A–Z/0–9, so
   a Chinese payee has an empty signature and `RememberOne` skips it; "Māori" splits.
6. **Payee written differently never matches.** `MemoSignature` keeps the first three tokens:
   `cancer society` ≠ `CANCER SOCIETY OF`; `S.M. CHAN` (`S M CHAN`) ≠ `SM CHAN AND`.
7. **Two memory engines disagree.** `BuildMemory` (Rules:141, any method, first code wins, no
   conflicts) and `LearnedCode` (Learn:105, weighted, conflicts) answer the same question
   differently. `Uses` does not affect weight, so 50 uses and 1 use tie.
8. **Bank memo columns are dropped.** `FindColumn` keeps one memo column; Westpac "Other
   Party", ANZ "Particulars/Code/Reference" are lost, and the header detector's synonyms differ
   from the column synonyms (Import:83 vs 334).
9. **Speed at 10k rows.** Auto-code reads cell by cell and `LearnedCode` rescans all memory
   per row; a history import makes memory large. Index once, read and write arrays.
10. **Each workbook carries its own copy of the macros**, so a fix means reinstalling into
   every client workbook. An add-in (`.xlam`) would fix that (post-deadline).
11. Smaller: `ReportError` always claims nothing changed (UI:100) even after a partial run;
   Home text says "Run all does 1-4" but the button says 2–4; "Insurance" is Exempt in the
   default chart (general insurance is standard-rated in NZ — check with the owner).

## 3. Redesign decisions

### D1 The client's old workpapers are the setup (merges findings 4, 5, 6 into one feature)
"Eat old workpapers" does not only learn payees; it **builds the client's chart from the
headings it finds**. An unknown heading on the one-time mapping list offers three choices:
an existing account, **"Add as new account"** (Type and GST Treatment picked from two
dropdowns, prefilled Expense / Standard), or Ignore. After the first client file, the chart,
the header map and the memory are the client's own. This is the foolproof path: the
accountant never builds a chart by hand.

### D2 One client folder
`Cfg_ClientFolder` (default: the workbook's folder). Memory (`GST_Memory.csv`), header map
(`GST_HeaderMap.csv`) and the client chart (`GST_Chart.csv`) live there; every period's
workbook for that client points at the same folder. `Cfg_MemoryPath` keeps working as an
override. On open, a workbook with an empty COA and a `GST_Chart.csv` in the folder loads it.

### D3 One matcher, Unicode-aware, forgiving
`MemoSignature` stays the only key function, with `NormaliseMemo` keeping any letter
(`ChrW` > 127 that is not punctuation) and folding macrons (ā→A). `LearnedCode` becomes the only
memory lookup (this-workbook memory is folded in as trust 3 entries), with, in order:
exact key → whole-word prefix key (≥ 2 words) → compact prefix (spaces removed, ≥ 6 letters).
`Uses` adds `log2(1 + uses)` to the weight so repeated history outweighs a one-off.

### D4 A person's answer is final
A worksheet Change handler on `Coding[Code]` sets `Method = Manual`, `Status = Coded`,
`Reviewed By/At` when a person types or pastes a code; `AutoCode` and `CodeWithLLM` skip any
row whose Method is Manual or whose Reviewed By is set. `Coding[Code]` gets a dropdown over
`tblCOA[Code]`. Codes are written as text (`NumberFormat = "@"` before the write) so the
VLOOKUP matches. **[verify finding 2 first; if Excel keeps them as text this is a no-op]**

### D5 Bank import keeps everything the bank gave
Memo = `Other Party | Particulars | Code | Reference | Description` (whichever exist, joined
with " | ", same as the payee first). Fingerprint adds the occurrence number of identical
lines within the file, so two real coffees stay two rows and a re-imported file is still
refused. Dates outside the period are flagged in a new check.

## 4. What ships for Kiroween (deadline 2026-12-05 11:00 NZT) and what waits

| Phase | Items | Why |
|---|---|---|
| **Now** | D4 (protect manual codes) + finding 2 check; D5 fingerprint only; D1 Eat old workpapers incl. "Add as new account"; D3 prefix + Unicode in `MemoSignature`/`LearnedCode` | correctness the demo depends on + the headline feature |
| Next | D2 client folder; D3 single matcher + Uses weight; D5 memo columns + period check; speed | multi-client, years of history |
| Later | add-in `.xlam`; send-and-file spec | distribution |

Task list: `tasks.md` in this folder. The detailed spec for D1 is
`../historical-workpaper-import/`.
