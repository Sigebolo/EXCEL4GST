# Requirements: Workpaper v2 (redesign of existing functions)

Rationale and findings: `design.md` (read it first). IDs are referenced by `tasks.md`.

## V1 A person's answer is final (D4)
- V1.1 WHEN a person types or pastes a value into `Coding[Code]`, the workbook SHALL set
  `Method = Manual`, `Status = Coded`, `Reviewed By = Application.UserName`, `Reviewed At = Now`.
- V1.2 `AutoCode` and `CodeWithLLM` SHALL NOT change a row whose Method is Manual or whose
  Reviewed By is not empty.
- V1.3 `Coding[Code]` SHALL offer a dropdown of `tblCOA[Code]`.
- V1.4 A code written by any macro SHALL be stored as text, so it matches `tblCOA[Code]`.

## V2 No silent loss of bank rows (D5)
- V2.1 Two identical lines (same date, memo, amount) in one file SHALL both be imported.
- V2.2 Importing the same file twice SHALL still add zero rows.

## V3 Payees match the way an accountant reads them (D3)
- V3.1 `NormaliseMemo` SHALL keep letters outside A–Z (CJK, accented) and fold macrons to the
  base letter; a payee written only in Chinese SHALL have a non-empty signature.
- V3.2 `LearnedCode` SHALL try, in order: exact key; a key that is a whole-word prefix of the
  signature (≥ 2 words); a key that is a prefix of the signature with spaces removed (≥ 6
  letters). The longest matching key wins; exact always beats prefix.
- V3.3 The Reason SHALL say which key matched when it was a prefix match.

## V4 The client's chart comes from their old workpapers (D1)
- V4.1 On the Eat-old-workpapers mapping list, each unknown heading SHALL offer: an existing
  account, **Add as new account** (with Type and GST Treatment dropdowns, prefilled Expense /
  Standard), or Ignore.
- V4.2 Add as new account SHALL append a row to `tblCOA` with the next free code in the Type's
  range and the heading as the Account name, and write it to the header map.
- V4.3 Everything else is as in `../historical-workpaper-import/requirements.md`.

## V10 Accounts that need the accountant's judgement (owner decision 2026-12-04)
- V10.1 `tblCOA` SHALL get a column **Judgement** (`Y`/blank). A chart **keyword** hit on a
  Judgement account SHALL land in Review, never Coded, with Reason
  `Accountant decides: <account> (business or private?)`.
- V10.2 A memory or history hit on the same payee SHALL still code it: the accountant's past
  decision is the evidence. Example: history coded `AIA LIFE` to Drawing and `AMI INSURANCE` to
  Insurance, so each comes back the way it was decided.
- V10.3 The default chart SHALL set Insurance to GST Treatment **Standard** (business general
  insurance is standard-rated in NZ) with Judgement = Y, and add **Life insurance** (Exempt,
  Judgement = Y). Whether the company bears it, or it is the owner's private cost (Drawing), is
  the accountant's call, decided once per payee and then remembered.
- V10.4 Other default Judgement accounts: Entertainment, Shareholder drawings, Motor vehicle
  (private use share). The owner can set Y on any client account.

## Next phase (not for the Kiroween deadline)
- V5 Client folder `Cfg_ClientFolder` for memory, header map and chart (D2).
- V6 One memory engine (fold `BuildMemory` into `LearnedCode`), `Uses` in the weight (D3).
- V7 Bank memo from all text columns; dates outside the period flagged by a check (D5).
- V8 Array reads/writes and indexed memory for 10k rows.
- V9 Distribute as an `.xlam` add-in.
