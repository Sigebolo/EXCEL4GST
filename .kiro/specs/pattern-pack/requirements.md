# Requirements: Pattern Pack — take your coding knowledge anywhere

Status: spec, 2026-12-04. Owner: Sigebolo.

## Why

A client's coding knowledge (their chart, the header map from old workpapers, and every payee
the accountant decided) is the most valuable thing this workbook produces. It must not be
locked inside one `.xlsm` or one memory CSV. A **Pattern Pack** is one small, open,
versioned file that carries that knowledge to:
- the next period's workbook, on another machine;
- a colleague's workbook;
- an accounting platform that the accountant's firm runs as its system of record (the
  reference consumer is SmartAbacus; the format is open and any platform may read it).

## Principles

- **Evidence, not keys.** A pack carries what a person can read: the payee text, up to three
  sample memos, the code, the direction, how often and how it was decided. It never carries a
  hash or a tool-specific key: every consumer computes its own key from the samples, so two
  tools with different matching rules cannot silently disagree about what a key means.
- **Decisions keep their provenance.** Each rule says who decided it (`reviewed`, `manual`,
  `history`, `llm`) and where it came from (`origin`), so a consumer can weigh it and never
  echoes a rule back to the tool it came from.
- **Conflicts travel as conflicts.** A payee coded two ways is exported as one conflict entry
  listing both codes with counts, never as one silently chosen rule.
- **No secrets.** A pack never contains the API key, any token, or any credential.
- **Import is a proposal.** Every consumer, including this workbook, shows what an imported
  pack would change and applies it only when a person accepts it.

## Requirements (EARS)

### P1 Export
- P1.1 Home SHALL show **"7. Export pattern pack"**. It SHALL write
  `GST_PatternPack_<client>_<yyyymmdd>.json` beside the workbook (or in `Cfg_ClientFolder`
  when that exists) and report the counts.
- P1.2 The pack SHALL follow `pattern-pack.schema.json` in this folder (format
  `excel4gst.pattern-pack`, version 1), UTF-8, no BOM.
- P1.3 It SHALL contain: client (name, GST number, period of the workbook that exported it);
  the active chart (code, account, type, GST treatment, judgement flag); the header map; one
  rule per remembered payee + code (+ amount when the rule is amount-specific); one conflict
  per payee with two or more codes.
- P1.4 Each rule SHALL carry: `payee` (the memo signature as text), up to 3 `samples` (bank
  memos or old-workpaper payee text, as written), `code`, `account` (the name at export time),
  `direction` (`in`, `out` or `any`, from the chart type when the rule has no amount), `amount`
  (number or null), `uses`, `decided_by`, `origin`, `first_seen`, `last_seen`, `source_file`.
- P1.5 Rows decided only by chart keywords or the LLM below the learning threshold SHALL NOT be
  exported: only decisions a person stands behind, plus accepted LLM codes flagged `llm`.
- P1.6 The pack SHALL carry `integrity.sha256` over the canonical rules and conflicts arrays and
  `integrity.counts`, so a consumer can refuse a truncated or edited pack.
- P1.7 A contract test SHALL prove an exported pack contains no value of `Cfg_LLMKey` and no
  string matching a token or key pattern.

### P1b History rows: the bank's own words (optional array, v1.1)
- P1b.1 WHEN an old workpaper sheet is a **bank-template layout**, Eat old workpapers SHALL keep
  each row's original bank columns as found: the header cells exactly as written, in order, and
  the row's cell values. A bank-template layout is the bank's own CSV columns with coding columns
  added, recognised when the header row contains the columns of a known bank export. Examples:
  - ANZ: Type, Details, Particulars, Code, Reference, Amount, Date
  - ASB: Date, Unique Id, Tran Type, Cheque Number, Payee, Memo, Amount
  - BNZ and Kiwibank exports, recognised the same way.
- P1b.2 Export SHALL then add `history_rows`, one item per coded row:
  `{row_id, source_file, sheet, date, amount, bank_header: [...], bank_values: [...], code}`.
  `bank_values` are the cells as typed, with **no cleaning, trimming or re-spelling**. A consumer
  re-parses them with the same bank parser it uses for a real statement upload, so its own match
  key comes out identical. Changing one character here breaks that.
- P1b.3 Only rows whose code a person stands behind are exported. These are coded cells in an old
  workpaper, or Reviewed/Manual rows. Rows coded only by chart keyword or LLM are not exported.
- P1b.4 Horizontal hand-typed sheets (payee text but no bank columns) produce `rules` only, never
  `history_rows`. Their text is not the bank's, so a consumer cannot key it like a bank line.
- P1b.5 A pack SHALL hold at most 20,000 history rows. Above that, Export splits the file by
  financial year and names each file with the year.
- P1b.6 Contract tests:
  - `bank_values` round-trip byte-identically from the source sheet, including leading zeros, `*`
    card masks and trailing spaces;
  - no `history_rows` are produced from a horizontal sheet;
  - the 20k split.

### P2 Email for review carries the pack
- P2.1 "Email to accountant for review" (`../send-and-file/`) SHALL attach the pattern pack next
  to the key-free workpaper copy, unless `Cfg_SendPack = N`. The recipient is the client's own
  accountant (`Cfg_ReviewEmail`, editable on Setup). A platform SHALL NOT be assumed to ingest
  packs from a shared mailbox: a multi-firm platform cannot route one global inbox to the
  right firm. Getting a pack into a platform is the platform's upload screen (v1) or P4 (v2).

### P3 Import a pack into this workbook
- P3.1 Home SHALL show **"8. Import pattern pack"**. It SHALL show a preview on the History
  sheet — new rules, rules identical to memory, rules that disagree with memory — and change
  nothing until **Accept**.
- P3.2 Accept SHALL write rules through the same memory writer used by history import, with
  `Source = Pack` and `Workpaper = Pack: <file>`; a disagreement SHALL become a conflict
  (Review, both codes offered), never an overwrite.
- P3.3 Chart rows in the pack whose code is not in `tblCOA` SHALL be offered as
  "Add as new account", exactly like an unknown heading.
- P3.4 A rule whose `origin` equals this workbook's own `Cfg_PackOrigin` SHALL be skipped
  (no echo).

### P4 Optional direct upload (after v1)
- P4.1 IF `Cfg_PlatformUrl` (https only) and `Cfg_PlatformToken` are set THEN **Export** MAY
  also POST the pack to `<url>/api/pattern-packs`. The token is a secret: it SHALL be treated
  exactly like `Cfg_LLMKey` (cleared from any copy that leaves the machine, never written to a
  pack, never logged).
- P4.2 The response SHALL be shown verbatim: the platform's proposal number, or its error.

## Out of scope
- Transaction-level history (the coded rows themselves). A later version may add an optional
  `transactions` array; v1 carries rules only.
- Automatic two-way sync without a person accepting.
