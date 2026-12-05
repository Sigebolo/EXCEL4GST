# Design: File identity for "Eat old workpapers"

Requirements: `requirements.md` (R11). Review that led here: the expert spec
review (v2). Parent designs:
`../historical-workpaper-import/design.md` and
`../history-scan-hardening/design.md` ("History is the only state").

## Shape

One new table column, one VBA hash helper, mirrored in Python. Everything else
stays as built.

```text
ScanFile (per file)
  token = FileIdentity(path)        chunked binary read, before Workbooks.Open (R11.1, R11.7)
  Workbooks.Open (unchanged)
  ... ScanSheet per sheet, rows buffered with token as ITEM_HASH ...
FlushHistoryRows                    writes the table columns by name/count (token = File Hash)
FinishHistory
  verdict = ImportVerdict(label, token, fullPath)   identity / changed / same-name / name-only / none
  AuditHistory                      Detail = "<name> | id=crc32:… | path=<full path> | <sheets> | …"
  FinishText                        already-imported / changed / same-name / name-only lines
```

## Decisions

- **Option (a): a new `File Hash` column in `tblHistory`.** The History table
  is the only state Finish may read (R10.4), and RunScan clears it on every
  scan — so the token must ride on History rows to survive a scan→finish
  cycle, and on the Audit Detail to survive into later scans (the same
  one-state principle that put the date key in a buffered row instead of a
  module variable). A tenth column is the honest place for it.
  - Builder: `HISTORY_COLS` gains `"File Hash"`; the table range becomes
    `A8:J9`. The mapping list `tblHeaderMap` moves one column right, from
    `map_start = 11` (column K) to 12 (column L) in `builder.py`, so a gap
    column stays between the tables; the hidden helper columns Z/AA stay where
    they are. Verified by grep that the only hard-coded K's are
    `builder.py` (`map_start = 11`) and `tests/test_contract.py` (twice,
    `map_start = 11`) — all three change to 12; no VBA reads column K of the
    History sheet (`CHOICE_*_COL` 26/27 are the Z/AA helpers, untouched), and
    no VBA or test hard-codes `A8:I9`. The VBA resolves all columns by header
    text, never by index, so old shells without the column keep working
    (R11.8).
- **Option (b) rejected — hidden suffix in the File column.** The accountant
  reads that column; a `id=crc32:…` suffix in every cell is noise where they
  work, and the Detail-prefix match plus any override logic that compares File
  text would have to learn to strip the suffix. It saves one column at the
  cost of a hidden format rule threaded through name-matching code.
- **Option (c) rejected — a per-file Row-0 line carrying the identity.** Row 0
  already means "a sheet the scan left out" (R8.4, R9.4, R10.2); a file-level
  marker there overloads it further, competes with collapse rules and copy
  lines for the single Row-0 slot, and gives a file with no skip lines nowhere
  to live.
- **CRC-32 (IEEE), table-driven, plus byte length.** FNV-1a 64 was rejected
  after review: a VBA `Double` has a 53-bit mantissa, so a 64-bit multiply mod
  2^64 loses bits, and `LongLong` exists only in 64-bit Office — many
  accountants run 32-bit. CRC-32 runs on a VBA `Long`: a 256-entry table built
  once per run, one table lookup and an `Xor` per byte, with the sign bit
  handled by `And &H7FFFFFFF` and shifts done as `\ 256` on the masked value.
  The Python reference is `zlib.crc32(data) & 0xFFFFFFFF` — a standard-library
  implementation written independently of ours, so the parity test really
  checks something. Token: `id=crc32:<8 hex>:<byte length>`. A collision needs
  the same length AND the same CRC: about 2^-32 per pair, negligible at the
  brief's scale (tens of files per client, thousands per workbook). The
  failure mode is benign: a false identity match would skip a file the name
  rule (today) also skips.
- **Where the verdict is read.** `HistoryAlreadyImported` (name-prefix match
  on Audit Detail) becomes `ImportVerdict(fileLabel, token, fullPath)`, which
  classifies each Audit `History file` row and returns one verdict, in the
  precedence order **identity > changed > name-only > same-name** (Glossary;
  full paths compare case-insensitively — Windows):
  - same token, anything → **identity** (already imported, R11.3);
  - different token, same `path=` → **changed** since import: not re-learned,
    visible line (R11.4);
  - no token in any matching row, name matches → **name-only** (legacy):
    already imported, visible line with the fix
    (`…; delete its Audit row to learn it`, R11.6). A workbook already used
    with the old version has such a row, so a same-named file from another
    folder stays skipped under this rule until the row is deleted;
  - different token, different `path=` → **same-name** file: learned, visible
    line (R11.5) — decided last, because the earlier matches claim the file
    first.
  Audit rows that carry a token are never matched by name alone — the token
  decides. `StatFor` carries the verdict counts, `AuditHistory` writes the
  token and path into new Audit rows, and `FinishText` adds the visible
  lines. This is the only code that parses Detail (verified:
  `modGSTW_Audit.bas` only writes it, truncated to 500 characters).
- **The Detail format puts `id=` before `path=`.** `AuditLog` truncates Detail
  at 500 characters; a long (MAX_PATH, 260) path could push a late-placed
  token past the cut. `id=` comes first, `path=` second, the sheet list after
  both, so truncation can only lose the tail of the sheet list. A contract
  test writes a Detail from a 260-character path and asserts the token is
  intact.
- **Read the bytes first, always.** `FileIdentity` opens the path
  `For Binary Access Read Shared` before `Workbooks.Open` (R11.7) and reads it
  with a chunked `Get` into a Byte array — never byte by byte. On read
  failure the token is empty and the file falls back to the name-only rule
  (R11.9). No unmeasured timing claim is made here: the parity test times the
  hash of a ~5 MB synthetic file and the acceptance target is under 2 seconds
  on this machine (R11.11); if it misses, the chunked `Get` is already the
  fast path and the fallback is tuning the chunk size.
- **Hashing the workbook bytes, not the cell values.** Two saves of the same
  content produce different bytes (Excel writes timestamps into the
  container) — and that is exactly the "changed since import" case: the
  accountant re-saved the file, and the rule skips it visibly instead of
  doubling `Uses`. A genuinely different file is what the bug is about, and
  the path field tells the two apart (R11.4 vs R11.5).
- **Scope note.** Phase 2 starts only after round 2 of PR #10 is committed:
  round 2 adds `ITEM_DATE` at buffer index 9, so the hash becomes buffer
  index 10 (or whatever is next then), and `FlushHistoryRows` writes the
  table columns by name or by count — never by a magic 9/10.

## Helpers (VBA ⇄ Python)

| VBA | Python |
|---|---|
| `FileIdentity(path)` → token | `file_identity(path)` → token (`zlib.crc32`) |
| `ImportVerdict(label, token, fullPath)` | `import_verdict(label, token, full_path, audit_rows)` |
| `StatFor` (verdict counts in `stat`) | `learn_uses` / `scan_workbook` verdict fields |
| `FinishText` new lines | (summary text; contract-tested) |

The CRC-32 table, the token format and the Detail field order live once in
each language; the contract tests assert `file_identity` and `FileIdentity`
give the same string for the same fixture bytes, and that
`zlib.crc32(data) & 0xFFFFFFFF` matches the documented CRC-32 test vectors.

## Testing

- Contract tests: the Python hash equals `zlib.crc32` test vectors; the token
  format; verdict classification on synthetic Audit rows (identity / changed /
  same-name / name-only / none); the 260-character-path Detail keeps its
  token.
- Reference tests on the I2 shape (`tests/test_history.py`): two folders, same
  file name, different content — both learned, `Uses` grows, summary lines
  right; the same path re-saved — not re-learned, changed line; legacy Audit
  rows behave per R11.6.
- Excel parity (opt-in, `GSTW_EXCEL_PARITY=1`, `tests/test_excel_parity.py`):
  the same two-folder case through the real macros — History rows equal the
  reference model, Finish verdicts agree, a second Finish does not double
  `Uses`, and `FileIdentity` is timed on a ~5 MB synthetic file (target under
  2 s).
