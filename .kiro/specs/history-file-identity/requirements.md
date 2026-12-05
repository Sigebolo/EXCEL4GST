# Requirements: File identity for "Eat old workpapers"

Status: draft v2 for review 2026-12-05 (v1 revised per the expert review: CRC-32
instead of FNV-1a, the changed-since-import rule, a timing acceptance item, the
mapping list moved one column right, the exact Audit Detail format). Owner:
Sigebolo.
Parent specs: `../historical-workpaper-import/requirements.md` (R1–R7) and
`../history-scan-hardening/requirements.md` (R8–R10). This spec adds R11 and
closes the out-of-scope item of history-scan-hardening ("File identity beyond
the file name: a separate spec").

## Why

A real-client trial (Dec 2026, issue I2 in the folder-test report) hit the
name-only import rule on the first folder set. The client keeps one template
name per period:

| Source | What Finish did | What it should do |
|---|---|---|
| `2024 04 to 09\GST WORK SHEET 20240331 MACRO V12.xlsm` (F4) | learned 33 rules | learned (unchanged) |
| `2024 10 to 03\GST WORK SHEET 20240331 MACRO V12.xlsm` (F6) — same name, different bytes, 9 Ready rows of coding decisions found nowhere else | `1 file(s) were already imported and were not counted again`, learned 0, memory +0 | learned: a different file in a different folder is not an old import |

`HistoryAlreadyImported` matches the file **name** prefix of the Audit Detail.
The 9 Ready rows were dropped silently — the summary line looked routine.

Byte identity alone, however, breaks R5.5 in an ordinary workflow: the
accountant opens last year's workpaper, Excel asks "save changes?" (volatile
formulas), they click Yes, and the bytes change. The next Eat would see "same
name, different file" and learn the whole file again, doubling every `Uses` —
worse than the bug being fixed. The rule therefore reads the full path too.

**Goal.** A file is "already imported" only when it is the same file by
content; a file changed since its import is skipped, visibly, until the
accountant asks for it again; a same-named file from another folder is a
different file and is learned. Re-running Finish never doubles `Uses` (R5.5).
Old workbooks whose Audit rows carry only a name keep working, and no rule is
silent.

## Glossary (adds to the parent specs)

- **File identity**: a value derived from the file's bytes only — the standard
  table-driven CRC-32 (IEEE) over the bytes plus the byte length — written as
  the token `id=crc32:<8 hex digits>:<byte length>`. Two files have the same
  identity exactly when both the CRC and the length agree.
- **Full path**: the source file's complete path as the scan saw it
  (`workbook.FullName`-style), carried in the Audit Detail as a
  `path=<full path>` field.
- **Identity match**: an Audit `History file` row whose Detail carries the same
  identity token.
- **Verdict precedence**: when several Audit rows match one scanned file, the
  verdict is decided in this order: identity match, changed (same full path),
  name-only (legacy), same-name. Paths compare case-insensitively (Windows).
- **Changed since import**: an Audit row with the same full path but a
  different identity token — the file was re-saved after its import.
- **Name-only import**: an Audit row that matches the file name but carries no
  identity token (a workbook from before this spec).
- **Same-name file**: a file whose name matches an Audit row that carries a
  different identity token and a different full path.

## Requirements (EARS)

### R11 Identity: the same file counts once; changed, moved and same-named files are told apart

- R11.1 The scan SHALL compute a file's identity from the file's bytes WHEN it
  begins reading the file — the CRC-32 (IEEE) of the bytes plus the byte
  length, read with a chunked `Get` into a Byte array (never byte by byte) —
  and SHALL compute it before the file is opened as a workbook.
- R11.2 The scan SHALL write the identity to every History row of the file, in
  a new `File Hash` column, and the Finish Audit row SHALL carry the identity
  token and the full path in the Detail, in the format
  `<name> | id=crc32:XXXXXXXX:N | path=<full path> | <sheets> | N row(s) | ...`
  (`id=` before `path=`, the sheet list after both) — so both survive save,
  close and reopen between Scan and Finish (R10.4), across later scans
  (History is cleared at every scan; Audit is not), and the 500-character
  Detail truncation (`modGSTW_Audit.AuditLog`) cannot cut the token off a row
  whose path is long (MAX_PATH, 260 characters).
- R11.3 A source file SHALL be already imported WHEN an Audit `History file`
  row carries the same identity token, whatever the file's name or folder.
- R11.4 WHEN a source file's full path matches an Audit row whose identity
  token differs, THEN the file SHALL be treated as changed since it was
  imported: it SHALL NOT be re-learned, and the Finish summary SHALL say
  `N file(s) changed since they were imported - delete their Audit row to
  learn them again`.
- R11.5 WHEN a source file's name matches an Audit row whose identity token
  differs and whose full path differs, THEN the file SHALL be read and learned
  as a new file, and the Finish summary SHALL say it shares its name with an
  earlier import but is a different file (its codes were learned).
- R11.6 (legacy) WHEN the only matching Audit rows carry no identity token,
  THEN the name match SHALL count as already imported, and the Finish summary
  SHALL say `N file(s) matched by name only - an older import; delete its
  Audit row to learn it`. The rule SHALL never be silent. When several Audit
  rows match one scanned file, the verdict SHALL be decided in the precedence
  order identity > changed > name-only > same-name (Glossary), with paths
  compared case-insensitively. Consequence for workbooks already used with the
  old version: their legacy name-only row wins over a same-named file from
  another folder, so that file stays skipped under this rule until the row is
  deleted.
- R11.7 The identity SHALL be computed by a binary read opened
  `For Binary Access Read Shared` before any workbook work; source files SHALL
  stay byte-identical afterwards (parent R1.3), and the Python reference
  (`tests/history_reference.py`) SHALL compute the identical token from the
  same bytes with `zlib.crc32(data) & 0xFFFFFFFF` — a standard-library
  implementation written independently of the VBA, so the parity test really
  checks something.
- R11.8 WHEN the workbook shell has no `File Hash` column (an older shell), the
  scan SHALL run with the identity unknown and SHALL fall back to the name-only
  rule of R11.6, visibly, instead of failing.
- R11.9 WHEN the identity cannot be computed because the bytes cannot be read,
  the file SHALL fall back to the name-only rule of R11.6, visibly.
- R11.10 Re-running Scan and Finish SHALL NOT double `Uses` (parent R5.5):
  an identity match (R11.3), a changed-since-import file (R11.4) and a
  name-only match (R11.6) all suppress re-learning, and the standard
  `N file(s) were already imported` line keeps its meaning for identity
  matches.
- R11.11 The parity test SHALL time `FileIdentity` on a synthetic file of
  about 5 MB and report the time; the target is under 2 seconds on this
  machine.

## Acceptance

Synthetic fixtures (`tests/fixtures_history.py`, committed; no client data):

| Fixture case | Result |
|---|---|
| Same file name in two folders, different content (the I2 shape) | both learned; the second Finish summary says the name is shared with an earlier import but the file is different; `Uses` grows |
| Same file, same path, re-saved (content changed) | changed since import: not re-learned, `Uses` unchanged, summary carries the `changed since they were imported` line |
| One file copied to another folder under a different name | the copy is already imported by identity, not re-learned |
| Scan + Finish, then Scan + Finish again on the same files | `Uses` unchanged; the second Finish reports the files already imported; neither the name-only nor the changed line appears |
| An Audit row with only a name (legacy), same-name file scanned | already imported; summary carries the `matched by name only - an older import` line |
| An Audit row with identity, same file re-scanned under a new name | already imported by identity |
| Two files with different bytes and different names | both learned; neither line appears |
| An Audit Detail written from a 260-character path | the identity token is intact in the stored Detail (truncation cannot reach it) |
| The reference model and the VBA hash the same fixture file | the identity tokens are equal, string for string |
| `FileIdentity` timed on a ~5 MB synthetic file (parity test) | the time is reported; under 2 seconds on this machine |

Excel parity (opt-in, `GSTW_EXCEL_PARITY=1`): the two-folder same-name case is
added to `tests/test_excel_parity.py` and produces the same History rows and
the same Finish verdicts as the reference model. Source files byte-identical
afterwards (R1.3). `python -m pytest -q` green; `python scripts/kiro_guard.py`
clean.

## Out of scope

- Cryptographic strength: the identity is a duplicate detector at a scale of
  tens of files per client, not a security check; SHA-256 is not callable from
  plain VBA without new references or COM classes.
- Near-identity detection: a file edited to change one cell is "changed since
  import", not a new file — the difference is only in which summary line
  appears, and neither path re-learns without the accountant's say-so.
- Migrating old Audit rows to carry identities: they keep working under the
  name-only rule (R11.6). Deleting an old Audit row is the accountant's
  documented way to re-import a same-named or changed file.
- The bank-export noise (I1) and the CSV/reference-model gaps (I4, I6) from
  the folder test: separate specs.
