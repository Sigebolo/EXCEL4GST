# Design: Eat old workpapers

Requirements: `requirements.md` in this folder (IDs R1–R7).

## Flow

```
Home "0. Eat old workpapers"
  → pick folder / files                                   (R1.2)
  → for each file: open ReadOnly, for each sheet:
        find header row → layout (vertical | horizontal | skip)   (R2)
        read rows → candidates (payee, heading-or-code) + skips   (R3)
     close without saving                                  (R1.3)
  → resolve headings: chart match | header map | UNMAPPED  (R4.1)
  → write History sheet (tblHistory rows + tblHeaderMap list)
  → any UNMAPPED in use?
        no  → Finish automatically                        (R5.2)
        yes → stop on History sheet; accountant picks codes once, presses Finish
  → Finish: RememberHistory(...) per candidate → SaveMemory → SaveHeaderMap
            → Audit per file → summary message           (R5, R7)
```

## New module `modGSTW_History.bas`

One responsibility: read old workpapers into History, then into Memory. Public entry points:

| Procedure | Called by | Does |
|---|---|---|
| `EatOldWorkpapers()` | Home button 0 | picker → scan → finish if nothing to ask |
| `ScanAgain()` | History button | re-reads the same files with the layout overrides |
| `FinishHistory()` | History button | commits Ready rows to memory |

Private helpers: `PickSources`, `ScanFile`, `FindHeaderRow`, `DetectLayout`, `ReadVertical`,
`ReadHorizontal`, `IsTotalRow`, `NormHeading`, `ResolveHeading`, `LoadHeaderMap`,
`SaveHeaderMap`, `WriteHistoryRow`.

Rules that keep it honest:
- Files are opened with `Workbooks.Open(path, UpdateLinks:=0, ReadOnly:=True,
  AddToMru:=False)` and closed with `SaveChanges:=False` inside an error handler that always
  closes them (R1.3). `.csv` goes through the same call.
- `Application.ScreenUpdating`, `EnableEvents` and `DisplayAlerts` are switched off for the
  scan and restored in the error handler, so a source file's own macros never run.
- Values are read once per sheet as a `Value2` array, never cell by cell (10k-row files).
- `NormHeading(s)` = upper case, letters/digits/CJK only. It is the only comparison used for
  headings, chart names and the header map.

## Reuse instead of a second implementation

- The memory key is `MemoSignature(payee)` from `modGSTW_Rules` — the same function the live
  lookup uses, so a learned key can be found by `LearnedCode`.
- Writing goes through **one new public function in `modGSTW_Learn`**:

  ```vb
  Public Function RememberHistory(ByVal payee As String, ByVal code As String, _
                                  ByVal fileLabel As String) As Long
  ```

  It shares `RememberOne`'s body via a private `RememberCore(memo, amount, code, trust, source,
  job, sameJobReplaces, countEveryHit, forgetConflicts)`; the existing `RememberOne` becomes a
  thin call with today's behaviour (`sameJobReplaces=True, countEveryHit=False,
  forgetConflicts=(source is Reviewed/Manual)`), so its behaviour does not change.
  History calls it with `amount=Empty` (payee-level, R5.1), `trust=TRUST_REVIEWED`,
  `source="History"`, `job="History: " & fileName`, `sameJobReplaces=False` (two codes in one
  old file are a conflict, not a change of mind — R5.4), `countEveryHit=True` (R5.3) and
  `forgetConflicts=False` (R5.6).
- R5.5 (idempotent re-run): before committing a file, `FinishHistory` deletes the memory rows
  whose `Source = History` **and** `Workpaper = "History: <that file>"`, then writes them again.
  Rows from other sources are not touched.
- **Provenance is never relabelled.** Today `RememberOne` overwrites `Workpaper` with the
  current job whenever it refreshes a row, and a blank Amount counts as "same amount"
  (Learn:454, 469). So `RememberCore` SHALL leave `Workpaper` and `Source` alone on a row whose
  `Source = History` (it may still raise `Uses` and `Last Seen`). Otherwise the first reviewed
  bank row relabels the history rule and the idempotent re-run above creates duplicates.
- Headings that are not in the chart get a third choice, **Add as new account** (see
  `../workpaper-v2/requirements.md` V4): the client's old headings become the client's chart.

## Matching fixes this feature depends on (from `../workpaper-v2/`)

- `NormaliseMemo` keeps non-ASCII letters (V3.1), otherwise a Chinese payee has an empty key
  and `RememberOne` silently skips it.
- `MemoSignature` caps keys at three words, so "longest prefix" is at most three words, and a
  spelling variant like `S M CHAN` vs `SM CHAN AND` needs the compact (spaces removed) prefix
  pass in V3.2.

## Lookup change (R6.2) in `LearnedCode`

After the exact-key pass finds nothing, a second pass collects memory rows whose `Key` is a
whole-word prefix of the signature (`signature = key` or `signature Like key & " *"`) and has
≥ 2 words or ≥ 6 letters; only the longest matching key length is kept, then the existing
weighting, conflict and confidence code runs unchanged on those rows. Reason gets
`" (matched '" & key & "')"`. Exact matches always win over prefix matches.

The Reason for a history row reads `Learned from historical workpaper <file>: <code> used N
time(s)` (from the `Workpaper` column), so the reviewer sees where the code came from (R6.1).

## Workbook shell (`builder.py`)

New sheet **History** (after Memory):
- Buttons: `Scan again`, `Finish`.
- `tblHeaderMap`: `Heading, Rows, Samples, Code, Status` — `Code` has list validation over
  `tblCOA[Code]` plus `IGNORE`; `Status` = `Auto (chart)`, `Auto (remembered)`, `Choose`,
  `Ignored`. Green input fill on `Code` only.
- `tblHistory`: `File, Sheet, Row, Layout, Payee, Heading, Code, Status, Reason` — Layout has
  list validation `Vertical, Horizontal, Skip`; Status is `Ready, Needs mapping, Split row,
  Skipped, Learned, Conflict`.
- New config cell `Cfg_HeaderMapPath` on Setup, default `GST_HeaderMap.csv` (same folder rule
  as `Cfg_MemoryPath`).
- Home: button `0. Eat old workpapers` above `1. Import bank file`; the Guide sheet gets a
  three-line "Start here with old workpapers" note. Today the button rows are a fixed array
  `Array(12,14,…,28)` and the colour rule is `i >= 4` (UI:31, 46): shift the rows and move the
  Home help text (builder B30), and make the colour rule name-based. `EnsureButtons` only draws
  on Home, so give `Actions()` a sheet argument for the History buttons.
- Add `History` to `SHEETS` after Memory (the sheet-order contract test checks the exact list)
  and a `SHEET_HISTORY` constant in `modGSTW_Table.bas`.

## Header map file

`GST_HeaderMap.csv`, UTF-8 with header `Heading,Code,Set By,Set At`. Written with the same
`WriteAllText`/`CsvLine` helpers the memory file uses (make them `Public` in `modGSTW_Learn`
rather than copying). `Code = IGNORE` marks an ignored column.

## Errors

Each file is processed inside its own handler: a file that fails to open or parse is listed
on History with `Status = Skipped`, `Reason = "could not read: <Err.Description>"`, and the run
continues with the next file. The final message states that no source file was changed.

## Testing

Python cannot run the VBA, so tests pin the contract and a Windows run sheet checks behaviour:
- `tests/test_contract.py`: History sheet, `tblHistory`, `tblHeaderMap`, `Cfg_HeaderMapPath`,
  the Home button 0 caption, module `modGSTW_History.bas` with `Option Explicit`, `ReadOnly:=True`
  and `SaveChanges:=False` present, `RememberHistory` public in Learn, `RememberOne` still
  present, the ignore-heading list, and that History never references `Cfg_LLMKey`.
- `tests/fixtures_history.py`: generates two **synthetic** workpapers with openpyxl at test
  time (no client file is committed): a horizontal one with the acceptance payees, one total
  row, one split row, one `#####`-width column, one text amount, one unknown heading; and a
  vertical one with a Code column, an empty code and an out-of-chart code.
- `docs/WINDOWS_RUN_SHEET.md`: new section "Eat old workpapers" with the acceptance table from
  the requirements, run on both fixtures and on the real #1119 workpaper copy.
