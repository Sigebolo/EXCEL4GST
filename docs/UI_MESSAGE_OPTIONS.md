# UI Message Options — for oversight decision

**Status:** proposal only. No `.bas`, `.cls`, `.py` or installer change is made by this
document. This exists so oversight can pick a direction before anyone builds.

**Source of the request:** GitHub issue Sigebolo/EXCEL4GST#3, PM dispatch #2 item 3
(`msg_bc54bd7beb5f`), and section 4 of the handoff. The question: a `MsgBox` cannot be
styled, so compare (a) a `UserForm`, (b) a Messages panel on Home/History with the
`MsgBox` reduced to a short pointer, and (c) text-only `MsgBox` changes.

## 1. The text all three options would show (n1 wording)

Option (a) and (b) change *where/how* the words are shown, not *what* they say. All
three must show the same plain, three-part wording that n1 already put in the modules
(commit `92ec539`). The canonical error message is built in
`gst_workpaper/vba/modGSTW_UI.bas` (`ReportError`):

```text
The workbook stopped at: <step>.

<plain explanation: what happened>

Nothing was posted and the bank data is unchanged.

Fix the problem above, then run the step again.
```

The old-template message in `gst_workpaper/vba/modGSTW_History.bas`
(`WarnOldTemplate`) follows the same three parts:

```text
This workbook was made from an older template, so the History sheet it needs is missing.

Nothing was learned and no file was changed.

Download the current template, open it, then run 0. Eat old workpapers again.
```

The Finish "still needs an answer" message is the third user-facing block:

```text
<n> heading(s) still need an answer.

On the History sheet pick a chart account, IGNORE, or NEW - Add as new account for each one, then press Finish again.
```

Internal helper names (`ApplyMappingList:`, `RequireTbl:`, `modGSTW_*`) never appear in
any of these; they stay in `tblAudit` only.

## 2. Scoring

Scores are **1–3, where 3 is best** (most text-reviewable, least installer change,
most assertable, lowest compile risk).

| Option | Text in repo with the VBA | Installer change | Test assertability | Excel compile risk | Total | builder.py impact |
| --- | :---: | :---: | :---: | :---: | :---: | --- |
| (a) UserForm (`.frm` + `.frx`) | 2 | 1 | 2 | 1 | **6** | None, but a new designer component ships |
| (b) Messages panel on Home/History + short MsgBox pointer | 3 | 3 | 3 | 2 | **11** | New Messages table/area + a VBA writer |
| (c) Text-only MsgBox (n1 wording) | 3 | 3 | 3 | 3 | **12** | None (already in place) |

### Why each score

**(a) UserForm — 6**

- *Text in repo (2):* `.frm` is plain text, but Excel also wants the matching `.frx`
  binary sidecar. A minimal form's `.frx` may be empty, yet it is still an opaque
  binary that cannot be read or diffed, so the form is not fully text-reviewable.
- *Installer change (1):* `Install-GST-Workpaper.ps1:74-76` imports only `*.bas`
  (`Get-ChildItem -Filter "*.bas"`), and `ThisWorkbook.cls` is handled specially at
  `:78-82`. It never imports a `.frm`/`.frx`. The Windows compile path in
  `gst_workpaper/kit.py:103-104` also imports only `*.bas`. Both would need a new
  branch to import the form and its sidecar, plus a removal rule for the form on
  re-install (the current cleanup only removes `modGSTW_*`).
- *Test assertability (2):* the `.frm` text can be grepped for captions, but the
  `.frx` cannot, and no contract test can prove the form renders or that a button is
  reachable. Current tests glob `*.bas` only (`tests/test_contract.py:167`).
- *Excel compile risk (1):* highest. Adds a designer component to every workbook, the
  form is modal by default (blocks V11 headless runs), and a missing/mismatched `.frx`
  breaks `VBComponents.Import` at install time.
- *kiro_guard:* `.frx` is not in `TEXT_EXT` (`scripts/kiro_guard.py:31-32`), so the
  guard neither scans nor blocks it. It is not rejected outright, but it is invisible
  to the secret/product-path checks — a review gap, not a pass.

**(b) Messages panel + short MsgBox pointer — 11**

- *Text in repo (3):* the panel is a real sheet/table plus `.bas` code, all plain text.
- *Installer change (3):* none. The installer already imports every `*.bas`; the panel
  is created by `builder.py` and written by VBA.
- *Test assertability (3):* contract tests can assert the builder created the Messages
  area and that the VBA writes the known three-part strings into it, without Excel.
- *Excel compile risk (2):* moderate. No new VBA component, but the builder must add a
  table/area and the VBA must write to it on every error path; a missing area at run
  time needs its own guard.
- *builder.py impact:* real. A new Messages table/area and column contract are needed
  on Home (and/or History), which widens the builder + contract surface.

**(c) Text-only MsgBox — 12**

- *Text in repo (3):* all wording lives in `.bas`, pure ASCII, already reviewed.
- *Installer change (3):* none.
- *Test assertability (3):* already fully covered — `test_report_error_has_three_part_user_text`,
  `test_user_visible_vba_text_never_names_internal_helpers`,
  `test_finish_and_scan_stop_on_old_template_with_accountant_words`, etc.
- *Excel compile risk (3):* lowest. No new component, no builder change; n1 is already
  in place and green.
- *builder.py impact:* none.

## 3. Recommendation (for oversight decision)

**Recommend (c) text-only MsgBox as the shipped default now.** It is the only option
already implemented and fully asserted, it needs no installer or builder change, and it
carries the lowest Excel compile risk. It also keeps the repo fully text-based.

**Treat (b) as the only worthwhile follow-up** if the plain `MsgBox` proves too limited
in the real-Excel walkthrough (long text scrolls, no copyable text, no audit trail on
screen). (b) keeps the same wording, stays fully text-reviewable, needs no installer
change, and is contract-testable — at the cost of a builder.py change and a moderate
run-time guard.

**Do not pursue (a) UserForm** unless oversight explicitly wants a designed dialog and
accepts the installer/kit changes plus the binary `.frx` and headless-modal risk.

This is a recommendation only; **oversight decides before any code is written.**

## 4. Real-Excel evidence needed (Mark / Windows only)

The proposal cannot be accepted on Linux alone. Required before sign-off, for whichever
option is chosen:

1. **Screenshot at 100% zoom on 1920×1080** showing the full message: every line visible
   without scrolling, readable at that zoom, title bar correct. One screenshot per
   message (error, old-template, Finish-needs-answer).
2. **Table state at the moment the message fired**: capture Home/History with the
   `tblHistory` / `tblHeaderMap` / KPI state that triggered the popup (e.g. the deleted
   table for the old-template case, the remaining headings for Finish).
3. **The full message text** copied into the issue next to the screenshot, so wording
   can be reviewed without relying on the image.
4. **Button check**: the only action is obvious (OK / Yes-No), and for option (b) the
   panel is reachable after the short pointer is dismissed.
5. For (a) only: proof the `.frm`/`.frx` imported and compiled on a real Excel, and that
   V11 headless does not hang on a modal form.

These are Windows/Excel artefacts; the Linux CI gate (`pytest`, `kiro_guard`) is
necessary but not sufficient for the UI decision.

## 5. Facts checked for this comparison

- `gst_workpaper/Install-GST-Workpaper.ps1:67-82` — imports `*.bas` only; `ThisWorkbook.cls`
  via `CodeModule.AddFromString`; re-install cleanup removes only `modGSTW_*`.
- `gst_workpaper/kit.py:103-104` — Windows compile path also imports `*.bas` only;
  `:136` zips every file in `vba/`, so a `.frm`/`.frx` would ship but not install.
- `gst_workpaper/vba/modGSTW_UI.bas` — `ReportError`, `ShowSummary`, `Confirm`,
  `PlainMessage`/`StripPrefix` (n1 wording and internal-name stripping).
- `gst_workpaper/vba/modGSTW_History.bas` — `WarnOldTemplate`, `FinishHistory`,
  `RunScan` pre-checks and the "still needs an answer" text.
- `scripts/kiro_guard.py:31-32` — `TEXT_EXT` excludes `.frx`; guard blocks `*.xlsm`
  and non-`sample-*` `*.csv`, but does not reject `.frx`.
- `tests/test_contract.py` — existing three-part wording, internal-name, and
  old-template assertions; `test_vba_sources_declare_their_contract` globs `*.bas`.
