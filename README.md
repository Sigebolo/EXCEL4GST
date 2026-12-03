# EXCEL4GST — Excel AI GST Software

Excel can handle your bank statement to GST workpaper.

EXCEL4GST takes a New Zealand bank statement (CSV) and turns it into a GST
workpaper inside Excel — rows coded, GST split out, and a summary that ties
back to the bank. It is built for NZ accountants and small businesses who do
GST by hand in Excel.

**Kiroween 2026 entry — category: Resurrection.** The GST workpaper is dead
technology: a macro-driven Excel workbook whose VBA barely runs. We bring it
back to life with today's AI — an agent reads the statement, codes each row,
and writes the workpaper, while Excel stays the surface the accountant
already trusts.

## The problem

A month of bank rows is about 20 minutes for a skilled hand. The real pain
is the few rows that need judgement, the receipts that never arrive — and a
macro that breaks the moment a sheet name is wrong. The workbook analysed
on 2026-11-28 had exactly that: Module7/Module9 referenced sheets
("GST", "Autofill") that do not exist (Run-time error 9 on first run),
Module4 and Module6 were verbatim duplicates, a bank CSV `SUMIF` used the
wrong syntax with a range ending at row 1895 while the data ran to row 2178,
and summary ranges were hard-coded to 3968 / 1968 / 2148.

## What this repo contains

- `/.kiro/` — Kiro agent config: steering docs, the spec for the repair,
  and guardrail hooks. Required by Kiroween; never git-ignored.
- `README.md` — this file.
- `LICENSE` — open-source license.
- `.gitignore` — keeps secrets, credentials, and local artefacts out.

The original workbook (`GST_WORK_SHEET_20240331_MACRO_V12.xlsm`, 6 MB) is
**not** committed here. It is attached to the tracking issue
(Sigebolo/SmartAbacus-AI-Accounting#1119) and is never modified. A repaired
copy will ship as a GitHub Release asset.

## How it works

1. Export a bank statement as CSV (BNZ / ANZ / ASB).
2. Open the repaired workbook and run the macro.
3. Each row is coded to its account and GST treatment; the summary ties
   back to the bank.
4. The repair order (see `.kiro/specs/excel-ai-gst-workpaper/`):
   fix Module7/Module9 sheet names → delete duplicated Module6 → fix the
   bank CSV `SUMIF` → dynamic summary ranges → `Option Explicit` + error
   handling → recording helper disk check + interrupt alarm.

## How Kiro was used

This project was developed with **Kiro** using spec-driven development:

- **Specs first** — requirements, design, and tasks were written in
  `.kiro/specs/excel-ai-gst-workpaper/` before any code was touched. The
  spec is the contract: fix order, acceptance criteria, and the
  pre-existing-code disclosure.
- **Steering docs** — `.kiro/steering/` holds the product, tech, and
  structure rules the agent works inside: public repo, Excel-only, no
  secrets, no Abacus code, original file untouched.
- **Hooks** — `.kiro/hooks/guardrails.json` blocks commits containing
  secrets/credentials or Abacus code, and blocks any commit that would
  remove or ignore `/.kiro`.
- **Kiro IDE** — the agent reads the workbook analysis, writes the spec,
  and implements the repair step by step against the acceptance criteria.

## Pre-existing code disclosure

The original workbook (`GST_WORK_SHEET_20240331_MACRO_V12.xlsm`, March
2024) is pre-existing work by the owner. It is the input to this project,
not code written during the Kiroween submission period. The work done
during the submission period is the analysis (2026-11-28) and this repair,
developed with Kiro. The original file is never modified.

## Rules for this repo (standing, from the owner)

- Public repo. Only Excel workpaper-related development goes here.
- Never upload a password or any credential.
- Never upload Abacus product code.
- The original workbook is never modified in place; fixes ship as a
  separate repaired copy.

## Status

Spec written; implementation tracked in
Sigebolo/SmartAbacus-AI-Accounting#1119. Repair starts when the owner
approves. Demo video (under 3 minutes, public on YouTube) to follow.
