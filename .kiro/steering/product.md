# Product Steering — EXCEL4GST

## What this is

EXCEL4GST is an Excel AI GST software: it takes a New Zealand bank statement
(CSV) and turns it into a GST workpaper inside Excel — bank-statement rows
coded, GST split out, and a summary that ties back to the bank.

The pitch for Kiroween 2026 (category: **Resurrection**): the GST workpaper
is "dead technology" — a macro-driven Excel workbook from 2024 whose VBA
barely runs. We are bringing it back to life with today's AI: an agent
reads the statement, codes each row, and writes the workpaper, while Excel
stays the surface the accountant already trusts.

## Who it is for

New Zealand accountants and small businesses who do GST by hand in Excel.
The pain is not the 200 bank rows (a skilled hand does those in ~20 minutes)
— it is the few rows that need judgement, the receipts that never arrive,
and a macro that breaks the moment a sheet name is wrong.

## Goals

1. The workbook must run end-to-end without a Run-time error: every macro
   the user can trigger must resolve its sheet names and ranges.
2. No duplicated modules: one canonical implementation per job.
3. Ranges must follow the actual data (no hard-coded row counts).
4. The original workbook is never modified in place; fixes ship as a
   separate, repaired copy.
5. Everything is in English for the submission; the workbook itself is the
   accountant's working file.

## Non-goals

- This is NOT the Abacus accounting system. No Abacus code lives here.
- This repo never holds passwords, API keys, tokens, or real client data.
- No new accounting engine: the GST rules are the IRD rules the workbook
  already encodes; the agent only applies them.

## Constraints (standing, from the owner)

- Public repo. Only Excel workpaper-related development goes here.
- Never upload a password or any credential.
- Never upload Abacus product code.
- The original `GST_WORK_SHEET_20240331_MACRO_V12.xlsm` is untouched;
  fixes are saved as a separate repaired copy.
